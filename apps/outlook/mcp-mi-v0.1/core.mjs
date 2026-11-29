import { Buffer } from 'node:buffer';
import { types } from 'node:util';
import { claimOutlookMiSession } from '../meetings-v0.1/core.mjs';
import { createOutlookMiAdapter, AdapterInputError, AdapterHostError } from '../adapter-mi-v0.1/core.mjs';
import { PROFILE, LIMITS, RPC } from './profile.mjs';
import { ordinaryRecord, dataRecord, scalarString } from '../cc-common-v0.1/data.mjs';
import { parseStrictJson } from '../cc-common-v0.1/json.mjs';

const encoder = new TextEncoder();
const nativeAbort = AbortController.prototype.abort;
const nativeSignal = Object.getOwnPropertyDescriptor(AbortController.prototype, 'signal').get;
const CONTROL = ['principal_id', 'tenant_id', 'task_id', 'attempt_id'];
const MEMBER_ID = /^[A-Za-z0-9_-]{1,128}(?![\s\S])/;
const worstId = '\u0000'.repeat(256);
const messages = Object.freeze({
  INVALID_REQUEST: 'Invalid request.',
  METHOD_NOT_FOUND: 'Method not found.',
  INVALID_PARAMS: 'Invalid params.',
  INTERNAL_ERROR: 'Internal error; no application result is asserted.',
  HOST_FAILURE: 'Host failed; no application result is asserted.',
  CAPACITY: 'Host transport capacity is exhausted.',
  NOT_INITIALIZED: 'Session is not initialized.',
  DEADLINE_EXCEEDED: 'Call deadline exceeded; no rollback is asserted.',
  RESPONSE_LIMIT: 'Response withheld by the protocol size limit.',
});
const hostCodes = new Set(['INVALID_CONFIGURATION', 'TRANSPORT_FAILURE', 'INVALID_RESPONSE',
  'CREDENTIAL_HEADER', 'CANCELLED', 'ENVIRONMENT_INCOMPLETE', 'RESPONSE_LIMIT']);

export class McpProtocolError extends Error {
  constructor(code) { super('The bounded MCP session is closed.'); this.name = 'McpProtocolError'; this.code = code; }
}

function smallString(value) {
  return scalarString(value, { min: 1, max: 256 }) && Buffer.byteLength(value) <= 256;
}

function validId(value) {
  return typeof value === 'string'
    ? value.isWellFormed() && Buffer.byteLength(value) <= LIMITS.idBytes
    : Number.isSafeInteger(value) && !Object.is(value, -0);
}

function hasMeta(value) {
  return !Object.hasOwn(value, '_meta') || dataRecord(value._meta);
}

function metaOnly(value) {
  return ordinaryRecord(value, { optional: ['_meta'] }) && hasMeta(value);
}

function errorCode(value, prototype, allowed) {
  if (!value || (typeof value !== 'object' && typeof value !== 'function')) return null;
  let found = false;
  for (let current = value; current !== null;) {
    if (types.isProxy(current)) return null;
    if (current === prototype) { found = true; break; }
    current = Object.getPrototypeOf(current);
  }
  if (!found) return null;
  const descriptor = Object.getOwnPropertyDescriptor(value, 'code');
  return descriptor && Object.hasOwn(descriptor, 'value') && allowed.has(descriptor.value) ? descriptor.value : null;
}

function hostData(code, dispatched) {
  return { kind: 'host', code, dispatchState: dispatched ? 'dispatched' : 'not_dispatched',
    effectState: dispatched ? 'unknown' : 'not_started' };
}

function errorFrame(id, name, data) {
  const error = { code: RPC[name], message: messages[name] };
  if (data !== undefined) error.data = data;
  return JSON.stringify({ jsonrpc: '2.0', id, error });
}

function resultFrame(id, result, dispatched = false) {
  const output = JSON.stringify({ jsonrpc: '2.0', id, result });
  return Buffer.byteLength(output) + 1 <= LIMITS.outputFrameBytes ? output
    : errorFrame(id, 'RESPONSE_LIMIT', hostData('RESPONSE_LIMIT', dispatched));
}

function initializationResult() {
  return { protocolVersion: PROFILE.protocolVersion, capabilities: { tools: {} },
    serverInfo: { name: PROFILE.id, version: PROFILE.version } };
}

export function createOutlookMiMcpSession(configuration) {
  try {
    if (!ordinaryRecord(configuration, { required: ['backend', 'binding', 'memberId'] })
        || !ordinaryRecord(configuration.binding, { required: CONTROL })
        || !CONTROL.every(key => scalarString(configuration.binding[key], { min: 1, max: 256 }))
        || typeof configuration.memberId !== 'string' || !MEMBER_ID.test(configuration.memberId)
        || !configuration.backend || typeof configuration.backend !== 'object' || types.isProxy(configuration.backend)) {
      throw new TypeError('Invalid configuration.');
    }
    const backend = configuration.backend;
    const binding = Object.freeze(Object.fromEntries(CONTROL.map(key => [key, configuration.binding[key]])));
    const memberId = configuration.memberId;
    let phase = 'new';
    let closeReason = null;
    let receivedFrames = 0;
    const usedIds = new Set();
    const active = new Map();
    const bySignal = new Map();
    let leases = 0;
    let slice;
    let adapter;

    function release(call) {
      if (call.requestDone && call.transportDone && !call.released) {
        call.released = true;
        leases -= 1;
        bySignal.delete(call.signal);
      }
    }

    function transport(request, context) {
      const call = bySignal.get(context.signal);
      if (!call || call.dispatched) throw new TypeError('Invalid dispatch.');
      call.dispatched = true;
      call.transportDone = false;
      try {
        // This is the exact branded participant transport, not caller injection.
        // The settlement observer remains attached after request cancellation.
        const value = slice.transport(request, context);
        return Promise.resolve(value).then(result => {
          call.transportDone = true; release(call); return result;
        }, error => {
          call.transportDone = true; release(call); throw error;
        });
      } catch (error) {
        call.transportDone = true; release(call); throw error;
      }
    }

    function shutdown(reason) {
      if (phase === 'closed') return;
      phase = 'closed'; closeReason = reason;
      for (const call of active.values()) nativeAbort.call(call.controller);
    }

    function fatal(code) {
      shutdown(code); throw new McpProtocolError(code);
    }

    function inspect() {
      return Object.freeze({ phase, closeReason, receivedFrames, usedRequestIds: usedIds.size,
        activeCalls: active.size, transportLeases: leases });
    }

    function close() { shutdown('HOST_CLOSED'); }

    function notification(envelope) {
      if (envelope.jsonrpc !== '2.0' || typeof envelope.method !== 'string') fatal('INVALID_ENVELOPE');
      if (!ordinaryRecord(envelope, { required: ['jsonrpc', 'method'], optional: ['params'] })) return null;
      const params = Object.hasOwn(envelope, 'params') ? envelope.params : {};
      if (envelope.method === 'notifications/initialized') {
        if (phase === 'awaiting_initialized' && metaOnly(params)) phase = 'ready';
      } else if (envelope.method === 'notifications/cancelled') {
        if (!ordinaryRecord(params, { required: ['requestId'], optional: ['reason', '_meta'] })
            || !validId(params.requestId) || (Object.hasOwn(params, 'reason') && typeof params.reason !== 'string')
            || !hasMeta(params)) return null;
        const call = active.get(params.requestId);
        if (call) { call.cancelled = true; nativeAbort.call(call.controller); }
      }
      return null;
    }

    function initializeParams(params) {
      if (!ordinaryRecord(params, { required: ['protocolVersion', 'capabilities', 'clientInfo'], optional: ['_meta'] })
          || !smallString(params.protocolVersion) || !dataRecord(params.capabilities) || !hasMeta(params)) return false;
      const client = params.clientInfo;
      return ordinaryRecord(client, { required: ['name', 'version'], optional: ['title'] })
        && smallString(client.name) && smallString(client.version)
        && (!Object.hasOwn(client, 'title') || smallString(client.title));
    }

    function callParams(params) {
      return ordinaryRecord(params, { required: ['name'], optional: ['arguments', '_meta'] })
        && smallString(params.name) && (!Object.hasOwn(params, 'arguments') || dataRecord(params.arguments))
        && hasMeta(params);
    }

    async function runCall(id, params) {
      if (leases >= LIMITS.transportLeases) return errorFrame(id, 'CAPACITY', hostData('CAPACITY', false));
      const controller = new AbortController();
      const signal = nativeSignal.call(controller);
      const call = { controller, signal, cancelled: false, timedOut: false, dispatched: false,
        requestDone: false, transportDone: true, released: false, timer: null };
      leases += 1;
      active.set(id, call); bySignal.set(signal, call);
      call.timer = setTimeout(() => {
        call.timedOut = true; nativeAbort.call(controller);
      }, LIMITS.callTimeoutMs);
      try {
        let result;
        let failure;
        let failed = false;
        try {
          result = await adapter.callTool(params.name,
            Object.hasOwn(params, 'arguments') ? params.arguments : {}, { signal });
        } catch (error) { failed = true; failure = error; }
        if (call.cancelled || phase === 'closed') return null;
        if (call.timedOut) return errorFrame(id, 'DEADLINE_EXCEEDED', hostData('DEADLINE_EXCEEDED', call.dispatched));
        if (!failed) return resultFrame(id, result, call.dispatched);
        const hostCode = errorCode(failure, AdapterHostError.prototype, hostCodes);
        if (hostCode === 'RESPONSE_LIMIT') return errorFrame(id, 'RESPONSE_LIMIT', hostData('RESPONSE_LIMIT', call.dispatched));
        const inputCode = errorCode(failure, AdapterInputError.prototype, new Set(['UNKNOWN_TOOL', 'INVALID_ARGUMENTS']));
        if (inputCode) return errorFrame(id, 'INVALID_PARAMS', { kind: 'input', code: inputCode });
        if (hostCode) return errorFrame(id, 'HOST_FAILURE', hostData(hostCode, call.dispatched));
        return errorFrame(id, 'INTERNAL_ERROR', hostData('INTERNAL_ERROR', call.dispatched));
      } finally {
        clearTimeout(call.timer); call.timer = null;
        active.delete(id); call.requestDone = true;
        release(call);
      }
    }

    async function handleLine(line) {
      if (phase === 'closed') throw new McpProtocolError('CLOSED');
      receivedFrames += 1;
      if (receivedFrames > LIMITS.sessionFrames) fatal('SESSION_LIMIT');
      if (typeof line !== 'string' || !line.isWellFormed() || line.includes('\n') || line.includes('\r')
          || Buffer.byteLength(line) + 1 > LIMITS.frameBytes) fatal('INVALID_FRAME');
      let envelope;
      try { envelope = parseStrictJson(encoder.encode(line), { maxBytes: LIMITS.frameBytes - 1, maxDepth: LIMITS.jsonDepth }); }
      catch { fatal('INVALID_JSON'); }
      if (!dataRecord(envelope)) fatal('INVALID_ENVELOPE');
      if (!Object.hasOwn(envelope, 'id')) return notification(envelope);
      const id = envelope.id;
      if (!validId(id)) fatal('INVALID_ID');
      if (usedIds.has(id)) fatal('DUPLICATE_ID');
      if (usedIds.size >= LIMITS.sessionRequestIds) fatal('SESSION_LIMIT');
      usedIds.add(id);
      if (!ordinaryRecord(envelope, { required: ['jsonrpc', 'id', 'method'], optional: ['params'] })
          || envelope.jsonrpc !== '2.0' || typeof envelope.method !== 'string') return errorFrame(id, 'INVALID_REQUEST');
      const params = Object.hasOwn(envelope, 'params') ? envelope.params : {};
      if (envelope.method === 'ping') {
        return metaOnly(params) ? resultFrame(id, {}) : errorFrame(id, 'INVALID_PARAMS');
      }
      if (envelope.method === 'initialize') {
        if (phase !== 'new') return errorFrame(id, 'INVALID_REQUEST');
        if (!initializeParams(params)) return errorFrame(id, 'INVALID_PARAMS');
        const output = resultFrame(id, initializationResult());
        phase = 'awaiting_initialized'; return output;
      }
      if (phase !== 'ready') return errorFrame(id, 'NOT_INITIALIZED');
      if (envelope.method === 'tools/list') {
        return metaOnly(params) ? resultFrame(id, adapter.listTools()) : errorFrame(id, 'INVALID_PARAMS');
      }
      if (envelope.method === 'tools/call') {
        if (!callParams(params)) return errorFrame(id, 'INVALID_PARAMS');
        return runCall(id, params);
      }
      return errorFrame(id, 'METHOD_NOT_FOUND');
    }

    // Validate every caller-controlled field and static result before lifetime
    // admission. No property of the opaque backend is read or invoked here.
    const provisional = createOutlookMiAdapter({ binding: {
      principal_id: binding.principal_id, task_id: binding.task_id, attempt_id: binding.attempt_id,
    }, transport });
    for (const result of [provisional.listTools(), initializationResult()]) {
      if (Buffer.byteLength(JSON.stringify({ jsonrpc: '2.0', id: worstId, result })) + 1 > LIMITS.outputFrameBytes) {
        throw new TypeError('Invalid static bounds.');
      }
    }
    const session = Object.freeze({ handleLine, close, inspect });
    slice = claimOutlookMiSession(backend, { binding, memberId });
    // The bridge supplies a copied, validated native execution binding. This
    // final adapter has no remaining caller-controlled validation or hooks.
    adapter = createOutlookMiAdapter({ binding: slice.binding, transport });
    return session;
  } catch { throw new AdapterHostError('INVALID_CONFIGURATION', false); }
}
