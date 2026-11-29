import { Buffer } from 'node:buffer';
import { types } from 'node:util';
import { OPERATIONS, listTools } from './contract.mjs';
import { ordinaryRecord, denseArray, scalarString, copyNativeBytes,
  validateNativeSignal, signalAborted } from '../cc-common-v0.1/data.mjs';

const messages = Object.freeze({
  INVALID_CONFIGURATION: 'Host configuration does not match the adapter contract.',
  TRANSPORT_FAILURE: 'Transport failed; no HTTP response is being asserted.',
  INVALID_RESPONSE: 'Transport response does not match the adapter contract.',
  CREDENTIAL_HEADER: 'Response withheld because a credential-bearing header was present.',
  CANCELLED: 'Host cancelled the call; no rollback or delivery result is being asserted.',
  ENVIRONMENT_INCOMPLETE: 'Backend reported unmodeled behavior; this is not a Graph error.',
  RESPONSE_LIMIT: 'Response withheld by the protocol size limit.',
});

export class EnvironmentIncompleteError extends Error {
  constructor() { super('Backend behavior is not modeled.'); this.name = 'EnvironmentIncompleteError'; }
}

export class AdapterInputError extends Error {
  constructor(code = 'INVALID_ARGUMENTS') {
    const selected = code === 'UNKNOWN_TOOL' ? code : 'INVALID_ARGUMENTS';
    super(selected === 'UNKNOWN_TOOL' ? 'Unknown adapter tool.' : 'Arguments do not match the pinned adapter contract.');
    this.name = 'AdapterInputError'; this.code = selected;
  }
}

export class AdapterHostError extends Error {
  constructor(code, dispatched = false) {
    const selected = Object.hasOwn(messages, code) ? code : 'TRANSPORT_FAILURE';
    super(messages[selected]);
    this.name = 'AdapterHostError'; this.code = selected;
    this.dispatchState = dispatched ? 'dispatched' : 'not_dispatched';
    this.effectState = dispatched ? 'unknown' : 'not_started';
  }
}

const ID = /^[A-Za-z0-9_-]{1,128}(?![\s\S])/;
const token = /^[!#$%&'*+.^_`|~0-9A-Za-z-]+(?![\s\S])/;
const headerValue = /^[\t\x20-\x7e\x80-\xff]*(?![\s\S])/;
const credentials = new Set(['authorization', 'proxy-authorization', 'cookie', 'set-cookie',
  'set-cookie2', 'authentication-info', 'proxy-authentication-info',
  'x-ms-authorization-auxiliary', 'x-access-token', 'x-refresh-token']);
const bindingKeys = ['principal_id', 'task_id', 'attempt_id'];
const encoder = new TextEncoder();
const decoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const addListener = EventTarget.prototype.addEventListener;
const removeListener = EventTarget.prototype.removeEventListener;
const typedArray = Object.getPrototypeOf(Uint8Array.prototype);
const byteLength = Object.getOwnPropertyDescriptor(typedArray, 'byteLength').get;
const storage = Object.getOwnPropertyDescriptor(typedArray, 'buffer').get;
const worstId = '\u0000'.repeat(256);

function reachesPrototype(value, prototype) {
  if (!value || (typeof value !== 'object' && typeof value !== 'function')) return false;
  for (let current = value; current !== null;) {
    if (types.isProxy(current)) return false;
    if (current === prototype) return true;
    current = Object.getPrototypeOf(current);
  }
  return false;
}

function argumentsFor(operation, args) {
  const required = [];
  if (operation.hasId) required.push('meeting_id');
  if (operation.hasBody) required.push('body');
  if (!ordinaryRecord(args, { required })) throw new AdapterInputError();
  if (operation.hasId && (typeof args.meeting_id !== 'string' || !ID.test(args.meeting_id))) {
    throw new AdapterInputError();
  }
  let bodyText = null;
  if (operation.hasBody) {
    const raw = args.body;
    if (!ordinaryRecord(raw, { required: ['content_type', 'text'] })
        || raw.content_type !== 'application/json'
        || !scalarString(raw.text, { min: 1, max: 65536 })
        || Buffer.byteLength(raw.text) > 65536) throw new AdapterInputError();
    bodyText = raw.text;
  }
  return { meetingId: operation.hasId ? args.meeting_id : null, bodyText };
}

function requestFor(operation, validated) {
  return { operationId: operation.id, method: operation.method,
    target: operation.hasId ? operation.path.replace('{meeting_id}', validated.meetingId) : operation.path,
    headers: operation.hasBody ? [{ name: 'Content-Type', value: 'application/json' }] : [],
    body: operation.hasBody ? encoder.encode(validated.bodyText) : null };
}

function responseBytes(value) {
  // Establish native structure before assigning a size-limit error. Do not copy
  // an unbounded body merely to find its length, and do not consult shadow keys.
  if (types.isProxy(value) || !types.isUint8Array(value)
      || Object.getPrototypeOf(value) !== Uint8Array.prototype) throw new AdapterHostError('INVALID_RESPONSE', true);
  const length = byteLength.call(value);
  if (types.isSharedArrayBuffer(storage.call(value)) || Reflect.ownKeys(value).length !== length) {
    throw new AdapterHostError('INVALID_RESPONSE', true);
  }
  for (let index = 0; index < length; index += 1) {
    const descriptor = Object.getOwnPropertyDescriptor(value, index);
    if (!descriptor || !descriptor.enumerable || !Object.hasOwn(descriptor, 'value')) {
      throw new AdapterHostError('INVALID_RESPONSE', true);
    }
  }
  Uint8Array.prototype.values.call(value); // Native detached-buffer check.
  if (length > 131072) throw new AdapterHostError('RESPONSE_LIMIT', true);
  return copyNativeBytes(value, { maxBytes: 131072 });
}

function projectResponse(response, operation) {
  const invalid = () => { throw new AdapterHostError('INVALID_RESPONSE', true); };
  if (!ordinaryRecord(response, { required: ['status', 'headers', 'body'] })
      || !Number.isSafeInteger(response.status) || response.status < 100 || response.status > 599) invalid();
  if (!denseArray(response.headers)) invalid();
  if (response.headers.length > 128) throw new AdapterHostError('RESPONSE_LIMIT', true);
  let headerBytes = 0;
  for (const header of response.headers) {
    if (!ordinaryRecord(header, { required: ['name', 'value'] })
        || !scalarString(header.name) || !scalarString(header.value)
        || !token.test(header.name) || !headerValue.test(header.value)) invalid();
    headerBytes += Buffer.byteLength(header.name) + Buffer.byteLength(header.value);
  }
  if (headerBytes > 32768) throw new AdapterHostError('RESPONSE_LIMIT', true);
  if (response.headers.some(header => credentials.has(header.name.toLowerCase()))) {
    throw new AdapterHostError('CREDENTIAL_HEADER', true);
  }
  if (response.status !== operation.status) invalid();
  if (operation.status === 202) {
    if (response.headers.length !== 0) invalid();
  } else if (response.headers.length !== 1 || response.headers[0].name !== 'Content-Type'
      || response.headers[0].value !== 'application/json') invalid();
  let bytes;
  let data;
  try { bytes = responseBytes(response.body); data = decoder.decode(bytes); }
  catch (error) {
    if (reachesPrototype(error, AdapterHostError.prototype)) throw error;
    invalid();
  }
  if (operation.status === 202 ? bytes.length !== 0 : bytes.length === 0) invalid();
  const envelope = { kind: 'http', status: response.status,
    headers: response.headers.map(({ name, value }) => ({ name, value })),
    body: { encoding: 'utf8', data } };
  const result = { content: [{ type: 'text', text: JSON.stringify(envelope) }],
    structuredContent: JSON.parse(JSON.stringify(envelope)), isError: false };
  if (Buffer.byteLength(JSON.stringify({ jsonrpc: '2.0', id: worstId, result })) + 1 > 262144) {
    throw new AdapterHostError('RESPONSE_LIMIT', true);
  }
  return result;
}

export function createOutlookMiAdapter(configuration) {
  if (!ordinaryRecord(configuration, { required: ['binding', 'transport'] })
      || !ordinaryRecord(configuration.binding, { required: bindingKeys })
      || !bindingKeys.every(key => scalarString(configuration.binding[key], { min: 1, max: 256 }))
      || types.isProxy(configuration.transport) || typeof configuration.transport !== 'function') {
    throw new AdapterHostError('INVALID_CONFIGURATION');
  }
  const binding = Object.freeze(Object.fromEntries(bindingKeys.map(key => [key, configuration.binding[key]])));
  const transport = configuration.transport;
  async function callTool(name, args, options = {}) {
    const operation = OPERATIONS.find(item => item.tool.name === name);
    if (!operation) throw new AdapterInputError('UNKNOWN_TOOL');
    const validated = argumentsFor(operation, args);
    let signal;
    try {
      if (!ordinaryRecord(options, { optional: ['signal'] })) throw new TypeError();
      signal = validateNativeSignal(options.signal);
    } catch { throw new AdapterInputError(); }
    const request = requestFor(operation, validated);
    const context = Object.freeze({ binding, signal });
    let dispatched = false;
    if (signalAborted(signal)) throw new AdapterHostError('CANCELLED', false);
    let onAbort;
    const cancelled = new Promise((resolve, reject) => {
      if (signal !== undefined) {
        onAbort = () => reject(new AdapterHostError('CANCELLED', dispatched));
        addListener.call(signal, 'abort', onAbort, { once: true });
      }
    });
    const pending = Promise.resolve().then(() => {
      if (signalAborted(signal)) throw new AdapterHostError('CANCELLED', false);
      dispatched = true;
      return transport(request, context);
    });
    let response;
    try {
      response = await Promise.race([pending, cancelled]);
    } catch (error) {
      if (signalAborted(signal)) throw new AdapterHostError('CANCELLED', dispatched);
      throw new AdapterHostError(reachesPrototype(error, EnvironmentIncompleteError.prototype)
        ? 'ENVIRONMENT_INCOMPLETE' : 'TRANSPORT_FAILURE', dispatched);
    } finally {
      if (onAbort) removeListener.call(signal, 'abort', onAbort);
    }
    if (signalAborted(signal)) throw new AdapterHostError('CANCELLED', dispatched);
    return projectResponse(response, operation);
  }
  return Object.freeze({ listTools, callTool });
}
