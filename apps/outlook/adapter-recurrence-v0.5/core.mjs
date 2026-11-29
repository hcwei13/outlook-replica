import { Buffer } from 'node:buffer';
import { types } from 'node:util';
import { AdapterHostError, AdapterInputError, EnvironmentIncompleteError } from '../adapter/core.mjs';
import { copyBytes, dataRecord, denseArray, fields, scalarString, signalAborted } from '../adapter-v0.2/data.mjs';
import { ADAPTER, OPERATIONS, PATTERNS, listTools } from './contract.mjs';

export { AdapterHostError, AdapterInputError, EnvironmentIncompleteError } from '../adapter/core.mjs';

const operations = new Map(OPERATIONS.map(operation => [operation.tool.name, operation]));
const encoder = new TextEncoder();
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const credentialHeaders = new Set([
  'authorization', 'proxy-authorization', 'cookie', 'set-cookie', 'set-cookie2',
  'authentication-info', 'proxy-authentication-info', 'x-ms-authorization-auxiliary',
  'x-access-token', 'x-refresh-token',
]);
const addListener = EventTarget.prototype.addEventListener;
const removeListener = EventTarget.prototype.removeEventListener;

function validInstancesTime(value) {
  return fields(value, ['dateTime', 'timeZone'])
    && scalarString(value.dateTime, 27, 27)
    && new RegExp(PATTERNS.instancesDateTime, 'u').test(value.dateTime)
    && value.timeZone === 'UTC';
}

function validArguments(operation, args) {
  if (!fields(args, operation.tool.inputSchema.required)) return false;
  if (operation.hasId && (!scalarString(args[operation.idKey], 1, 128)
      || !new RegExp(operation.pattern, 'u').test(args[operation.idKey]))) return false;
  if (operation.id === 'event.instances') {
    return validInstancesTime(args.start) && validInstancesTime(args.end);
  }
  return !operation.hasBody || (fields(args.body, ['content_type', 'text'])
    && args.body.content_type === 'application/json' && scalarString(args.body.text, 1, 65536)
    && Buffer.byteLength(args.body.text) <= 65536);
}

function buildRequest(operation, args) {
  let target = ADAPTER.graphVersion + operation.path + (operation.hasId ? `/${args[operation.idKey]}` : '');
  if (operation.id === 'event.instances') {
    target += `/instances?startDateTime=${encodeURIComponent(args.start.dateTime + 'Z')}`
      + `&endDateTime=${encodeURIComponent(args.end.dateTime + 'Z')}`;
  }
  return Object.freeze({
    operationId: operation.id, method: operation.method,
    target,
    headers: Object.freeze(operation.hasBody
      ? [Object.freeze({ name: 'Content-Type', value: 'application/json' })] : []),
    body: operation.hasBody ? encoder.encode(args.body.text) : null,
  });
}

function isEnvironmentIncomplete(error) {
  if (error === null || (typeof error !== 'object' && typeof error !== 'function')) return false;
  let prototype = error;
  while (prototype !== null) {
    // Stop before traversing a supplied Proxy prototype, unlike instanceof.
    if (types.isProxy(prototype)) return false;
    prototype = Object.getPrototypeOf(prototype);
    if (prototype === EnvironmentIncompleteError.prototype) return true;
  }
  return false;
}

async function dispatch(transport, request, context) {
  const { signal } = context;
  if (signalAborted(signal)) throw new AdapterHostError('CANCELLED');
  let dispatched = false;
  let abortListener;
  try {
    const attempt = Promise.resolve().then(() => {
      if (signalAborted(signal)) throw new AdapterHostError('CANCELLED');
      dispatched = true;
      return transport(request, context);
    });
    const cancellation = signal && new Promise((_, reject) => {
      abortListener = () => reject(new AdapterHostError('CANCELLED', dispatched));
      addListener.call(signal, 'abort', abortListener, { once: true });
    });
    const result = await (signal ? Promise.race([attempt, cancellation]) : attempt);
    if (signalAborted(signal)) throw new AdapterHostError('CANCELLED', dispatched);
    return result;
  } catch (error) {
    let code = 'TRANSPORT_FAILURE';
    if (signalAborted(signal)) code = 'CANCELLED';
    else if (isEnvironmentIncomplete(error)) code = 'ENVIRONMENT_INCOMPLETE';
    throw new AdapterHostError(code, dispatched);
  } finally {
    if (abortListener) removeListener.call(signal, 'abort', abortListener);
  }
}

// Trusted transport response storage intentionally retains predecessor semantics:
// native byte copying allows typed subclasses/shadows, but never executes them.
function toolResult(response) {
  if (!dataRecord(response) || !Number.isInteger(response.status) || response.status < 100 || response.status > 599
      || !denseArray(response.headers)) throw new AdapterHostError('INVALID_RESPONSE', true);
  const headers = [];
  for (const header of response.headers) {
    if (!dataRecord(header) || typeof header.name !== 'string' || typeof header.value !== 'string'
        || !new RegExp(PATTERNS.headerName).test(header.name) || !new RegExp(PATTERNS.headerValue).test(header.value)) {
      throw new AdapterHostError('INVALID_RESPONSE', true);
    }
    if (credentialHeaders.has(header.name.toLowerCase())) throw new AdapterHostError('CREDENTIAL_HEADER', true);
    headers.push({ name: header.name, value: header.value });
  }
  let body = null;
  if (response.body !== null) {
    let bytes;
    try { bytes = copyBytes(response.body); }
    catch { throw new AdapterHostError('INVALID_RESPONSE', true); }
    try { body = { encoding: 'utf8', data: utf8.decode(bytes) }; }
    catch { body = { encoding: 'base64', data: Buffer.from(bytes).toString('base64') }; }
  }
  const envelope = { kind: 'http', status: response.status, headers, body };
  return { content: [{ type: 'text', text: JSON.stringify(envelope) }],
    structuredContent: envelope, isError: response.status < 200 || response.status >= 300 };
}

export function createOutlookAdapter(configuration) {
  const bindingKeys = ['principal_id', 'task_id', 'attempt_id'];
  if (!fields(configuration, ['binding', 'transport']) || !fields(configuration.binding, bindingKeys)
      || !bindingKeys.every(key => scalarString(configuration.binding[key], 1, 256))
      || typeof configuration.transport !== 'function' || types.isProxy(configuration.transport)) {
    throw new AdapterHostError('INVALID_CONFIGURATION');
  }
  const transport = configuration.transport;
  const binding = Object.freeze({ ...configuration.binding });
  return Object.freeze({
    listTools,
    async callTool(name, args, options = {}) {
      const operation = operations.get(name);
      if (!operation) throw new AdapterInputError('UNKNOWN_TOOL');
      if (!validArguments(operation, args)) throw new AdapterInputError();
      try {
        if (!fields(options, [], ['signal'])) throw new TypeError();
        signalAborted(options.signal);
      } catch { throw new AdapterHostError('INVALID_CONFIGURATION'); }
      const request = buildRequest(operation, args);
      // The exact native signal is the MCP lease key.
      const context = Object.freeze({ binding, signal: options.signal });
      return toolResult(await dispatch(transport, request, context));
    },
  });
}
