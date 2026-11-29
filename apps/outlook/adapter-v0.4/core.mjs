import { Buffer } from 'node:buffer';
import { types } from 'node:util';
import { AdapterHostError, AdapterInputError, EnvironmentIncompleteError,
  createOutlookAdapter as createMailAdapter } from '../adapter-v0.3/core.mjs';
import { ADAPTER, PATTERNS, ATTACHMENT_OPERATIONS, listTools } from './contract.mjs';
import { copyBytes, dataRecord, denseArray, fields, scalarString, signalAborted } from '../adapter-v0.2/data.mjs';

export { AdapterHostError, AdapterInputError, EnvironmentIncompleteError } from '../adapter/core.mjs';

const operations = new Map(ATTACHMENT_OPERATIONS.map(operation => [operation.tool.name, operation]));
const encoder = new TextEncoder();
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const credentialHeaders = new Set([
  'authorization', 'proxy-authorization', 'cookie', 'set-cookie', 'set-cookie2',
  'authentication-info', 'proxy-authentication-info', 'x-ms-authorization-auxiliary',
  'x-access-token', 'x-refresh-token',
]);
const addListener = EventTarget.prototype.addEventListener;
const removeListener = EventTarget.prototype.removeEventListener;

function validArguments(operation, args) {
  const keys = operation.tool.inputSchema.required;
  if (!fields(args, keys)) return false;
  for (const key of ['message_id', 'attachment_id']) {
    if (!keys.includes(key)) continue;
    if (!scalarString(args[key], 1, 1024) || args[key] === '.' || args[key] === '..'
        || !new RegExp(PATTERNS.id, 'u').test(args[key])) return false;
  }
  return operation.method !== 'POST' || (fields(args.body, ['content_type', 'text'])
    && args.body.content_type === 'application/json' && scalarString(args.body.text, 1, 131072));
}

function segment(value) {
  return encodeURIComponent(value).replace(/[!'()*]/gu, character =>
    `%${character.charCodeAt(0).toString(16).toUpperCase()}`);
}

function buildRequest(operation, args) {
  const adding = operation.method === 'POST';
  let path = operation.path.replace('{message_id}', segment(args.message_id));
  if (Object.hasOwn(args, 'attachment_id')) path = path.replace('{attachment_id}', segment(args.attachment_id));
  return Object.freeze({
    operationId: operation.id, method: operation.method, target: ADAPTER.graphVersion + path,
    headers: Object.freeze(adding ? [Object.freeze({ name: 'Content-Type', value: 'application/json' })] : []),
    body: adding ? encoder.encode(args.body.text) : null,
  });
}

function isEnvironmentIncomplete(error) {
  if (error === null || (typeof error !== 'object' && typeof error !== 'function')) return false;
  // Unlike instanceof, stop before traversing any supplied Proxy prototype.
  let prototype = error;
  while (prototype !== null) {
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
  if (!dataRecord(configuration) || !dataRecord(configuration.binding) || types.isProxy(configuration.transport)) {
    throw new AdapterHostError('INVALID_CONFIGURATION');
  }
  // The predecessor owns validation and execution of all twelve existing calls.
  // Ordinary extra Host configuration fields remain allowed as before.
  const mail = createMailAdapter(configuration);
  const transport = configuration.transport;
  const binding = Object.freeze({ ...configuration.binding });
  return Object.freeze({
    listTools,
    async callTool(name, args, options = {}) {
      const operation = operations.get(name);
      if (!operation) return mail.callTool(name, args, options);
      if (!validArguments(operation, args)) throw new AdapterInputError();
      try {
        if (!fields(options, [], ['signal'])) throw new TypeError();
        signalAborted(options.signal);
      } catch { throw new AdapterHostError('INVALID_CONFIGURATION'); }
      const request = buildRequest(operation, args);
      // MCP associates a lease with this exact native signal; never wrap it.
      const context = Object.freeze({ binding, signal: options.signal });
      return toolResult(await dispatch(transport, request, context));
    },
  });
}
