import { Buffer } from 'node:buffer';
import { types } from 'node:util';
import { AdapterHostError, AdapterInputError, EnvironmentIncompleteError,
  createOutlookAdapter as createMailAdapter } from '../adapter/core.mjs';
import { ADAPTER, PATTERNS, SETTINGS_OPERATIONS, listTools } from './contract.mjs';
import { copyBytes, dataRecord, denseArray, fields, scalarString, signalAborted } from './data.mjs';

export { AdapterHostError, AdapterInputError, EnvironmentIncompleteError } from '../adapter/core.mjs';

const operations = new Map(SETTINGS_OPERATIONS.map(operation => [operation.tool.name, operation]));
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
  if (operation.method === 'GET') return fields(args, []);
  return fields(args, ['body']) && fields(args.body, ['content_type', 'text'])
    && args.body.content_type === 'application/json' && scalarString(args.body.text, 1, 65536);
}

function buildRequest(operation, args) {
  const update = operation.method === 'PATCH';
  return Object.freeze({
    operationId: operation.id, method: operation.method, target: ADAPTER.graphVersion + operation.path,
    headers: Object.freeze(update ? [Object.freeze({ name: 'Content-Type', value: 'application/json' })] : []),
    body: update ? encoder.encode(args.body.text) : null,
  });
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
    else if (!types.isProxy(error) && error instanceof EnvironmentIncompleteError) code = 'ENVIRONMENT_INCOMPLETE';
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
  // The predecessor owns validation and execution of all ten existing calls.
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
