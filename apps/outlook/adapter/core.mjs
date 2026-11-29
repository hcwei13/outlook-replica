import { Buffer } from 'node:buffer';
import { ADAPTER, OPERATIONS, PATTERNS, listTools } from './contract.mjs';

const encoder = new TextEncoder();
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const operations = new Map(OPERATIONS.map(operation => [operation.tool.name, operation]));
const credentialHeaders = new Set([
  'authorization', 'proxy-authorization', 'cookie', 'set-cookie', 'set-cookie2',
  'authentication-info', 'proxy-authentication-info', 'x-ms-authorization-auxiliary',
  'x-access-token', 'x-refresh-token',
]);
const hostMessages = Object.freeze({
  INVALID_CONFIGURATION: 'Host configuration does not match the adapter contract.',
  TRANSPORT_FAILURE: 'Transport failed; no HTTP response is being asserted.',
  INVALID_RESPONSE: 'Transport response does not match the adapter contract.',
  CREDENTIAL_HEADER: 'Response withheld because a credential-bearing header was present.',
  CANCELLED: 'Host cancelled the call; no rollback or delivery result is being asserted.',
  ENVIRONMENT_INCOMPLETE: 'Backend reported unmodeled behavior; this is not a Graph error.',
});

export class AdapterInputError extends Error {
  constructor(code = 'INVALID_ARGUMENTS') {
    super(code === 'UNKNOWN_TOOL' ? 'Unknown adapter tool.' : 'Arguments do not match the pinned adapter contract.');
    this.name = 'AdapterInputError';
    this.code = code;
  }
}

export class AdapterHostError extends Error {
  constructor(code, dispatched = false) {
    super(hostMessages[code]);
    this.name = 'AdapterHostError';
    this.code = code;
    this.dispatchState = dispatched ? 'dispatched' : 'not_dispatched';
    this.effectState = dispatched ? 'unknown' : 'not_started';
  }
}

// A simulated transport can refuse unsupported behavior without inventing HTTP.
export class EnvironmentIncompleteError extends Error {
  constructor() {
    super('Backend behavior is not modeled.');
    this.name = 'EnvironmentIncompleteError';
  }
}

function isRecord(value) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  const prototype = Object.getPrototypeOf(value);
  if (prototype !== Object.prototype && prototype !== null) return false;
  return Reflect.ownKeys(value).every(key => {
    const descriptor = Object.getOwnPropertyDescriptor(value, key);
    return typeof key === 'string' && descriptor.enumerable && Object.hasOwn(descriptor, 'value');
  });
}

// Only the small, fixed INPUT-schema vocabulary above is evaluated here. This is
// not a general JSON Schema validator and never validates Graph business fields.
function matchesInput(value, schema) {
  if (schema.type === 'object' && !isRecord(value)) return false;
  if (schema.type === 'array' && (!Array.isArray(value) || Object.keys(value).length !== value.length)) return false;
  if (schema.type === 'string' && (typeof value !== 'string' || !value.isWellFormed())) return false;
  if (schema.enum && !schema.enum.includes(value)) return false;
  if (schema.not && matchesInput(value, schema.not)) return false;
  if (typeof value === 'string') {
    if (schema.minLength !== undefined && [...value].length < schema.minLength) return false;
    if (schema.pattern && !new RegExp(schema.pattern).test(value)) return false;
  }
  if (schema.required && schema.required.some(key => !Object.hasOwn(value, key))) return false;
  if (schema.properties) {
    for (const key of Object.keys(value)) {
      if (!Object.hasOwn(schema.properties, key)) return false;
      if (!matchesInput(value[key], schema.properties[key])) return false;
    }
  }
  if (schema.items) {
    for (let index = 0; index < value.length; index += 1) {
      const descriptor = Object.getOwnPropertyDescriptor(value, index);
      if (!descriptor || !Object.hasOwn(descriptor, 'value') || !matchesInput(descriptor.value, schema.items)) return false;
    }
  }
  return true;
}

function encodeSegment(value) {
  return encodeURIComponent(value).replace(/[!'()*]/g, char => `%${char.charCodeAt(0).toString(16).toUpperCase()}`);
}

function requestTarget(operation, args) {
  let path = ADAPTER.graphVersion + operation.path.replace(/\{(folder_id|message_id)\}/g, (_, key) => encodeSegment(args[key]));
  if (args.format === 'mime') path += '/$value';
  if (Object.hasOwn(args, 'next_link')) {
    // Deliberately no URL normalization or decoding: aliases and cross-mailbox
    // paths require a later contract version, not a wider network capability.
    const prefix = ADAPTER.graphOrigin + path;
    if (!args.next_link.startsWith(prefix)) throw new AdapterInputError();
    const suffix = args.next_link.slice(prefix.length);
    if (suffix !== '' && (!suffix.startsWith('?') || !new RegExp(PATTERNS.query).test(suffix.slice(1)))) {
      throw new AdapterInputError();
    }
    return path + suffix;
  }
  if (Object.hasOwn(args, 'query')) {
    return `${path}?${args.query}`;
  }
  return path;
}

function buildRequest(operation, args) {
  const headers = (args.headers ?? []).map(header => Object.freeze({ ...header }));
  if (args.body) headers.push(Object.freeze({ name: 'Content-Type', value: args.body.content_type }));
  return Object.freeze({
    operationId: operation.id,
    method: operation.method,
    target: requestTarget(operation, args),
    headers: Object.freeze(headers),
    body: args.body ? encoder.encode(args.body.text) : null,
  });
}

async function dispatch(transport, request, context) {
  const { signal } = context;
  if (signal?.aborted) throw new AdapterHostError('CANCELLED');
  let dispatched = false;
  let abortListener;
  try {
    const attempt = Promise.resolve().then(() => {
      if (signal?.aborted) throw new AdapterHostError('CANCELLED');
      dispatched = true;
      return transport(request, context);
    });
    const cancellation = signal && new Promise((_, reject) => {
      abortListener = () => reject(new AdapterHostError('CANCELLED', dispatched));
      signal.addEventListener('abort', abortListener, { once: true });
    });
    const response = await (signal ? Promise.race([attempt, cancellation]) : attempt);
    if (signal?.aborted) throw new AdapterHostError('CANCELLED', dispatched);
    return response;
  } catch (error) {
    // Neither exception text, cause, AbortSignal.reason nor a transport stack is
    // forwarded. They can contain credentials. No branch retries the operation.
    let code = 'TRANSPORT_FAILURE';
    if (signal?.aborted) code = 'CANCELLED';
    else if (error instanceof EnvironmentIncompleteError) code = 'ENVIRONMENT_INCOMPLETE';
    throw new AdapterHostError(code, dispatched);
  } finally {
    if (abortListener) signal.removeEventListener('abort', abortListener);
  }
}

function encodeBody(body) {
  if (body === null) return null;
  const bytes = Uint8Array.from(body);
  try {
    return { encoding: 'utf8', data: utf8.decode(bytes) };
  } catch {
    return { encoding: 'base64', data: Buffer.from(bytes).toString('base64') };
  }
}

function toolResult(response) {
  if (!isRecord(response) || !Number.isInteger(response.status) || response.status < 100 || response.status > 599
      || !Array.isArray(response.headers) || !(response.body === null || response.body instanceof Uint8Array)) {
    throw new AdapterHostError('INVALID_RESPONSE', true);
  }
  const headers = [];
  for (const header of response.headers) {
    if (!isRecord(header) || typeof header.name !== 'string' || typeof header.value !== 'string'
        || !new RegExp(PATTERNS.headerName).test(header.name) || !new RegExp(PATTERNS.headerValue).test(header.value)) {
      throw new AdapterHostError('INVALID_RESPONSE', true);
    }
    if (credentialHeaders.has(header.name.toLowerCase())) throw new AdapterHostError('CREDENTIAL_HEADER', true);
    headers.push({ name: header.name, value: header.value });
  }
  // Select fields explicitly. Private transport metadata cannot be spread into
  // agent-visible content. JSON bodies are never parsed and re-stringified.
  const envelope = { kind: 'http', status: response.status, headers, body: encodeBody(response.body) };
  return {
    content: [{ type: 'text', text: JSON.stringify(envelope) }],
    structuredContent: envelope,
    isError: response.status < 200 || response.status >= 300,
  };
}

export function createOutlookAdapter(configuration) {
  if (!isRecord(configuration)) throw new AdapterHostError('INVALID_CONFIGURATION');
  const { transport, binding } = configuration;
  if (typeof transport !== 'function' || !isRecord(binding)
      || Object.keys(binding).length !== 3
      || ['principal_id', 'task_id', 'attempt_id'].some(key =>
        typeof binding[key] !== 'string' || !binding[key].isWellFormed() || !new RegExp(PATTERNS.id).test(binding[key]))) {
    throw new AdapterHostError('INVALID_CONFIGURATION');
  }
  const fixedBinding = Object.freeze({ ...binding });
  return Object.freeze({
    listTools,
    async callTool(name, args, options = {}) {
      const operation = operations.get(name);
      if (!operation) throw new AdapterInputError('UNKNOWN_TOOL');
      if (!matchesInput(args, operation.tool.inputSchema)) throw new AdapterInputError();
      if (!isRecord(options) || Object.keys(options).some(key => key !== 'signal')
          || (options.signal !== undefined && !(options.signal instanceof AbortSignal))) {
        throw new AdapterHostError('INVALID_CONFIGURATION');
      }
      const request = buildRequest(operation, args);
      const context = Object.freeze({ binding: fixedBinding, signal: options.signal });
      const response = await dispatch(transport, request, context);
      return toolResult(response);
    },
  });
}
