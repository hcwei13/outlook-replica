import { Buffer } from 'node:buffer';
import { types } from 'node:util';
import { AdapterHostError, AdapterInputError, EnvironmentIncompleteError } from '../adapter/core.mjs';
import { copyBytes, denseArray, fields, scalarString, signalAborted } from '../adapter-v0.2/data.mjs';
import { encodeUploadFrame } from '../adapter-upload-v0.1/core.mjs';
import { NEW3 } from '../adapter-upload-v0.1/contract.mjs';
import { OPERATIONS as ORDINARY_OPERATIONS } from '../unified-v0.3/contract.mjs';
import { readUnifiedUploadOutcome, isUnifiedUploadPrecommitError } from '../backend-unified-mail-actions-v0.1/core.mjs';

import { MAIL_ACTIONS } from './contract.mjs';

const executionKeys = ['principal_id', 'task_id', 'attempt_id'];
const mailboxKeys = ['principal_id', 'tenant_id', 'mailbox_id'];
const routes = ['mailTransport', 'settingsTransport', 'contactsTransport', 'calendarTransport'];
const allowedScopes = ['Mail.ReadBasic', 'Mail.Read', 'Mail.ReadWrite', 'Mail.Send'];
const uploadOperations = new Map(NEW3.map(operation => [operation.tool.name, operation.id]));
const ownerNames = new Set(ORDINARY_OPERATIONS.filter(operation =>
  operation.id.startsWith('mail.') || operation.id.startsWith('folders.')).map(operation => operation.tool.name));
const settingsOperations = new Set(['mailbox_settings.get', 'mailbox_settings.update']);

export function uploadOperation(name) { return uploadOperations.get(name); }
const actionOperations = new Map(MAIL_ACTIONS.map(operation => [operation.tool.name, operation]));
export function actionOperation(name) { return actionOperations.get(name); }
export function ownsMail(name) { return ownerNames.has(name) || uploadOperations.has(name) || actionOperations.has(name); }

const actionEncoder = new TextEncoder();
const actionDecoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const nativeAdd = AbortSignal.prototype.addEventListener;
const nativeRemove = AbortSignal.prototype.removeEventListener;
function actionRequest(operation, args) {
  if (!fields(args, ['message_id', 'body'], ['headers'])
      || !scalarString(args.message_id, 1, 1024) || Buffer.byteLength(args.message_id) > 1024
      || /[\u0000-\u001f\u007f]/u.test(args.message_id) || ['.', '..'].includes(args.message_id)
      || !fields(args.body, ['content_type', 'text']) || args.body.content_type !== 'application/json'
      || !scalarString(args.body.text, 0, 262144) || Buffer.byteLength(args.body.text) > 262144
      || (Object.hasOwn(args, 'headers') && !denseArray(args.headers, 128))) throw new AdapterInputError();
  const headers = [];
  let headerBytes = 0;
  for (const header of args.headers ?? []) {
    if (!fields(header, ['name', 'value']) || !scalarString(header.name, 1, 32)
        || !/^(?:prefer|accept)$/iu.test(header.name) || !scalarString(header.value, 0, 32768)
        || /[^\t\x20-\x7e\x80-\xff]/u.test(header.value)) throw new AdapterInputError();
    headerBytes += Buffer.byteLength(header.name) + Buffer.byteLength(header.value);
    if (headerBytes > 32768) throw new AdapterInputError();
    headers.push(Object.freeze({ name: header.name, value: header.value }));
  }
  headers.push(Object.freeze({ name: 'Content-Type', value: 'application/json' }));
  const segment = encodeURIComponent(args.message_id).replace(/[!'()*]/gu,
    character => '%' + character.charCodeAt(0).toString(16).toUpperCase());
  return Object.freeze({ operationId: operation.id, method: 'POST',
    target: '/v1.0' + operation.path.replace('{message_id}', segment), headers: Object.freeze(headers),
    body: actionEncoder.encode(args.body.text) });
}
function actionResult(operation, response) {
  try {
    if (!fields(response, ['status', 'headers', 'body']) || !denseArray(response.headers, 1)) throw new TypeError();
    const expected = operation.id === 'mail.copy' ? 201 : 202;
    if (response.status !== expected) throw new TypeError();
    const headers = response.headers.map(header => {
      if (!fields(header, ['name', 'value']) || header.name !== 'Content-Type'
          || header.value !== 'application/json') throw new TypeError();
      return { name: header.name, value: header.value };
    });
    const raw = response.body === null ? null : copyBytes(response.body, 131072);
    if (expected === 202 && (headers.length !== 0 || (raw !== null && raw.byteLength !== 0))) throw new TypeError();
    if (expected === 201 && (headers.length !== 1 || raw === null || raw.byteLength === 0)) throw new TypeError();
    // Keep native JSON bytes exactly; no user-controlled serialization or Graph defaults.
    const envelope = { kind: 'http', status: expected, headers,
      body: raw === null ? null : { encoding: 'utf8', data: actionDecoder.decode(raw) } };
    return { content: [{ type: 'text', text: JSON.stringify(envelope) }], structuredContent: envelope, isError: false };
  } catch { throw new AdapterHostError('INVALID_RESPONSE', true); }
}
export async function invokeMailAction(transport, name, args, context) {
  const operation = actionOperation(name);
  if (!operation) throw new AdapterInputError('UNKNOWN_TOOL');
  const request = actionRequest(operation, args);
  const signal = context.signal;
  if (signalAborted(signal)) throw new AdapterHostError('CANCELLED');
  let dispatched = false, listener;
  try {
    // Deliberately the same public scheduling boundary as ordinary mail. There
    // is no await/caller hook inside the native admission→publication span.
    const attempt = Promise.resolve().then(() => {
      if (signalAborted(signal)) throw new AdapterHostError('CANCELLED');
      dispatched = true;
      return transport(request, context);
    });
    const cancellation = new Promise((resolve, reject) => {
      listener = () => reject(new AdapterHostError('CANCELLED', dispatched));
      nativeAdd.call(signal, 'abort', listener, { once: true });
    });
    const response = await Promise.race([attempt, cancellation]);
    if (signalAborted(signal)) throw new AdapterHostError('CANCELLED', dispatched);
    return actionResult(operation, response);
  } catch (error) {
    if (signalAborted(signal)) throw new AdapterHostError('CANCELLED', dispatched);
    if (error instanceof EnvironmentIncompleteError) throw new AdapterHostError('ENVIRONMENT_INCOMPLETE', dispatched);
    if (error instanceof AdapterHostError && error.code === 'INVALID_RESPONSE') throw error;
    throw new AdapterHostError('TRANSPORT_FAILURE', dispatched);
  } finally { if (listener) nativeRemove.call(signal, 'abort', listener); }
}

// Descriptor-only preflight precedes any private connection issuance. Every
// transport is captured, so later caller configuration mutation cannot reroute.
function prepareUploadConfiguration(configuration) {
  if (!fields(configuration, ['binding', 'mailbox_binding', 'scopes', 'uploadOwner', ...routes])
      || !fields(configuration.binding, executionKeys)
      || !executionKeys.every(key => scalarString(configuration.binding[key], 1, 256))
      || !fields(configuration.mailbox_binding, mailboxKeys)
      || !mailboxKeys.every(key => scalarString(configuration.mailbox_binding[key], 1, 256))
      || configuration.binding.principal_id !== configuration.mailbox_binding.principal_id
      || !denseArray(configuration.scopes, allowedScopes.length)
      || !configuration.scopes.every(scope => allowedScopes.includes(scope))
      || new Set(configuration.scopes).size !== configuration.scopes.length
      || !routes.every(key => typeof configuration[key] === 'function' && !types.isProxy(configuration[key]))) {
    throw new AdapterHostError('INVALID_CONFIGURATION');
  }
  return Object.freeze({ ...configuration,
    binding: Object.freeze({ ...configuration.binding }),
    mailbox_binding: Object.freeze({ ...configuration.mailbox_binding }),
    scopes: Object.freeze([...configuration.scopes]) });
}

export function connectionConfiguration(configuration) {
  return { uploadOwner: configuration.uploadOwner, mailTransport: configuration.mailTransport,
    binding: configuration.binding, mailbox_binding: configuration.mailbox_binding, scopes: configuration.scopes };
}

export function ordinaryMailRoute(configuration) {
  return function transport(request, context) {
    if (settingsOperations.has(request.operationId)) return configuration.settingsTransport(request, context);
    return configuration.mailTransport(request, { binding: context.binding,
      mailbox_binding: configuration.mailbox_binding, signal: context.signal });
  };
}

export function callSignal(options) {
  try {
    if (!fields(options, [], ['signal'])) throw new TypeError();
    signalAborted(options.signal); // Native brand check even for aborted signals.
    return options.signal ?? new AbortController().signal;
  } catch { throw new AdapterHostError('INVALID_CONFIGURATION'); }
}

export function incompleteOutcome(effect) {
  return { kind: 'environment_incomplete', effect,
    message: 'The local environment cannot complete this operation.' };
}

// Canonical outcome authority exists only in the backend's private WeakMap.
// This function never consumes a caller-writable success/effect marker. The
// backend owns both request and response codec contexts and does not retry.
export function invokeUpload(connection, operationId, args, signal) {
  try {
    const raw = connection.call(operationId, args, { signal });
    return readUnifiedUploadOutcome(raw) ?? incompleteOutcome('unknown');
  } catch (error) {
    return incompleteOutcome(isUnifiedUploadPrecommitError(error) ? 'none' : 'unknown');
  }
}

export function uploadLine(id, outcome) {
  const encoded = encodeUploadFrame(id, outcome);
  if (!encoded.ok) throw new AdapterHostError('INVALID_RESPONSE', true);
  // Frozen codec returns exactly one LF. handleLine's contract is LF-free.
  return Buffer.from(encoded.value).toString('utf8').slice(0, -1);
}

export function uploadResult(outcome) {
  // Only NEW3's canonical codec-owned JSON is parsed. Ordinary HTTP result
  // bodies bypass this helper and remain byte-for-byte predecessor output.
  return JSON.parse(uploadLine(0, outcome)).result;
}

const baseKeys = ['binding', 'mailbox_binding', 'scopes', 'uploadOwner',
  'mailTransport', 'settingsTransport', 'contactsTransport', 'calendarTransport'];
const calendarKeys = ['principal_id', 'tenant_id', 'mailbox_id', 'calendar_id'];

// Closed descriptor-only data validation before any irreversible native claim.
export function prepareBaseConfiguration(input) {
  if (!fields(input, [...baseKeys, 'calendar_binding'])
      || !fields(input.calendar_binding, calendarKeys)
      || !calendarKeys.every(key => scalarString(input.calendar_binding[key], 1, 256))) {
    throw new AdapterHostError('INVALID_CONFIGURATION');
  }
  const base = prepareUploadConfiguration(Object.fromEntries(baseKeys.map(key => [key, input[key]])));
  if (!calendarKeys.slice(0, 3).every(key => input.calendar_binding[key] === base.mailbox_binding[key])) {
    throw new AdapterHostError('INVALID_CONFIGURATION');
  }
  return Object.freeze({ ...base, calendar_binding: Object.freeze({ ...input.calendar_binding }) });
}

export function prepareConfiguration(input, mode = 'direct') {
  const extra = mode === 'mcp' ? 'meetingAdmission' : 'meetingTransport';
  if (!fields(input, [...baseKeys, 'calendar_binding', extra])
      || (mode !== 'direct' && mode !== 'mcp')
      || (mode === 'direct' && (typeof input.meetingTransport !== 'function' || types.isProxy(input.meetingTransport)))) {
    throw new AdapterHostError('INVALID_CONFIGURATION');
  }
  const base = prepareBaseConfiguration(Object.fromEntries([...baseKeys, 'calendar_binding'].map(key => [key, input[key]])));
  // Never inspect a property of the opaque admission capability.
  return Object.freeze({ ...base, [extra]: input[extra] });
}

