import { Buffer } from 'node:buffer';
import { createHash, randomUUID } from 'node:crypto';
import { isProxy, isSharedArrayBuffer, isUint8Array } from 'node:util/types';
import { EnvironmentIncompleteError } from '../adapter/core.mjs';
import { PATTERNS } from '../adapter/contract.mjs';
import { ATTACHMENT_FIELDS, CREATE_FIELDS, CREATE_OPTIONAL_FIELDS, FIELDS, LIMITS, METHODS, PATCH_FIELDS, PROFILE, SCOPES } from './profile.mjs';

const bindingKeys = ['principal_id', 'task_id', 'attempt_id'];
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const encoder = new TextEncoder();
const signalAborted = Object.getOwnPropertyDescriptor(AbortSignal.prototype, 'aborted').get;
const typedArrayPrototype = Object.getPrototypeOf(Uint8Array.prototype);
const byteLengthOf = Object.getOwnPropertyDescriptor(typedArrayPrototype, 'byteLength').get;
const bufferOf = Object.getOwnPropertyDescriptor(typedArrayPrototype, 'buffer').get;
const hostMessages = Object.freeze({
  INVALID_CONFIGURATION: 'Configuration is outside the synthetic state profile.',
  BINDING_MISMATCH: 'Host binding does not match this state instance.',
  INVALID_SNAPSHOT: 'Snapshot is not an unchanged token issued by this instance.',
  INVALID_SUBMISSION: 'Submission is not pending in this state instance.',
  REVISION_CONFLICT: 'Expected revision does not match the current Host revision.',
  CAPACITY: 'Synthetic state profile capacity is exhausted.',
});

export class OutlookStateHostError extends Error {
  constructor(code) {
    super(hostMessages[code]);
    this.name = 'OutlookStateHostError';
    this.code = code;
  }
}

function modeled(condition) {
  if (!condition) throw new EnvironmentIncompleteError();
}

function record(value, required, optional = []) {
  modeled(value !== null && typeof value === 'object' && !isProxy(value) && !Array.isArray(value));
  const prototype = Object.getPrototypeOf(value);
  modeled(prototype === Object.prototype || prototype === null);
  const keys = Reflect.ownKeys(value);
  modeled(keys.length <= required.length + optional.length);
  for (const key of keys) {
    const descriptor = Object.getOwnPropertyDescriptor(value, key);
    modeled(typeof key === 'string' && (required.includes(key) || optional.includes(key))
      && descriptor.enumerable && Object.hasOwn(descriptor, 'value'));
  }
  modeled(required.every(key => Object.hasOwn(value, key)));
  return value;
}

function array(value, limit) {
  modeled(!isProxy(value) && Array.isArray(value) && Object.getPrototypeOf(value) === Array.prototype
    && value.length <= limit && Reflect.ownKeys(value).length === value.length + 1);
  for (let index = 0; index < value.length; index += 1) {
    const descriptor = Object.getOwnPropertyDescriptor(value, index);
    modeled(descriptor && descriptor.enumerable && Object.hasOwn(descriptor, 'value'));
  }
  return value;
}

function text(value, limit, nonempty = false) {
  modeled(typeof value === 'string' && value.isWellFormed()
    && (!nonempty || value.length > 0) && Buffer.byteLength(value, 'utf8') <= limit);
  return value;
}

function identifier(value) {
  text(value, LIMITS.idBytes, true);
  modeled(value !== '.' && value !== '..' && !/[\u0000-\u001f\u007f]/u.test(value));
  return value;
}

function timestamp(value) {
  modeled(typeof value === 'string' && value.length === 24
    && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/u.test(value));
  const milliseconds = Date.parse(value);
  modeled(Number.isFinite(milliseconds) && new Date(milliseconds).toISOString() === value);
  return value;
}

function sha256(bytes) {
  return createHash('sha256').update(bytes).digest('hex');
}

// Bounded duplicate-key/depth scan before JSON.parse. It is not a Graph schema
// parser: JSON.parse checks grammar, then the narrow profile checks every field.
function parseJson(source, limit) {
  text(source, limit, true);
  let cursor = 0;
  function whitespace() {
    while (cursor < source.length && /[ \t\r\n]/u.test(source[cursor])) cursor += 1;
  }
  function stringToken() {
    modeled(source[cursor] === '"');
    const start = cursor++;
    while (cursor < source.length) {
      const character = source[cursor++];
      if (character === '"') return JSON.parse(source.slice(start, cursor));
      if (character === '\\') cursor += 1;
    }
    throw new EnvironmentIncompleteError();
  }
  function value(depth) {
    modeled(depth <= LIMITS.jsonDepth);
    whitespace();
    const opening = source[cursor];
    if (opening === '"') {
      stringToken();
      return;
    }
    if (opening === '{' || opening === '[') {
      const closing = opening === '{' ? '}' : ']';
      const keys = new Set();
      cursor += 1;
      whitespace();
      if (source[cursor] === closing) { cursor += 1; return; }
      while (true) {
        if (opening === '{') {
          whitespace();
          const key = stringToken();
          modeled(!keys.has(key));
          keys.add(key);
          whitespace();
          modeled(source[cursor++] === ':');
        }
        value(depth + 1);
        whitespace();
        if (source[cursor] === closing) { cursor += 1; return; }
        modeled(source[cursor++] === ',');
      }
    }
    const start = cursor;
    while (cursor < source.length && !/[,\]} \t\r\n]/u.test(source[cursor])) cursor += 1;
    modeled(cursor > start);
  }
  try {
    value(0);
    whitespace();
    modeled(cursor === source.length);
    return JSON.parse(source);
  } catch {
    // Never forward parser text or input fragments to a caller.
    throw new EnvironmentIncompleteError();
  }
}

function recipients(value) {
  return array(value, LIMITS.recipients).map(recipient => {
    record(recipient, ['emailAddress']);
    const email = record(recipient.emailAddress, ['address'], ['name']);
    const address = text(email.address, LIMITS.addressBytes, true);
    modeled(!/[\u0000-\u001f\u007f]/u.test(address));
    const result = { address };
    if (Object.hasOwn(email, 'name')) result.name = text(email.name, LIMITS.nameBytes);
    return { emailAddress: result };
  });
}

function patchValue(key, value) {
  if (key === 'subject') return text(value, LIMITS.subjectBytes);
  if (key === 'isRead') { modeled(typeof value === 'boolean'); return value; }
  if (key === 'body') {
    record(value, ['contentType', 'content']);
    modeled(value.contentType === 'text' || value.contentType === 'html');
    return { contentType: value.contentType, content: text(value.content, LIMITS.bodyBytes) };
  }
  return recipients(value);
}

function replyPayload(value) {
  record(value, [], ['comment', 'message']);
  modeled(Object.keys(value).length === 1);
  if (Object.hasOwn(value, 'comment')) return { comment: text(value.comment, LIMITS.bodyBytes) };
  record(value.message, ['body']);
  return { message: { body: patchValue('body', value.message.body) } };
}

function label(value) {
  text(value, LIMITS.nameBytes, true);
  modeled(!/[\u0000-\u001f\u007f]/u.test(value));
  return value;
}

function attachmentValue(value, stored = false) {
  record(value, stored ? ATTACHMENT_FIELDS : ['@odata.type', 'name', 'contentBytes'],
    stored ? [] : ['contentType', 'isInline', 'contentId']);
  modeled(value['@odata.type'] === '#microsoft.graph.fileAttachment');
  const name = label(value.name);
  const contentBytes = text(value.contentBytes, LIMITS.attachmentBase64Chars);
  modeled(/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?(?![\s\S])/u.test(contentBytes));
  const bytes = Buffer.from(contentBytes, 'base64');
  modeled(bytes.length <= LIMITS.attachmentBytes && bytes.toString('base64') === contentBytes);
  const contentType = Object.hasOwn(value, 'contentType') ? value.contentType : 'application/octet-stream';
  text(contentType, LIMITS.contentTypeBytes, true);
  modeled(/^[!#$%&'*+.^_`|~0-9A-Za-z-]+\/[!#$%&'*+.^_`|~0-9A-Za-z-]+(?![\s\S])/u.test(contentType));
  const isInline = Object.hasOwn(value, 'isInline') ? value.isInline : false;
  modeled(typeof isInline === 'boolean');
  const contentId = Object.hasOwn(value, 'contentId') ? value.contentId : null;
  if (contentId !== null) label(contentId);
  const metadata = { '@odata.type': value['@odata.type'], name, contentType,
    size: bytes.length, isInline, contentId, contentBytes };
  if (!stored) return metadata;
  modeled(Number.isSafeInteger(value.size) && value.size === bytes.length);
  return storedAttachment(metadata, identifier(value.id), timestamp(value.lastModifiedDateTime));
}

function storedAttachment(value, id, lastModifiedDateTime) {
  // Deliberate field order; decoded bytes never become part of a message body.
  return { '@odata.type': value['@odata.type'], id, name: value.name,
    contentType: value.contentType, size: value.size, isInline: value.isInline,
    contentId: value.contentId, lastModifiedDateTime, contentBytes: value.contentBytes };
}

function ownedAttachments(state, messageId) {
  return state.attachments.filter(item => item.message_id === messageId).map(item => item.attachment);
}

function reparentAttachments(state, beforeId, afterId) {
  for (const item of state.attachments) {
    if (item.message_id === beforeId) item.message_id = afterId;
  }
}

function requestPayload(request, maximum) {
  modeled(isUint8Array(request.body));
  let bodyText;
  try {
    modeled(byteLengthOf.call(request.body) <= maximum
      && !isSharedArrayBuffer(bufferOf.call(request.body)));
    // Native typed storage is copied once, without invoking a caller iterator.
    bodyText = utf8.decode(new Uint8Array(request.body));
  } catch { throw new EnvironmentIncompleteError(); }
  return parseJson(bodyText, maximum);
}

function seedState(source) {
  const seed = record(parseJson(source, LIMITS.stateBytes), [
    'clock', 'drafts_folder_id', 'sent_items_folder_id', 'folders', 'messages', 'submissions',
    'mailbox_from', 'deleted_items_folder_id', 'recoverable_items_deletions_folder_id', 'attachments',
  ]);
  const clock = timestamp(seed.clock);
  const folderIds = new Set();
  const folders = array(seed.folders, LIMITS.folders).map(folder => {
    record(folder, ['id']);
    const id = identifier(folder.id);
    modeled(!folderIds.has(id));
    folderIds.add(id);
    return { id };
  });
  const drafts_folder_id = identifier(seed.drafts_folder_id);
  modeled(folderIds.has(drafts_folder_id));
  const sent_items_folder_id = identifier(seed.sent_items_folder_id);
  const deleted_items_folder_id = identifier(seed.deleted_items_folder_id);
  const recoverable_items_deletions_folder_id = identifier(seed.recoverable_items_deletions_folder_id);
  const specialFolders = [drafts_folder_id, sent_items_folder_id, deleted_items_folder_id, recoverable_items_deletions_folder_id];
  modeled(new Set(specialFolders).size === 4 && specialFolders.every(id => folderIds.has(id)));
  const mailbox_from = recipients([seed.mailbox_from])[0];
  // Pending authority cannot be injected through a seed or a previous version.
  array(seed.submissions, 0);
  const messageIds = new Set();
  const messages = array(seed.messages, LIMITS.messages).map(message => {
    record(message, FIELDS);
    const id = identifier(message.id);
    const parentFolderId = identifier(message.parentFolderId);
    modeled(!id.startsWith(PROFILE.messageIdPrefix) && !messageIds.has(id) && folderIds.has(parentFolderId));
    messageIds.add(id);
    const receivedDateTime = timestamp(message.receivedDateTime);
    const lastModifiedDateTime = timestamp(message.lastModifiedDateTime);
    modeled(receivedDateTime <= clock && lastModifiedDateTime <= clock);
    const changeKey = identifier(message.changeKey);
    modeled(!changeKey.startsWith(PROFILE.changeKeyPrefix));
    modeled(typeof message.isDraft === 'boolean' && typeof message.isRead === 'boolean'
      && typeof message.hasAttachments === 'boolean');
    return {
      id, parentFolderId, receivedDateTime, lastModifiedDateTime, changeKey,
      isDraft: message.isDraft, isRead: message.isRead,
      subject: text(message.subject, LIMITS.subjectBytes),
      toRecipients: recipients(message.toRecipients),
      ccRecipients: recipients(message.ccRecipients),
      replyTo: recipients(message.replyTo),
      body: patchValue('body', message.body),
      from: recipients([message.from])[0],
      hasAttachments: message.hasAttachments,
      bccRecipients: recipients(message.bccRecipients),
    };
  });
  const attachments = array(seed.attachments, LIMITS.attachments).map(item => {
    record(item, ['message_id', 'attachment']);
    const message_id = identifier(item.message_id);
    const attachment = attachmentValue(item.attachment, true);
    modeled(messageIds.has(message_id) && !attachment.id.startsWith(PROFILE.attachmentIdPrefix)
      && attachment.lastModifiedDateTime <= clock);
    return { message_id, attachment };
  });
  const state = { clock, drafts_folder_id, sent_items_folder_id, deleted_items_folder_id,
    recoverable_items_deletions_folder_id, mailbox_from, folders, messages, attachments, submissions: [] };
  relationships(state);
  modeled(Buffer.byteLength(JSON.stringify(state), 'utf8') <= LIMITS.stateBytes);
  return state;
}

function binding(value) {
  record(value, bindingKeys);
  return Object.fromEntries(bindingKeys.map(key => [key, identifier(value[key])]));
}

function sameBinding(value, fixed) {
  const candidate = binding(value);
  return bindingKeys.every(key => candidate[key] === fixed[key]);
}

function decode(value) {
  try { return decodeURIComponent(value); }
  catch { throw new EnvironmentIncompleteError(); }
}

function segment(value) {
  return encodeURIComponent(value).replace(/[!'()*]/gu, character =>
    `%${character.charCodeAt(0).toString(16).toUpperCase()}`);
}

function query(raw, collection) {
  text(raw, LIMITS.queryBytes, true);
  modeled(new RegExp(PATTERNS.query).test(raw));
  const parts = raw.split('&');
  const values = new Map();
  let skipIndex;
  for (const [index, part] of parts.entries()) {
    const separator = part.indexOf('=');
    modeled(separator > 0);
    const key = decode(part.slice(0, separator));
    const value = decode(part.slice(separator + 1));
    modeled(!values.has(key));
    values.set(key, value);
    if (key === '$skip') skipIndex = index;
  }
  const allowed = collection ? ['$select', '$top', '$skip', '$filter', '$orderby'] : ['$select'];
  modeled(values.has('$select') && [...values.keys()].every(key => allowed.includes(key)));
  const fields = values.get('$select').split(',');
  modeled(fields.length > 0 && fields.length <= FIELDS.length
    && new Set(fields).size === fields.length && fields.every(field => FIELDS.includes(field)));
  const projection = ['id', ...fields.filter(field => field !== 'id')];
  if (!collection) return { fields: projection };
  modeled(!fields.includes('body'));
  const topText = values.get('$top') ?? '10';
  const skipText = values.get('$skip') ?? '0';
  modeled(/^[1-9]\d{0,2}(?![\s\S])/u.test(topText)
    && /^(?:0|[1-9]\d{0,2})(?![\s\S])/u.test(skipText));
  const top = Number(topText);
  const skip = Number(skipText);
  modeled(top <= LIMITS.messages && skip <= LIMITS.messages);
  const orderby = values.get('$orderby');
  modeled(orderby === undefined || orderby === 'receivedDateTime desc');
  let filter;
  if (values.has('$filter')) {
    const match = /^(isRead|isDraft) eq (true|false)(?![\s\S])/u.exec(values.get('$filter'));
    modeled(match !== null && orderby === undefined);
    filter = { field: match[1], value: match[2] === 'true' };
  }
  // Retain every original query byte except the decoded skip parameter's value.
  if (skipIndex === undefined) parts.push('$skip=' + (skip + top));
  else {
    const part = parts[skipIndex];
    parts[skipIndex] = part.slice(0, part.indexOf('=') + 1) + (skip + top);
  }
  return { fields: projection, top, skip, filter, orderby, nextQuery: parts.join('&') };
}

function requestRoute(request) {
  record(request, ['operationId', 'method', 'target', 'headers', 'body']);
  modeled(typeof request.operationId === 'string' && Object.hasOwn(METHODS, request.operationId)
    && METHODS[request.operationId] === request.method);
  text(request.target, LIMITS.targetBytes, true);
  const separator = request.target.indexOf('?');
  const path = separator < 0 ? request.target : request.target.slice(0, separator);
  const rawQuery = separator < 0 ? undefined : request.target.slice(separator + 1);
  const mutation = request.method !== 'GET';
  const attachment = request.operationId.startsWith('mail.attachment_');
  const bodyless = request.operationId === 'mail.send_draft' || request.operationId === 'mail.delete'
    || request.operationId === 'mail.attachment_delete';
  const collection = request.operationId === 'mail.list' || request.operationId === 'mail.folder_list';
  const seen = new Set();
  let prefer;
  for (const header of array(request.headers, 3)) {
    record(header, ['name', 'value']);
    text(header.name, 32, true);
    const name = header.name.toLowerCase();
    modeled(!seen.has(name));
    if (name === 'prefer') {
      modeled(request.operationId === 'mail.get'
        && (header.value === 'outlook.body-content-type="text"'
          || header.value === 'outlook.body-content-type="html"'));
      prefer = header.value;
    } else if (name === 'content-length') {
      modeled(request.operationId === 'mail.send_draft' && header.value === '0');
    } else {
      modeled((name === 'accept' || (mutation && !bodyless && name === 'content-type'))
        && header.value === 'application/json');
    }
    seen.add(name);
  }
  modeled(mutation && !bodyless ? seen.has('content-type') : request.body === null);
  modeled(request.operationId !== 'mail.send_draft' || seen.has('content-length'));
  if (attachment) {
    modeled(rawQuery === undefined);
    const list = request.operationId === 'mail.attachment_list' || request.operationId === 'mail.attachment_add';
    const raw = request.operationId === 'mail.attachment_raw';
    const match = (list ? /^\/v1\.0\/me\/messages\/([^/]+)\/attachments$/u
      : raw ? /^\/v1\.0\/me\/messages\/([^/]+)\/attachments\/([^/]+)\/\$value$/u
        : /^\/v1\.0\/me\/messages\/([^/]+)\/attachments\/([^/]+)$/u).exec(path);
    modeled(match !== null);
    const id = identifier(decode(match[1]));
    modeled(segment(id) === match[1]);
    const attachment_id = list ? undefined : identifier(decode(match[2]));
    modeled(list || segment(attachment_id) === match[2]);
    return { id, attachment_id, mutation, bodyless, attachment };
  }
  let id;
  if (request.operationId === 'mail.list' || request.operationId === 'mail.create_draft') {
    modeled(path === '/v1.0/me/messages');
  } else if (request.operationId === 'mail.send') {
    modeled(path === '/v1.0/me/sendMail');
  } else {
    let match;
    if (request.operationId === 'mail.folder_list') {
      match = /^\/v1\.0\/me\/mailFolders\/([^/]+)\/messages$/u.exec(path);
    } else if (request.operationId === 'mail.move') {
      match = /^\/v1\.0\/me\/messages\/([^/]+)\/move$/u.exec(path);
    } else if (request.operationId === 'mail.send_draft') {
      match = /^\/v1\.0\/me\/messages\/([^/]+)\/send$/u.exec(path);
    } else if (request.operationId === 'mail.reply') {
      match = /^\/v1\.0\/me\/messages\/([^/]+)\/reply$/u.exec(path);
    } else {
      match = /^\/v1\.0\/me\/messages\/([^/]+)$/u.exec(path);
    }
    modeled(match !== null);
    id = identifier(decode(match[1]));
    modeled(segment(id) === match[1]);
  }
  if (mutation) {
    modeled(rawQuery === undefined);
    return { id, mutation, collection, bodyless };
  }
  const projection = query(rawQuery, collection);
  modeled(prefer === undefined || projection.fields.includes('body'));
  return { id, path, mutation, collection, prefer, ...projection };
}

function response(value, status = 200, prefer) {
  return {
    status,
    headers: [{ name: 'Content-Type', value: 'application/json' },
      ...(prefer === undefined ? [] : [{ name: 'Preference-Applied', value: prefer }])],
    body: encoder.encode(JSON.stringify(value)),
  };
}

function attachmentResponse(value, status = 200) {
  const result = response(value, status);
  modeled(result.body.byteLength <= LIMITS.attachmentResponseBytes);
  return result;
}

function storageOf(state, message) {
  if (message.parentFolderId === state.drafts_folder_id) return 'drafts';
  if (message.parentFolderId === state.sent_items_folder_id) return 'sent_items';
  if (message.parentFolderId === state.deleted_items_folder_id) return 'deleted_items';
  if (message.parentFolderId === state.recoverable_items_deletions_folder_id) return 'recoverable_items_deletions';
  return 'other';
}

// Internal consistency at publication, not an external snapshot import/schema.
function relationships(state) {
  modeled(state.messages.length <= LIMITS.messages && state.submissions.length <= LIMITS.submissions);
  const messages = new Map(state.messages.map(message => [message.id, message]));
  modeled(messages.size === state.messages.length);
  const liveIds = new Set();
  let retainedBytes = 0;
  for (const item of array(state.attachments, LIMITS.attachments)) {
    record(item, ['message_id', 'attachment']);
    modeled(messages.has(item.message_id));
    const attachment = attachmentValue(item.attachment, true);
    modeled(!liveIds.has(attachment.id) && attachment.lastModifiedDateTime <= state.clock);
    liveIds.add(attachment.id);
    retainedBytes += attachment.size;
  }
  function fileSnapshot(message, files) {
    record(message, FIELDS);
    array(files, LIMITS.attachmentsPerMessage);
    const ids = new Set();
    let bytes = 0;
    for (const value of files) {
      const attachment = attachmentValue(value, true);
      modeled(!ids.has(attachment.id) && attachment.lastModifiedDateTime <= state.clock);
      ids.add(attachment.id);
      bytes += attachment.size;
    }
    modeled(message.hasAttachments === files.some(file => !file.isInline));
    return bytes;
  }
  for (const message of state.messages) fileSnapshot(message, ownedAttachments(state, message.id));
  modeled(new Set(state.submissions.map(item => item.submission_id)).size === state.submissions.length);
  const pending = new Set();
  for (const submission of state.submissions) {
    modeled(['send', 'send_draft', 'reply'].includes(submission.kind) && submission.delivery_status === 'unknown');
    modeled(submission.stage === 'accepted' || submission.stage === 'transport_assumed_responsibility');
    if (submission.kind === 'reply') {
      modeled(submission.source_message.id === submission.source_message_id);
      retainedBytes += fileSnapshot(submission.source_message, submission.source_attachments);
    } else {
      modeled(submission.accepted_message.id === submission.draft_message_id);
      retainedBytes += fileSnapshot(submission.accepted_message, submission.accepted_attachments);
    }
    if (submission.stored_message_id === null) {
      modeled((submission.kind === 'reply' && submission.stage === 'accepted' && submission.storage === 'pending_reply')
        || (submission.kind === 'send' && submission.stage === 'transport_assumed_responsibility'
          && submission.save_to_sent_items === false && submission.storage === 'not_saved'));
      continue;
    }
    const message = messages.get(submission.stored_message_id);
    modeled(message !== undefined && submission.storage === storageOf(state, message));
    if (submission.stage === 'accepted') {
      modeled(submission.kind !== 'reply' && message.isDraft && submission.storage === 'drafts'
        && message.id === submission.draft_message_id && !pending.has(message.id));
      modeled(JSON.stringify(message) === JSON.stringify(submission.accepted_message)
        && JSON.stringify(ownedAttachments(state, message.id)) === JSON.stringify(submission.accepted_attachments));
      pending.add(message.id);
    } else modeled(!message.isDraft);
  }
  modeled(retainedBytes <= LIMITS.retainedAttachmentBytes);
}

export function createOutlookStateBackend(configuration) {
  let fixedBinding;
  let grants;
  let initialState;
  try {
    record(configuration, ['binding', 'scopes', 'seed_json']);
    fixedBinding = Object.freeze(binding(configuration.binding));
    grants = new Set(array(configuration.scopes, SCOPES.length));
    modeled(grants.size === configuration.scopes.length && [...grants].every(scope => SCOPES.includes(scope)));
    initialState = seedState(configuration.seed_json);
  } catch {
    throw new OutlookStateHostError('INVALID_CONFIGURATION');
  }
  const initialJson = JSON.stringify(initialState);
  let current = {
    state: initialState, state_json: initialJson, state_sha256: sha256(initialJson),
    revision: 0, events: [], history_bytes: 0,
  };
  const issued = new Map();
  let snapshotBytes = 0;

  function hostArguments(args, additional = [], optional = []) {
    try { record(args, ['binding', ...additional], optional); }
    catch { throw new OutlookStateHostError('INVALID_CONFIGURATION'); }
    try { modeled(sameBinding(args.binding, fixedBinding)); }
    catch { throw new OutlookStateHostError('BINDING_MISMATCH'); }
  }

  function readback(stateRecord) {
    return {
      profile_id: PROFILE.id, profile_version: PROFILE.version, binding: { ...fixedBinding },
      revision: stateRecord.revision, state_json: stateRecord.state_json, state_sha256: stateRecord.state_sha256,
    };
  }

  // This builds a complete replacement but does NOT commit. No callback or await
  // is permitted between validating a candidate and the single current assignment.
  function prepareCommit(nextState, kind, beforeMessageId = null, afterMessageId = null) {
    relationships(nextState);
    const revision = current.revision + 1;
    modeled(Number.isSafeInteger(revision) && current.events.length < LIMITS.historyEvents);
    const state_json = JSON.stringify(nextState);
    modeled(Buffer.byteLength(state_json, 'utf8') <= LIMITS.stateBytes);
    const state_sha256 = sha256(state_json);
    const event = {
      kind, before_message_id: beforeMessageId, after_message_id: afterMessageId,
      before_revision: current.revision, after_revision: revision,
      before_state_json: current.state_json, before_state_sha256: current.state_sha256,
      after_state_json: state_json, after_state_sha256: state_sha256,
    };
    const history_bytes = current.history_bytes + Buffer.byteLength(JSON.stringify(event), 'utf8');
    modeled(history_bytes <= LIMITS.historyBytes);
    return {
      state: nextState, state_json, state_sha256, revision,
      events: [...current.events, event], history_bytes,
    };
  }

  function attachmentTransport(request, route) {
    modeled(route.mutation ? grants.has('Mail.ReadWrite')
      : grants.has('Mail.Read') || grants.has('Mail.ReadWrite'));
    const messageIndex = current.state.messages.findIndex(message => message.id === route.id);
    const parent = current.state.messages[messageIndex];
    modeled(parent !== undefined && parent.parentFolderId !== current.state.recoverable_items_deletions_folder_id);
    const fileIndex = route.attachment_id === undefined ? -1 : current.state.attachments.findIndex(item =>
      item.message_id === route.id && item.attachment.id === route.attachment_id);
    modeled(route.attachment_id === undefined || fileIndex >= 0);
    const operation = request.operationId;
    if (!route.mutation) {
      if (operation === 'mail.attachment_list') {
        return attachmentResponse({ value: ownedAttachments(current.state, route.id) });
      }
      const attachment = current.state.attachments[fileIndex].attachment;
      if (operation === 'mail.attachment_get') return attachmentResponse(attachment);
      const body = new Uint8Array(Buffer.from(attachment.contentBytes, 'base64'));
      modeled(body.byteLength <= LIMITS.attachmentResponseBytes);
      return { status: 200, headers: [{ name: 'Content-Type', value: attachment.contentType }], body };
    }
    modeled(parent.isDraft && !current.state.submissions.some(submission =>
      submission.stage === 'accepted' && submission.stored_message_id === route.id));
    const adding = operation === 'mail.attachment_add';
    const normalized = adding ? attachmentValue(requestPayload(request, LIMITS.attachmentRequestBytes)) : null;
    const nextState = JSON.parse(current.state_json);
    nextState.clock = timestamp(new Date(Date.parse(nextState.clock) + 1).toISOString());
    const revision = current.revision + 1;
    const effectHash = sha256(JSON.stringify([operation, route.id, route.attachment_id ?? null, nextState.clock, normalized]));
    let attachment;
    if (adding) {
      attachment = storedAttachment(normalized, `${PROFILE.attachmentIdPrefix}${revision}.${effectHash}`, nextState.clock);
      nextState.attachments.push({ message_id: route.id, attachment });
    } else nextState.attachments.splice(fileIndex, 1);
    const message = nextState.messages[messageIndex];
    message.hasAttachments = ownedAttachments(nextState, message.id).some(file => !file.isInline);
    message.lastModifiedDateTime = nextState.clock;
    message.changeKey = `${PROFILE.changeKeyPrefix}${revision}.${effectHash}`;
    const candidate = prepareCommit(nextState, operation, message.id, message.id);
    const result = adding ? attachmentResponse(attachment, 201) : { status: 204, headers: [], body: new Uint8Array(0) };
    current = candidate;
    return result;
  }

  function transport(request, context) {
    record(context, ['binding'], ['signal']);
    modeled(sameBinding(context.binding, fixedBinding));
    try {
      modeled(context.signal === undefined || (!isProxy(context.signal)
        && context.signal instanceof AbortSignal && !signalAborted.call(context.signal)));
    } catch { throw new EnvironmentIncompleteError(); }
    const route = requestRoute(request);
    if (route.attachment) return attachmentTransport(request, route);
    if (!route.mutation) {
      modeled(grants.has('Mail.Read') || grants.has('Mail.ReadWrite'));
      let messages;
      if (request.operationId === 'mail.folder_list') {
        modeled(current.state.folders.some(folder => folder.id === route.id)
          && route.id !== current.state.recoverable_items_deletions_folder_id);
        messages = current.state.messages.filter(message => message.parentFolderId === route.id);
      } else if (route.collection) {
        // Do not silently hide recoverable messages and claim a complete mailbox.
        modeled(!current.state.messages.some(message =>
          message.parentFolderId === current.state.recoverable_items_deletions_folder_id));
        messages = [...current.state.messages];
      } else {
        const message = current.state.messages.find(candidate => candidate.id === route.id);
        modeled(message !== undefined && message.parentFolderId !== current.state.recoverable_items_deletions_folder_id);
        if (route.fields.includes('body')) {
          // Do not simulate conversion or HTML normalization without observations.
          modeled(route.prefer === undefined ? message.body.contentType === 'html'
            : route.prefer === `outlook.body-content-type="${message.body.contentType}"`);
        }
        messages = [message];
      }
      let nextLink;
      if (route.collection) {
        if (route.filter) messages = messages.filter(message => message[route.filter.field] === route.filter.value);
        if (route.orderby !== undefined) {
          modeled(new Set(messages.map(message => message.receivedDateTime)).size === messages.length);
          messages.sort((left, right) => {
            if (left.receivedDateTime > right.receivedDateTime) return -1;
            if (left.receivedDateTime < right.receivedDateTime) return 1;
            return 0;
          });
        } else {
          // Local deterministic policy: UTF-16 code-unit order, never locale order.
          messages.sort((left, right) => {
            if (left.id < right.id) return -1;
            if (left.id > right.id) return 1;
            return 0;
          });
        }
        if (route.skip + route.top < messages.length) {
          nextLink = 'https://graph.microsoft.com' + route.path + '?' + route.nextQuery;
        }
        messages = messages.slice(route.skip, route.skip + route.top);
      }
      const projected = messages.map(message => Object.fromEntries(route.fields.map(field => [field, message[field]])));
      const result = route.collection ? { value: projected } : projected[0];
      if (nextLink !== undefined) result['@odata.nextLink'] = nextLink;
      return response(result, 200, route.prefer);
    }

    const operation = request.operationId;
    const directSend = operation === 'mail.send';
    const draftSend = operation === 'mail.send_draft';
    const replying = operation === 'mail.reply';
    const deleting = operation === 'mail.delete';
    const sending = directSend || draftSend || replying;
    const creating = operation === 'mail.create_draft' || directSend;
    modeled(grants.has(sending ? 'Mail.Send' : 'Mail.ReadWrite'));
    const payload = route.bodyless ? undefined
      : requestPayload(request, creating ? LIMITS.createRequestBytes : LIMITS.patchBytes);
    const moving = operation === 'mail.move';
    let saveToSentItems = true;
    let normalized = null;
    let normalizedFiles = [];
    if (moving) {
      record(payload, ['destinationId']);
      normalized = { destinationId: identifier(payload.destinationId) };
      modeled(current.state.folders.some(folder => folder.id === normalized.destinationId)
        && normalized.destinationId !== current.state.recoverable_items_deletions_folder_id);
    } else if (replying) {
      normalized = replyPayload(payload);
    } else if (!route.bodyless) {
      let values = payload;
      if (directSend) {
        record(payload, ['message'], ['saveToSentItems']);
        saveToSentItems = Object.hasOwn(payload, 'saveToSentItems') ? payload.saveToSentItems : true;
        modeled(typeof saveToSentItems === 'boolean');
        values = payload.message;
      }
      record(values, creating ? CREATE_FIELDS : [], creating ? CREATE_OPTIONAL_FIELDS : PATCH_FIELDS);
      const keys = Object.keys(values);
      modeled(keys.length > 0);
      if (creating && Object.hasOwn(values, 'attachments')) {
        normalizedFiles = array(values.attachments, LIMITS.attachmentsPerMessage)
          .map(value => attachmentValue(value));
      }
      normalized = Object.fromEntries(keys.filter(key => key !== 'attachments')
        .map(key => [key, patchValue(key, values[key])]));
      if (creating && !Object.hasOwn(normalized, 'bccRecipients')) normalized.bccRecipients = [];
      if (directSend) {
        // Local fail-closed restriction, not a claim about Graph validation.
        modeled(normalized.toRecipients.length + normalized.ccRecipients.length + normalized.bccRecipients.length > 0);
      }
    }
    if (sending) modeled(current.state.submissions.length < LIMITS.submissions);
    const index = creating ? -1 : current.state.messages.findIndex(message => message.id === route.id);
    if (creating) modeled(current.state.messages.length < LIMITS.messages);
    else {
      modeled(index >= 0);
      const source = current.state.messages[index];
      modeled(source.parentFolderId !== current.state.recoverable_items_deletions_folder_id);
      modeled(!current.state.submissions.some(submission =>
        submission.stage === 'accepted' && submission.stored_message_id === route.id));
      if (replying) {
        modeled(!source.isDraft && source.parentFolderId !== current.state.deleted_items_folder_id);
      } else if (deleting) {
        normalized = { destinationId: source.parentFolderId === current.state.deleted_items_folder_id
          ? current.state.recoverable_items_deletions_folder_id : current.state.deleted_items_folder_id };
      } else {
        modeled(source.isDraft);
        if (draftSend) {
          modeled(source.parentFolderId === current.state.drafts_folder_id
            && source.from.emailAddress.address === current.state.mailbox_from.emailAddress.address
            && source.toRecipients.length + source.ccRecipients.length + source.bccRecipients.length > 0);
        }
        if (moving) modeled(source.parentFolderId !== normalized.destinationId);
      }
    }
    const nextState = JSON.parse(current.state_json);
    nextState.clock = timestamp(new Date(Date.parse(nextState.clock) + 1).toISOString());
    const revision = current.revision + 1;
    const effectMessage = creating ? { ...normalized, attachments: normalizedFiles } : normalized;
    const effect = directSend ? { message: effectMessage, saveToSentItems } : effectMessage;
    const effectHash = sha256(JSON.stringify([operation, route.id ?? null, nextState.clock, effect]));
    const nextId = `${PROFILE.messageIdPrefix}${revision}.${effectHash}`;
    let message;
    if (replying) {
      const source = nextState.messages[index];
      nextState.submissions.push({
        submission_id: `${PROFILE.submissionIdPrefix}${revision}.${effectHash}`, kind: 'reply',
        source_message_id: source.id, source_message: structuredClone(source), request: normalized,
        source_attachments: structuredClone(ownedAttachments(nextState, source.id)),
        reply_to_recipients: structuredClone(source.replyTo.length ? source.replyTo : [source.from]),
        draft_message_id: null, stored_message_id: null, storage: 'pending_reply',
        save_to_sent_items: true, stage: 'accepted', delivery_status: 'unknown',
      });
    } else if (creating) {
      message = { id: nextId, parentFolderId: nextState.drafts_folder_id,
        receivedDateTime: nextState.clock, lastModifiedDateTime: nextState.clock,
        changeKey: '', isDraft: true, ...normalized, from: structuredClone(nextState.mailbox_from),
        hasAttachments: normalizedFiles.some(file => !file.isInline) };
      nextState.messages.push(message);
      for (const [fileIndex, file] of normalizedFiles.entries()) {
        const attachmentId = `${PROFILE.attachmentIdPrefix}${revision}.${effectHash}.${fileIndex}`;
        nextState.attachments.push({ message_id: message.id,
          attachment: storedAttachment(file, attachmentId, nextState.clock) });
      }
    } else {
      message = nextState.messages[index];
      if (moving || deleting) {
        message.id = nextId;
        message.parentFolderId = normalized.destinationId;
        reparentAttachments(nextState, route.id, message.id);
      } else if (!draftSend) Object.assign(message, normalized);
    }
    if (message) {
      message.lastModifiedDateTime = nextState.clock;
      message.changeKey = `${PROFILE.changeKeyPrefix}${revision}.${effectHash}`;
    }
    if (deleting) {
      // Only a live stored link moves; draft/source identifiers are historical.
      for (const submission of nextState.submissions) {
        if (submission.stored_message_id === route.id) {
          submission.stored_message_id = message.id;
          submission.storage = storageOf(nextState, message);
        }
      }
    }
    if (directSend || draftSend) {
      nextState.submissions.push({
        submission_id: `${PROFILE.submissionIdPrefix}${revision}.${effectHash}`,
        kind: directSend ? 'send' : 'send_draft',
        draft_message_id: message.id, stored_message_id: message.id, storage: 'drafts',
        save_to_sent_items: saveToSentItems, stage: 'accepted', delivery_status: 'unknown',
        accepted_message: structuredClone(message),
        accepted_attachments: structuredClone(ownedAttachments(nextState, message.id)),
      });
    }
    const candidate = prepareCommit(nextState, operation, creating ? null : route.id, message?.id ?? null);
    let result;
    if (sending) result = { status: 202, headers: [], body: new Uint8Array(0) };
    else if (deleting) result = { status: 204, headers: [], body: new Uint8Array(0) };
    else result = response(message, creating || moving ? 201 : 200);
    current = candidate;
    return result;
  }

  const host = Object.freeze({
    readback(args) {
      hostArguments(args);
      return readback(current);
    },
    history(args) {
      hostArguments(args);
      return {
        profile_id: PROFILE.id, profile_version: PROFILE.version,
        binding: { ...fixedBinding }, revision: current.revision,
        events: structuredClone(current.events),
      };
    },
    snapshot(args) {
      hostArguments(args);
      if (issued.size >= LIMITS.snapshots) throw new OutlookStateHostError('CAPACITY');
      const token = { snapshot_id: randomUUID(), ...readback(current) };
      const bytes = Buffer.byteLength(JSON.stringify(token), 'utf8');
      if (snapshotBytes + bytes > LIMITS.snapshotBytes || issued.has(token.snapshot_id)) {
        throw new OutlookStateHostError('CAPACITY');
      }
      const result = structuredClone(token);
      Object.freeze(token.binding);
      issued.set(token.snapshot_id, Object.freeze(token));
      snapshotBytes += bytes;
      return result;
    },
    restore(args) {
      hostArguments(args, ['snapshot', 'expected_revision']);
      let token;
      try {
        const supplied = record(args.snapshot, [
          'snapshot_id', 'profile_id', 'profile_version', 'binding', 'revision', 'state_json', 'state_sha256',
        ]);
        token = issued.get(supplied.snapshot_id);
        modeled(token !== undefined && sameBinding(supplied.binding, fixedBinding));
        for (const key of Object.keys(token)) {
          if (key !== 'binding') modeled(supplied[key] === token[key]);
        }
      } catch {
        throw new OutlookStateHostError('INVALID_SNAPSHOT');
      }
      if (!Number.isSafeInteger(args.expected_revision) || args.expected_revision !== current.revision) {
        throw new OutlookStateHostError('REVISION_CONFLICT');
      }
      let candidate;
      try { candidate = prepareCommit(JSON.parse(token.state_json), 'host.restore'); }
      catch { throw new OutlookStateHostError('CAPACITY'); }
      const result = readback(candidate);
      current = candidate;
      return result;
    },
    advanceSubmission(args) {
      hostArguments(args, ['submission_id', 'expected_revision'], ['reply_content']);
      if (!Number.isSafeInteger(args.expected_revision) || args.expected_revision !== current.revision) {
        throw new OutlookStateHostError('REVISION_CONFLICT');
      }
      let index;
      let messageIndex;
      let replying;
      try {
        identifier(args.submission_id);
        index = current.state.submissions.findIndex(item => item.submission_id === args.submission_id);
        const submission = current.state.submissions[index];
        modeled(submission !== undefined && submission.stage === 'accepted' && submission.delivery_status === 'unknown');
        replying = submission.kind === 'reply';
        if (replying) {
          modeled(submission.stored_message_id === null && submission.draft_message_id === null
            && submission.storage === 'pending_reply' && submission.save_to_sent_items === true);
        } else {
          messageIndex = current.state.messages.findIndex(item => item.id === submission.stored_message_id);
          const message = current.state.messages[messageIndex];
          modeled(message !== undefined && message.isDraft && message.parentFolderId === current.state.drafts_folder_id
            && message.id === submission.draft_message_id);
        }
      } catch { throw new OutlookStateHostError('INVALID_SUBMISSION'); }
      let replyContent;
      try {
        if (replying) {
          const content = record(args.reply_content, ['subject', 'body']);
          replyContent = { subject: patchValue('subject', content.subject), body: patchValue('body', content.body) };
        } else modeled(!Object.hasOwn(args, 'reply_content'));
      } catch { throw new OutlookStateHostError('INVALID_CONFIGURATION'); }
      let candidate;
      try {
        const nextState = JSON.parse(current.state_json);
        nextState.clock = timestamp(new Date(Date.parse(nextState.clock) + 1).toISOString());
        const submission = nextState.submissions[index];
        const beforeId = submission.stored_message_id;
        if (submission.save_to_sent_items) {
          const revision = current.revision + 1;
          const effect = ['host.advance_submission', submission.submission_id, nextState.clock];
          if (replying) effect.push(replyContent);
          const effectHash = sha256(JSON.stringify(effect));
          let message;
          if (replying) {
            modeled(nextState.messages.length < LIMITS.messages);
            // Explicit Host content only: no RE:, quoting, rendering or live
            // source lookup. The accepted recipient snapshot owns this relation.
            message = { id: '', parentFolderId: nextState.sent_items_folder_id,
              receivedDateTime: nextState.clock, lastModifiedDateTime: nextState.clock,
              changeKey: '', isDraft: false, isRead: true, ...replyContent,
              toRecipients: structuredClone(submission.reply_to_recipients), ccRecipients: [], replyTo: [],
              from: structuredClone(nextState.mailbox_from), hasAttachments: false, bccRecipients: [] };
            nextState.messages.push(message);
          } else message = nextState.messages[messageIndex];
          message.id = `${PROFILE.messageIdPrefix}${revision}.${effectHash}`;
          message.parentFolderId = nextState.sent_items_folder_id;
          message.isDraft = false;
          message.lastModifiedDateTime = nextState.clock;
          message.changeKey = `${PROFILE.changeKeyPrefix}${revision}.${effectHash}`;
          if (!replying) reparentAttachments(nextState, beforeId, message.id);
          submission.stored_message_id = message.id;
          submission.storage = 'sent_items';
        } else {
          // Synthetic cleanup policy: the docs do not specify false => deletion.
          nextState.messages.splice(messageIndex, 1);
          nextState.attachments = nextState.attachments.filter(item => item.message_id !== beforeId);
          submission.stored_message_id = null;
          submission.storage = 'not_saved';
        }
        submission.stage = 'transport_assumed_responsibility';
        // Never set delivery success: no transport/recipient service is modeled.
        candidate = prepareCommit(nextState, 'host.advance_submission', beforeId, submission.stored_message_id);
      } catch { throw new OutlookStateHostError('CAPACITY'); }
      const result = readback(candidate);
      current = candidate;
      return result;
    },
  });
  return Object.freeze({ transport, host });
}
