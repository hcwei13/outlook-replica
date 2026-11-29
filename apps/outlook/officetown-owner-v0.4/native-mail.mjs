import { Buffer } from 'node:buffer';
import { createHash } from 'node:crypto';
import { isProxy, isSharedArrayBuffer, isUint8Array } from 'node:util/types';
import { EnvironmentIncompleteError } from '../adapter/core.mjs';
import { PATTERNS } from '../adapter/contract.mjs';
import { OutlookStateHostError } from '../backend-query-v0.1/core.mjs';
import { copyNativeBytes } from '../cc-common-v0.1/data.mjs';
import { ATTACHMENT_FIELDS, CREATE_FIELDS, CREATE_OPTIONAL_FIELDS, FIELDS, LIMITS, METHODS, MIME_LIMITS, PATCH_FIELDS, PROFILE, SCOPES, SEED_SCHEMA } from './profile.mjs';

import { generatedMessageId, jsonBytes, parseMime, serializeMime, validateAddress } from '../backend-v0.8/mime.mjs';
import { birthDescriptor, validateStoredDescriptor } from '../backend-unified-mail-v0.1/metadata.mjs';
import { UP, TUPLE_FIELDS } from './profile.mjs';
import { encodeUploadRequest, decodeUploadResponse } from '../adapter-upload-v0.1/core.mjs';

export { OutlookStateHostError } from '../backend-query-v0.1/core.mjs';

const bindingKeys = ['principal_id', 'task_id', 'attempt_id'];
const mailboxBindingKeys = ['principal_id', 'tenant_id', 'mailbox_id'];
const specialFolderKeys = ['mail_root_folder_id', 'inbox_folder_id', 'drafts_folder_id',
  'sent_items_folder_id', 'deleted_items_folder_id', 'recoverable_items_deletions_folder_id'];
const aliases = Object.freeze({ msgfolderroot: 'mail_root_folder_id', inbox: 'inbox_folder_id',
  drafts: 'drafts_folder_id', sentitems: 'sent_items_folder_id', deleteditems: 'deleted_items_folder_id',
  recoverableitemsdeletions: 'recoverable_items_deletions_folder_id' });
const reservedFolderIds = new Set(['archive', 'clutter', 'conflicts', 'conversationhistory',
  'deleteditems', 'drafts', 'inbox', 'junkemail', 'localfailures', 'msgfolderroot', 'outbox',
  'recoverableitemsdeletions', 'scheduled', 'searchfolders', 'sentitems', 'serverfailures', 'syncissues']);
const folderOperations = new Set(['folders.list_root', 'folders.get', 'folders.create_root',
  'folders.list_children', 'folders.create_child', 'folders.rename', 'folders.move', 'folders.delete']);
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const encoder = new TextEncoder();
const worstCaseRequestId = '\u0000'.repeat(256);
const signalAborted = Object.getOwnPropertyDescriptor(AbortSignal.prototype, 'aborted').get;
const typedArrayPrototype = Object.getPrototypeOf(Uint8Array.prototype);
const byteLengthOf = Object.getOwnPropertyDescriptor(typedArrayPrototype, 'byteLength').get;
const bufferOf = Object.getOwnPropertyDescriptor(typedArrayPrototype, 'buffer').get;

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

function sentTimestamp(message, clock) {
  modeled(typeof message.isDraft === 'boolean');
  if (message.isDraft) modeled(message.sentDateTime === null);
  else modeled(timestamp(message.sentDateTime) <= clock);
  return message.sentDateTime;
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
      if (character === '"') {
        const result = JSON.parse(source.slice(start, cursor));
        modeled(result.isWellFormed());
        return result;
      }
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

function mimeReplyRecipients(source) {
  const values = array(source.replyTo.length ? source.replyTo : [source.from], LIMITS.recipients);
  for (const { emailAddress } of values) {
    validateAddress(emailAddress.address);
    if (Object.hasOwn(emailAddress, 'name')) {
      text(emailAddress.name, MIME_LIMITS.name, true);
      modeled(!/[\u0000-\u001f\u007f]/u.test(emailAddress.name));
    }
  }
  return values;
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

// MA-C1.2 keeps content and recipient positions independent. Property presence,
// not truthiness, selects each location; empty comments remain legal.
function forwardPayload(value) {
  record(value, [], ['comment', 'message', 'toRecipients']);
  const hasComment = Object.hasOwn(value, 'comment');
  const hasMessage = Object.hasOwn(value, 'message');
  const message = hasMessage ? record(value.message, [], ['body', 'toRecipients']) : {};
  modeled(!hasMessage || Object.keys(message).length > 0);
  const hasBody = Object.hasOwn(message, 'body');
  const hasTo = Object.hasOwn(value, 'toRecipients');
  const hasMessageTo = Object.hasOwn(message, 'toRecipients');
  modeled(hasComment !== hasBody && hasTo !== hasMessageTo);
  const result = {};
  if (hasComment) result.comment = text(value.comment, LIMITS.bodyBytes);
  if (hasMessage) {
    result.message = {};
    if (hasBody) result.message.body = patchValue('body', message.body);
    if (hasMessageTo) result.message.toRecipients = recipients(message.toRecipients);
  }
  if (hasTo) result.toRecipients = recipients(value.toRecipients);
  modeled((hasTo ? result.toRecipients : result.message.toRecipients).length > 0);
  return result;
}

function actionBody(request) {
  return Object.hasOwn(request, 'comment')
    ? { contentType: 'text', content: request.comment } : structuredClone(request.message.body);
}

function replyAllRecipients(source, mailboxFrom) {
  const seen = new Set([mailboxFrom.emailAddress.address]);
  function unique(values) {
    const result = [];
    for (const recipient of values) {
      const address = recipient.emailAddress.address;
      if (seen.has(address)) continue;
      seen.add(address);
      result.push(structuredClone(recipient));
    }
    modeled(result.length <= LIMITS.recipients);
    return result;
  }
  const to = unique([...(source.replyTo.length ? source.replyTo : [source.from]), ...source.toRecipients]);
  const cc = unique(source.ccRecipients);
  modeled(to.length + cc.length > 0);
  return { to, cc };
}

function conversationValue(value) {
  text(value, LIMITS.idBytes, true);
  modeled(!/[\u0000-\u001f\u007f]/u.test(value));
  return value;
}

function sourceSubmission(submission) {
  return submission.kind === 'reply' || submission.kind === 'reply_all' || submission.kind === 'forward';
}

function label(value) {
  text(value, LIMITS.nameBytes, true);
  modeled(!/[\u0000-\u001f\u007f]/u.test(value));
  return value;
}

function attachmentValue(value, stored = false) {
  if (stored && value !== null && typeof value === 'object' && !isProxy(value)
      && Object.hasOwn(value, 'blob_ref')) {
    record(value, ATTACHMENT_FIELDS.filter(key => key !== 'contentBytes').concat('blob_ref'));
    const ref = record(value.blob_ref, ['blob_id', 'length', 'sha256']);
    modeled(/^blob_[0-9a-f]{64}$/u.test(ref.blob_id) && /^[0-9a-f]{64}$/u.test(ref.sha256));
    modeled(Number.isSafeInteger(ref.length) && ref.length >= UP.minimum && ref.length <= UP.maximum
      && value.size === ref.length && value['@odata.type'] === '#microsoft.graph.fileAttachment');
    identifier(value.id); label(value.name); timestamp(value.lastModifiedDateTime);
    text(value.contentType, LIMITS.contentTypeBytes, true);
    modeled(/^[!#$%&'*+.^_`|~0-9A-Za-z-]+\/[!#$%&'*+.^_`|~0-9A-Za-z-]+(?![\s\S])/u.test(value.contentType));
    modeled(typeof value.isInline === 'boolean');
    if (value.contentId !== null) label(value.contentId);
    return structuredClone(value);
  }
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
  if (contentId !== null && !(stored && contentId === '')) label(contentId);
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
  const metadata = state.mime_metadata.find(item => item.message_id === beforeId);
  modeled(metadata !== undefined);
  metadata.message_id = afterId;
}

function detachedMime(state, messageId) {
  const entry = state.mime_metadata.find(item => item.message_id === messageId);
  modeled(entry !== undefined);
  return { date_header: entry.date_header, internet_message_id: entry.internet_message_id,
    extension_headers: structuredClone(entry.extension_headers) };
}

function mimeEntry(value, live = false) {
  record(value, live ? ['message_id', 'date_header', 'internet_message_id', 'extension_headers']
    : ['date_header', 'internet_message_id', 'extension_headers']);
  const descriptor = { date_header: text(value.date_header, 64, true),
    internet_message_id: text(value.internet_message_id, MIME_LIMITS.messageId, true),
    extension_headers: array(value.extension_headers, MIME_LIMITS.extensionHeaders).map(item => {
      record(item, ['name', 'value']);
      return { name: text(item.name, 64, true), value: text(item.value, MIME_LIMITS.extensionValue) };
    }) };
  return validateStoredDescriptor(live ? { message_id: identifier(value.message_id), ...descriptor } : descriptor);
}

function mimePayload(request, mailboxFrom) {
  modeled(!isProxy(request.body) && isUint8Array(request.body));
  try {
    modeled(byteLengthOf.call(request.body) <= MIME_LIMITS.outer
      && !isSharedArrayBuffer(bufferOf.call(request.body)));
    // Copy native storage without a caller-controlled iterator or species.
    const bytes = new Uint8Array(byteLengthOf.call(request.body));
    Uint8Array.prototype.set.call(bytes, request.body);
    return parseMime(bytes, mailboxFrom);
  } catch { throw new EnvironmentIncompleteError(); }
}

function requestPayload(request, maximum) {
  modeled(isUint8Array(request.body));
  let bodyText;
  try {
    modeled(byteLengthOf.call(request.body) <= maximum
      && !isSharedArrayBuffer(bufferOf.call(request.body)));
    // Native typed storage is copied once, without invoking a caller iterator.
    const bytes = new Uint8Array(byteLengthOf.call(request.body));
    Uint8Array.prototype.set.call(bytes, request.body);
    bodyText = utf8.decode(bytes);
  } catch { throw new EnvironmentIncompleteError(); }
  return parseJson(bodyText, maximum);
}

function seedState(source) {
  const seed = record(parseJson(source, LIMITS.stateBytes), [
    'schema_version', 'clock', 'mail_root_folder_id', 'inbox_folder_id',
    'drafts_folder_id', 'sent_items_folder_id', 'deleted_items_folder_id',
    'recoverable_items_deletions_folder_id', 'mailbox_from',
    'folders', 'messages', 'attachments', 'submissions',
    'mime_identity_namespace', 'mime_metadata',
  ]);
  modeled(seed.schema_version === SEED_SCHEMA);
  const clock = timestamp(seed.clock);
  const folderIds = new Set();
  const folders = array(seed.folders, LIMITS.folders).map(folder => {
    record(folder, ['id', 'displayName', 'parentFolderId', 'isHidden']);
    const id = identifier(folder.id);
    modeled(!folderIds.has(id) && !reservedFolderIds.has(asciiLower(id))
      && !id.startsWith(PROFILE.folderIdPrefix));
    folderIds.add(id);
    const displayName = folderName(folder.displayName);
    const parentFolderId = folder.parentFolderId === null ? null : identifier(folder.parentFolderId);
    modeled(typeof folder.isHidden === 'boolean');
    return { id, displayName, parentFolderId, isHidden: folder.isHidden };
  }).sort(compareIds);
  const mail_root_folder_id = identifier(seed.mail_root_folder_id);
  const inbox_folder_id = identifier(seed.inbox_folder_id);
  const drafts_folder_id = identifier(seed.drafts_folder_id);
  modeled(folderIds.has(drafts_folder_id));
  const sent_items_folder_id = identifier(seed.sent_items_folder_id);
  const deleted_items_folder_id = identifier(seed.deleted_items_folder_id);
  const recoverable_items_deletions_folder_id = identifier(seed.recoverable_items_deletions_folder_id);
  const specialFolders = [mail_root_folder_id, inbox_folder_id, drafts_folder_id,
    sent_items_folder_id, deleted_items_folder_id, recoverable_items_deletions_folder_id];
  const generatedPrefixes = [PROFILE.messageIdPrefix, PROFILE.changeKeyPrefix,
    PROFILE.submissionIdPrefix, PROFILE.attachmentIdPrefix, PROFILE.folderIdPrefix];
  modeled(new Set(specialFolders).size === 6 && specialFolders.every(id => folderIds.has(id)
    && !generatedPrefixes.some(prefix => id.startsWith(prefix))));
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
      sentDateTime: sentTimestamp(message, clock),
      conversationId: conversationValue(message.conversationId),
    };
  });
  const attachments = array(seed.attachments, LIMITS.attachments).map(item => {
    record(item, ['message_id', 'attachment']);
    const message_id = identifier(item.message_id);
    const attachment = attachmentValue(item.attachment, true);
    modeled(!Object.hasOwn(attachment, 'blob_ref'));
    modeled(messageIds.has(message_id) && !attachment.id.startsWith(PROFILE.attachmentIdPrefix)
      && attachment.lastModifiedDateTime <= clock);
    return { message_id, attachment };
  });
  const mime_identity_namespace = text(seed.mime_identity_namespace, 32, true);
  modeled(/^[0-9a-f]{32}$/u.test(mime_identity_namespace));
  const mime_metadata = array(seed.mime_metadata, LIMITS.messages).map(value => mimeEntry(value, true));
  const state = { schema_version: SEED_SCHEMA, clock, mail_root_folder_id, inbox_folder_id,
    drafts_folder_id, sent_items_folder_id, deleted_items_folder_id,
    recoverable_items_deletions_folder_id, mailbox_from, folders, messages, attachments, submissions: [],
    mime_identity_namespace, mime_metadata };
  relationships(state);
  modeled(Buffer.byteLength(JSON.stringify(state), 'utf8') <= LIMITS.stateBytes);
  preflightFolders(state);
  return state;
}

function binding(value, keys = bindingKeys) {
  record(value, keys);
  return Object.fromEntries(keys.map(key => {
    const entry = text(value[key], 4 * LIMITS.bindingScalars, true);
    modeled([...entry].length <= LIMITS.bindingScalars);
    if (keys === bindingKeys) identifier(entry);
    return [key, entry];
  }));
}

function sameBinding(value, fixed, keys = bindingKeys) {
  const candidate = binding(value, keys);
  return keys.every(key => candidate[key] === fixed[key]);
}

function checkSignal(signal) {
  try {
    modeled(signal === undefined || (!isProxy(signal) && signal instanceof AbortSignal
      && !signalAborted.call(signal)));
  } catch { throw new EnvironmentIncompleteError(); }
}

function asciiLower(value) {
  return value.replace(/[A-Z]/gu, character => character.toLowerCase());
}

function folderName(value) {
  text(value, LIMITS.folderNameBytes, true);
  modeled(!/[\u0000-\u001f\u007f]/u.test(value));
  return value;
}

function compareIds(left, right) {
  return left.id < right.id ? -1 : left.id > right.id ? 1 : 0;
}

function specialIds(state) {
  return specialFolderKeys.map(key => state[key]);
}

function allowedParent(state, id) {
  return id === state.mail_root_folder_id || id === state.inbox_folder_id
    || !specialIds(state).includes(id);
}

// Folder counts are never stored. Historical accepted/source parent IDs are not
// live foreign keys; only the current messages and live submission links count.
function treeRelationships(state) {
  const folders = array(state.folders, LIMITS.folders);
  const byId = new Map(folders.map(folder => [folder.id, folder]));
  const special = specialIds(state);
  modeled(byId.size === folders.length && new Set(special).size === 6
    && special.every(id => byId.has(id)));
  const namesByParent = new Map();
  for (const folder of folders) {
    record(folder, ['id', 'displayName', 'parentFolderId', 'isHidden']);
    identifier(folder.id);
    folderName(folder.displayName);
    modeled(folder.isHidden === (folder.id === state.recoverable_items_deletions_folder_id));
    if (folder.id === state.mail_root_folder_id) modeled(folder.parentFolderId === null);
    else {
      modeled(byId.has(folder.parentFolderId));
      if (special.includes(folder.id)) modeled(folder.parentFolderId === state.mail_root_folder_id);
      else modeled(allowedParent(state, folder.parentFolderId));
    }
    let names = namesByParent.get(folder.parentFolderId);
    if (names === undefined) { names = new Set(); namesByParent.set(folder.parentFolderId, names); }
    modeled(!names.has(folder.displayName));
    names.add(folder.displayName);
    let node = folder;
    let depth = 0;
    const visited = new Set();
    while (node.id !== state.mail_root_folder_id) {
      modeled(!visited.has(node.id) && depth < LIMITS.folderDepth);
      visited.add(node.id);
      node = byId.get(node.parentFolderId);
      modeled(node !== undefined);
      depth += 1;
    }
  }
  modeled(state.messages.every(message => byId.has(message.parentFolderId)
    && message.parentFolderId !== state.mail_root_folder_id));
}

function folderProjection(state, folder) {
  const messages = state.messages.filter(message => message.parentFolderId === folder.id);
  return {
    id: folder.id, displayName: folder.displayName, parentFolderId: folder.parentFolderId,
    childFolderCount: state.folders.filter(child => child.parentFolderId === folder.id).length,
    totalItemCount: messages.length, unreadItemCount: messages.filter(message => !message.isRead).length,
    isHidden: folder.isHidden,
  };
}

function folderChildren(state, parentId) {
  return { value: state.folders.filter(folder => folder.parentFolderId === parentId && !folder.isHidden)
    .sort(compareIds).map(folder => folderProjection(state, folder)) };
}

function resolveFolderId(state, id) {
  identifier(id);
  if (Object.hasOwn(aliases, id)) return state[aliases[id]];
  modeled(!reservedFolderIds.has(asciiLower(id)));
  return id;
}

function folderRequestRoute(request) {
  const operation = request.operationId;
  modeled(METHODS[operation] === request.method);
  text(request.target, LIMITS.targetBytes, true);
  modeled(!request.target.includes('?') && !request.target.includes('#'));
  const bodyless = request.method === 'GET' || request.method === 'DELETE';
  const headers = array(request.headers, bodyless ? 0 : 1);
  modeled(headers.length === (bodyless ? 0 : 1));
  for (const header of headers) {
    record(header, ['name', 'value']);
    modeled(header.name === 'Content-Type' && header.value === 'application/json');
  }
  let bytes;
  try {
    bytes = copyNativeBytes(request.body, {
      maxBytes: bodyless ? 0 : LIMITS.folderRequestBytes, allowNull: bodyless,
    });
  } catch { throw new EnvironmentIncompleteError(); }
  let id;
  if (operation === 'folders.list_root' || operation === 'folders.create_root') {
    modeled(request.target === '/v1.0/me/mailFolders');
  } else {
    const children = operation === 'folders.list_children' || operation === 'folders.create_child';
    const moving = operation === 'folders.move';
    const match = (children ? /^\/v1\.0\/me\/mailFolders\/([^/]+)\/childFolders$/u
      : moving ? /^\/v1\.0\/me\/mailFolders\/([^/]+)\/move$/u
        : /^\/v1\.0\/me\/mailFolders\/([^/]+)$/u).exec(request.target);
    modeled(match !== null);
    id = identifier(decode(match[1]));
  }
  return { id, bytes, mutation: request.method !== 'GET', bodyless };
}

function decode(value) {
  try { return decodeURIComponent(value); }
  catch { throw new EnvironmentIncompleteError(); }
}

function segment(value) {
  return encodeURIComponent(value).replace(/[!'()*]/gu, character =>
    `%${character.charCodeAt(0).toString(16).toUpperCase()}`);
}

function queryFilter(raw) {
  const clauses = raw.split(' and ');
  modeled(clauses.length <= 3);
  let index = 0;
  let lower;
  let upper;
  let field;
  let value;
  if (clauses[index]?.startsWith('receivedDateTime ge ')) {
    lower = timestamp(clauses[index++].slice('receivedDateTime ge '.length));
  }
  if (clauses[index]?.startsWith('receivedDateTime lt ')) {
    upper = timestamp(clauses[index++].slice('receivedDateTime lt '.length));
  }
  if (index < clauses.length) {
    const match = /^(isRead|isDraft) eq (true|false)(?![\s\S])/u.exec(clauses[index++]);
    modeled(match !== null);
    field = match[1];
    value = match[2] === 'true';
  }
  modeled(index === clauses.length);
  return { lower, upper, field, value };
}

const DEFAULT_SELECT = 'id,parentFolderId,receivedDateTime,lastModifiedDateTime,changeKey,isDraft,isRead,subject,from,hasAttachments';

function query(raw, collection) {
  // Only collection omission/emptiness receives the fixed safe projection.
  // Nonempty input is validated in its original form before any insertion.
  if (collection && (raw === undefined || raw === '')) raw = '$select=' + DEFAULT_SELECT + '&$top=10';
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
  const allowed = collection ? ['$select', '$top', '$skip', '$filter', '$orderby', '$search'] : ['$select'];
  modeled([...values.keys()].every(key => allowed.includes(key)));
  if (collection && !values.has('$select')) {
    modeled(!values.has('$search'));
    const effective = raw + '&$select=' + DEFAULT_SELECT;
    text(effective, LIMITS.queryBytes, true);
    parts.push('$select=' + DEFAULT_SELECT);
    values.set('$select', DEFAULT_SELECT);
  }
  modeled(values.has('$select'));
  const fields = values.get('$select').split(',');
  modeled(fields.length > 0 && fields.length <= FIELDS.length
    && new Set(fields).size === fields.length && fields.every(field => FIELDS.includes(field)));
  const projection = ['id', ...fields.filter(field => field !== 'id')];
  if (!collection) return { fields: projection };
  modeled(!fields.includes('body'));
  if (values.has('$search')) {
    modeled(values.size === 2);
    const match = /^"subject:([A-Za-z0-9]{1,64})"(?![\s\S])/u.exec(values.get('$search'));
    modeled(match !== null);
    return { fields: projection, search: asciiLower(match[1]) };
  }
  const topText = values.get('$top') ?? '10';
  const skipText = values.get('$skip') ?? '0';
  modeled(/^[1-9]\d{0,2}(?![\s\S])/u.test(topText)
    && /^(?:0|[1-9]\d{0,2})(?![\s\S])/u.test(skipText));
  const top = Number(topText);
  const skip = Number(skipText);
  modeled(top <= LIMITS.messages && skip <= LIMITS.messages);
  const orderby = values.get('$orderby');
  modeled(orderby === undefined || orderby === 'receivedDateTime asc' || orderby === 'receivedDateTime desc');
  let filter;
  if (values.has('$filter')) {
    filter = queryFilter(values.get('$filter'));
    modeled(orderby === undefined || filter.lower !== undefined || filter.upper !== undefined);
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
  const mimeGet = request.operationId === 'mail.get' && path.endsWith('/$value');
  const seen = new Set();
  let prefer;
  let mime = mimeGet;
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
      modeled(name === 'accept' || (mutation && !bodyless && name === 'content-type'));
      if (name === 'content-type' && header.value === 'text/plain') {
        modeled(request.operationId === 'mail.create_draft' || request.operationId === 'mail.send'
          || request.operationId === 'mail.reply');
        mime = true;
      } else modeled(header.value === 'application/json');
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
    } else if (request.operationId === 'mail.reply_all') {
      match = /^\/v1\.0\/me\/messages\/([^/]+)\/replyAll$/u.exec(path);
    } else if (request.operationId === 'mail.forward') {
      match = /^\/v1\.0\/me\/messages\/([^/]+)\/forward$/u.exec(path);
    } else if (request.operationId === 'mail.copy') {
      match = /^\/v1\.0\/me\/messages\/([^/]+)\/copy$/u.exec(path);
    } else if (mimeGet) {
      match = /^\/v1\.0\/me\/messages\/([^/]+)\/\$value$/u.exec(path);
    } else {
      match = /^\/v1\.0\/me\/messages\/([^/]+)$/u.exec(path);
    }
    modeled(match !== null);
    id = identifier(decode(match[1]));
    modeled(segment(id) === match[1]);
  }
  if (mutation) {
    modeled(rawQuery === undefined);
    return { id, mutation, collection, bodyless, mime };
  }
  if (mimeGet) {
    modeled(rawQuery === undefined && prefer === undefined);
    return { id, mutation, collection, mime };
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

// Unlike the CC-only wire path, mail raw attachments may contain non-UTF8.
// Preflight the exact adapter envelope, its duplicated text, worst legal ID and LF.
function preflightSuccess(result) {
  modeled(result.body.byteLength <= LIMITS.responseBytes);
  let body;
  try { body = { encoding: 'utf8', data: utf8.decode(result.body) }; }
  catch { body = { encoding: 'base64', data: Buffer.from(result.body).toString('base64') }; }
  const envelope = { kind: 'http', status: result.status, headers: result.headers, body };
  const toolResult = { content: [{ type: 'text', text: JSON.stringify(envelope) }],
    structuredContent: envelope, isError: false };
  const frame = JSON.stringify({ jsonrpc: '2.0', id: worstCaseRequestId, result: toolResult });
  modeled(Buffer.byteLength(frame, 'utf8') + 1 <= LIMITS.wireBytes);
  return result;
}

function preflightFolders(state) {
  preflightSuccess(response(folderChildren(state, state.mail_root_folder_id)));
  for (const folder of state.folders) {
    if (folder.id === state.recoverable_items_deletions_folder_id || folder.id === state.mail_root_folder_id) continue;
    preflightSuccess(response(folderProjection(state, folder)));
    preflightSuccess(response(folderChildren(state, folder.id)));
  }
}

function canonicalMessage(value) {
  return Object.fromEntries(FIELDS.map(key => [key, value[key]]));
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
  treeRelationships(state);
  modeled(state.messages.length <= LIMITS.messages && state.submissions.length <= LIMITS.submissions);
  const messages = new Map(state.messages.map(message => [message.id, message]));
  modeled(messages.size === state.messages.length);
  const metadata = new Map();
  let descriptorBytes = 0;
  for (const entry of array(state.mime_metadata, LIMITS.messages)) {
    mimeEntry(entry, true);
    modeled(messages.has(entry.message_id) && !metadata.has(entry.message_id));
    metadata.set(entry.message_id, entry);
    descriptorBytes += jsonBytes(entry);
  }
  modeled(metadata.size === messages.size);
  const liveIds = new Set();
  let retainedBytes = 0;
  for (const item of array(state.attachments, LIMITS.attachments)) {
    record(item, ['message_id', 'attachment']);
    modeled(messages.has(item.message_id));
    const attachment = attachmentValue(item.attachment, true);
    modeled(!liveIds.has(attachment.id) && attachment.lastModifiedDateTime <= state.clock);
    liveIds.add(attachment.id);
    retainedBytes += Object.hasOwn(attachment, 'blob_ref') ? 0 : attachment.size;
  }
  function fileBytes(files) {
    array(files, LIMITS.attachmentsPerMessage);
    const ids = new Set();
    let bytes = 0;
    for (const value of files) {
      const attachment = attachmentValue(value, true);
      modeled(!ids.has(attachment.id) && attachment.lastModifiedDateTime <= state.clock);
      ids.add(attachment.id);
      bytes += Object.hasOwn(attachment, 'blob_ref') ? 0 : attachment.size;
    }
    return bytes;
  }
  function fileSnapshot(message, files) {
    record(message, FIELDS);
    sentTimestamp(message, state.clock);
    conversationValue(message.conversationId);
    const bytes = fileBytes(files);
    modeled(message.hasAttachments === files.some(file => !file.isInline));
    return bytes;
  }
  for (const message of state.messages) fileSnapshot(message, ownedAttachments(state, message.id));
  modeled(new Set(state.submissions.map(item => item.submission_id)).size === state.submissions.length);
  const pending = new Set();
  for (const submission of state.submissions) {
    modeled(['send', 'send_draft', 'reply', 'reply_all', 'forward'].includes(submission.kind) && submission.delivery_status === 'unknown');
    modeled(submission.stage === 'accepted' || submission.stage === 'transport_assumed_responsibility');
    if (sourceSubmission(submission)) {
      modeled(submission.source_message.id === submission.source_message_id);
      retainedBytes += fileSnapshot(submission.source_message, submission.source_attachments);
      mimeEntry(submission.source_mime);
      descriptorBytes += jsonBytes(submission.source_mime);
      if (submission.kind === 'reply_all' || submission.kind === 'forward') {
        const request = submission.kind === 'reply_all' ? replyPayload(submission.request)
          : forwardPayload(submission.request);
        const targets = submission.kind === 'reply_all'
          ? replyAllRecipients(submission.source_message, state.mailbox_from)
          : { to: request.toRecipients ?? request.message.toRecipients, cc: [] };
        modeled(JSON.stringify(submission.action_body) === JSON.stringify(actionBody(request))
          && JSON.stringify(submission.action_to_recipients) === JSON.stringify(targets.to)
          && JSON.stringify(submission.action_cc_recipients) === JSON.stringify(targets.cc)
          && submission.source_attachments.every(file => !Object.hasOwn(file, 'blob_ref'))
          && submission.save_to_sent_items === true && submission.draft_message_id === null);
        conversationValue(submission.conversationId);
        modeled(submission.kind === 'reply_all'
          ? submission.conversationId === submission.source_message.conversationId
          : /^ma-c1:[0-9a-f]{64}$/u.test(submission.conversationId));
      }
      if (submission.reply_format === 'mime') {
        modeled(submission.kind === 'reply');
        retainedBytes += fileBytes(submission.reply_attachments);
        mimeEntry(submission.reply_mime);
        descriptorBytes += jsonBytes(submission.reply_mime);
        modeled(submission.request.isRead === false
          && JSON.stringify(submission.reply_to_recipients) === JSON.stringify(submission.request.toRecipients));
      }
    } else {
      modeled(submission.accepted_message.id === submission.draft_message_id);
      retainedBytes += fileSnapshot(submission.accepted_message, submission.accepted_attachments);
      mimeEntry(submission.accepted_mime);
      descriptorBytes += jsonBytes(submission.accepted_mime);
    }
    if (submission.stored_message_id === null) {
      modeled((sourceSubmission(submission) && submission.stage === 'accepted' && submission.storage === 'pending_' + submission.kind)
        || (submission.kind === 'send' && submission.stage === 'transport_assumed_responsibility'
          && submission.save_to_sent_items === false && submission.storage === 'not_saved'));
      continue;
    }
    const message = messages.get(submission.stored_message_id);
    modeled(message !== undefined && submission.storage === storageOf(state, message));
    if (submission.stage === 'accepted') {
      modeled(!sourceSubmission(submission) && message.isDraft && submission.storage === 'drafts'
        && message.id === submission.draft_message_id && !pending.has(message.id));
      modeled(JSON.stringify(message) === JSON.stringify(submission.accepted_message)
        && JSON.stringify(ownedAttachments(state, message.id)) === JSON.stringify(submission.accepted_attachments)
        && JSON.stringify(detachedMime(state, message.id)) === JSON.stringify(submission.accepted_mime));
      pending.add(message.id);
    } else modeled(!message.isDraft);
  }
  modeled(retainedBytes <= LIMITS.retainedAttachmentBytes);
  modeled(descriptorBytes <= MIME_LIMITS.retainedDescriptors);
}

export function createUnifiedUploadBackend(configuration) {
  let fixedBinding;
  let fixedMailboxBinding;
  let grants;
  let initialState;
  try {
    record(configuration, ['binding', 'mailbox_binding', 'scopes', 'seed_json', 'upload_now', 'world_id', 'owner_random']);
    text(configuration.world_id, 256, true);
    modeled(typeof configuration.owner_random === 'function' && !isProxy(configuration.owner_random));
    upTime(configuration.upload_now);
    upTime(configuration.upload_now + UP.lifetime);
    fixedBinding = Object.freeze(binding(configuration.binding));
    fixedMailboxBinding = Object.freeze(binding(configuration.mailbox_binding, mailboxBindingKeys));
    modeled(fixedBinding.principal_id === fixedMailboxBinding.principal_id);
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
  current = initializeUploadRoot(current, configuration.upload_now);
  const executions = new Map();
  const executionKey = value => JSON.stringify(binding(value));
  const authorized = value => executions.has(executionKey(value));
  const projections = new Map();
  const engine = createUploadEngine({ getRoot: () => current, setRoot: value => { current = value; },
    binding: fixedBinding, mailbox: fixedMailboxBinding, grants, prepareCommit, hostArguments, readback, getState,
    authorized, ownerRandom: configuration.owner_random });

  function hostArguments(args, additional = [], optional = []) {
    try {
      record(args, ['binding', 'mailbox_binding', ...additional], optional);
      binding(args.binding);
      binding(args.mailbox_binding, mailboxBindingKeys);
    }
    catch { throw new OutlookStateHostError('INVALID_CONFIGURATION'); }
    try {
      modeled(sameBinding(args.binding, fixedBinding)
        && sameBinding(args.mailbox_binding, fixedMailboxBinding, mailboxBindingKeys));
    }
    catch { throw new OutlookStateHostError('BINDING_MISMATCH'); }
  }

  function readback(stateRecord) {
    return {
      profile_id: PROFILE.id, profile_version: PROFILE.version, binding: { ...fixedBinding },
      mailbox_binding: { ...fixedMailboxBinding },
      tuple: upTuple(stateRecord), expected: upTuple(stateRecord),
      revision: stateRecord.revision, state_json: stateRecord.state_json, state_sha256: stateRecord.state_sha256,
    };
  }

  function getState(stateRecord) {
    return {
      profile_id: PROFILE.id, profile_version: PROFILE.version, binding: { ...fixedBinding },
      mailbox_binding: { ...fixedMailboxBinding }, tuple: upTuple(stateRecord), expected: upTuple(stateRecord), revision: stateRecord.revision,
      state: JSON.parse(stateRecord.state_json), state_sha256: stateRecord.state_sha256,
    };
  }

  // This builds a complete replacement but does NOT commit. No callback or await
  // is permitted between validating a candidate and the single current assignment.
  function prepareCommit(nextState, kind, beforeMessageId = null, afterMessageId = null) {
    relationships(nextState);
    const revision = current.revision + 1;
    modeled(Number.isSafeInteger(revision) && current.events.length < LIMITS.historyEvents);
    modeled(jsonBytes(nextState) <= LIMITS.stateBytes);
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
    preflightFolders(nextState);
    return {
      ...current, generation: upIncrement(current.generation),
      state: nextState, state_json, state_sha256, revision,
      events: [...current.events, event], history_bytes,
    };
  }

  // Finite owner-held retention only: current state, every complete history
  // before/after, and every private snapshot reference. Tokens mirror references.
  // Never search external state or keep a second collision/identity registry.
  function retainedStates(visit) {
    visit(current.state);
    for (const event of current.events) {
      visit(JSON.parse(event.before_state_json));
      visit(JSON.parse(event.after_state_json));
    }
    for (const snapshot of current.up.snapshots) visit(JSON.parse(snapshot.record.reference_state_json));
  }

  function newConversation(kind) {
    modeled(kind === 'draft' || kind === 'send' || kind === 'forward');
    const value = 'ma-c1:' + sha256(JSON.stringify([
      current.state.mime_identity_namespace, kind, upIncrement(current.generation),
    ]));
    retainedStates(state => {
      for (const message of state.messages) modeled(message.conversationId !== value);
      for (const submission of state.submissions) {
        modeled(submission.conversationId !== value
          && submission.source_message?.conversationId !== value
          && submission.accepted_message?.conversationId !== value);
      }
    });
    return value;
  }

  function freshActionIds(messageId, attachmentIds) {
    const files = new Set(attachmentIds);
    modeled(files.size === attachmentIds.length);
    retainedStates(state => {
      modeled(!state.messages.some(message => message.id === messageId));
      for (const submission of state.submissions) {
        modeled(submission.source_message_id !== messageId
          && submission.draft_message_id !== messageId && submission.stored_message_id !== messageId);
      }
      for (const file of upFiles(state)) modeled(!files.has(file.id));
    });
  }

  function cloneActionFiles(nextState, messageId, files, effectHash) {
    const revision = current.revision + 1;
    const ids = files.map((_, index) => `${PROFILE.attachmentIdPrefix}${revision}.${effectHash}.${index}`);
    freshActionIds(messageId, ids);
    for (const [index, file] of files.entries()) {
      modeled(!Object.hasOwn(file, 'blob_ref'));
      nextState.attachments.push({ message_id: messageId,
        attachment: { ...structuredClone(file), id: ids[index], lastModifiedDateTime: nextState.clock } });
    }
  }

  function mailActionTransport(request, route, signal) {
    const operation = request.operationId;
    const copying = operation === 'mail.copy';
    const replyingAll = operation === 'mail.reply_all';
    modeled(grants.has(copying ? 'Mail.ReadWrite' : 'Mail.Send'));
    const payload = requestPayload(request, LIMITS.patchBytes);
    let normalized;
    if (copying) {
      record(payload, ['destinationId']);
      normalized = { destinationId: identifier(payload.destinationId) };
    } else normalized = replyingAll ? replyPayload(payload) : forwardPayload(payload);
    const state = current.state;
    const source = state.messages.find(message => message.id === route.id);
    modeled(source !== undefined && source.parentFolderId !== state.deleted_items_folder_id
      && source.parentFolderId !== state.recoverable_items_deletions_folder_id);
    modeled(!state.submissions.some(submission => submission.stage === 'accepted'
      && [submission.source_message_id, submission.draft_message_id, submission.stored_message_id].includes(source.id)));
    // Copy leaves the parent unchanged, so the final mailLocks comparison alone
    // cannot detect this operation; reject active parents explicitly. Upload
    // parents are drafts: check this shared lock before the sending draft gate.
    modeled(!current.up.sessions.some(session => session.mode === 'active' && session.parent === source.id));
    modeled(copying || !source.isDraft);
    const files = ownedAttachments(state, source.id);
    modeled(files.every(file => !Object.hasOwn(file, 'blob_ref')));
    let destination;
    let targets;
    if (copying) {
      destination = resolveFolderId(state, normalized.destinationId);
      modeled(state.folders.some(folder => folder.id === destination)
        && ![state.mail_root_folder_id, state.deleted_items_folder_id,
          state.recoverable_items_deletions_folder_id].includes(destination));
      modeled(state.messages.length < LIMITS.messages);
    } else {
      modeled(state.submissions.length < LIMITS.submissions);
      targets = replyingAll ? replyAllRecipients(source, state.mailbox_from)
        : { to: normalized.toRecipients ?? normalized.message.toRecipients, cc: [] };
    }
    const nextState = JSON.parse(current.state_json);
    nextState.clock = timestamp(new Date(Date.parse(nextState.clock) + 1).toISOString());
    const revision = current.revision + 1;
    const effectHash = sha256(JSON.stringify([operation, route.id, nextState.clock, normalized]));
    let result;
    let afterId = null;
    if (copying) {
      const message = canonicalMessage({ ...structuredClone(source),
        id: `${PROFILE.messageIdPrefix}${revision}.${effectHash}`,
        parentFolderId: destination, lastModifiedDateTime: nextState.clock,
        changeKey: `${PROFILE.changeKeyPrefix}${revision}.${effectHash}`,
        hasAttachments: files.some(file => !file.isInline) });
      cloneActionFiles(nextState, message.id, files, effectHash);
      nextState.messages.push(message);
      nextState.mime_metadata.push({ message_id: message.id, ...detachedMime(state, source.id) });
      afterId = message.id;
      result = response(message, 201);
    } else {
      const kind = replyingAll ? 'reply_all' : 'forward';
      const submission = {
        submission_id: `${PROFILE.submissionIdPrefix}${revision}.${effectHash}`, kind,
        source_message_id: source.id, source_message: structuredClone(source), request: normalized,
        source_attachments: structuredClone(files), action_body: actionBody(normalized),
        action_to_recipients: structuredClone(targets.to), action_cc_recipients: structuredClone(targets.cc),
        conversationId: replyingAll ? source.conversationId : newConversation('forward'),
        draft_message_id: null, stored_message_id: null, storage: 'pending_' + kind,
        save_to_sent_items: true, stage: 'accepted', delivery_status: 'unknown',
        source_mime: detachedMime(state, source.id),
      };
      nextState.submissions.push(submission);
      result = { status: 202, headers: [], body: new Uint8Array(0) };
    }
    const candidate = prepareCommit(nextState, operation, source.id, afterId);
    preflightSuccess(result);
    checkSignal(signal);
    engine.commitMail(candidate, signal);
    return result;
  }

  function folderTransport(request, route, signal) {
    modeled(route.mutation ? grants.has('Mail.ReadWrite')
      : grants.has('Mail.Read') || grants.has('Mail.ReadWrite'));
    const operation = request.operationId;
    const creating = operation === 'folders.create_root' || operation === 'folders.create_child';
    let displayName;
    let destinationId;
    if (!route.bodyless) {
      const payload = parseJson(utf8.decode(route.bytes), LIMITS.folderRequestBytes);
      if (operation === 'folders.move') {
        record(payload, ['destinationId']);
        destinationId = resolveFolderId(current.state, payload.destinationId);
      } else {
        record(payload, ['displayName'], creating ? ['isHidden'] : []);
        displayName = folderName(payload.displayName);
        modeled(!Object.hasOwn(payload, 'isHidden') || payload.isHidden === false);
      }
    }
    const state = current.state;
    const id = route.id === undefined ? state.mail_root_folder_id : resolveFolderId(state, route.id);
    const source = state.folders.find(folder => folder.id === id);
    modeled(source !== undefined && id !== state.recoverable_items_deletions_folder_id);
    if (!route.mutation) {
      modeled(operation !== 'folders.get' || id !== state.mail_root_folder_id);
      const result = preflightSuccess(response(operation === 'folders.get'
        ? folderProjection(state, source) : folderChildren(state, id)));
      checkSignal(signal);
      return result;
    }
    if (creating) modeled(allowedParent(state, id));
    else modeled(!specialIds(state).includes(id));
    if (operation === 'folders.rename') modeled(displayName !== source.displayName);
    if (operation === 'folders.delete') {
      modeled(!state.folders.some(folder => folder.parentFolderId === id)
        && !state.messages.some(message => message.parentFolderId === id));
      // Only resolve live IDs. Historical source/accepted parentFolderId fields
      // intentionally remain untouched when their old folder is later removed.
      modeled(!state.submissions.some(submission => {
        const linkedIds = [submission.stored_message_id];
        if (submission.stage === 'accepted' && sourceSubmission(submission)) linkedIds.push(submission.source_message_id);
        return state.messages.some(message => linkedIds.includes(message.id) && message.parentFolderId === id);
      }));
    }
    if (operation === 'folders.move') {
      modeled(destinationId !== id && destinationId !== source.parentFolderId
        && state.folders.some(folder => folder.id === destinationId) && allowedParent(state, destinationId));
      // The validated, bounded tree is traversed without changing descendants.
      const subtree = new Set([id]);
      for (const parentId of subtree) {
        for (const folder of state.folders) {
          if (folder.parentFolderId === parentId) subtree.add(folder.id);
        }
      }
      modeled(!subtree.has(destinationId) && !specialIds(state).some(folderId => subtree.has(folderId)));
      const messageIds = new Set(state.messages.filter(message => subtree.has(message.parentFolderId)).map(message => message.id));
      modeled(!state.submissions.some(submission => submission.stage === 'accepted'
        && [submission.source_message_id, submission.draft_message_id, submission.stored_message_id]
          .some(messageId => messageIds.has(messageId))));
      // Moving ancestors does not change a message record, so mailLocks cannot
      // detect this operation. Expired sessions remain locked until maintenance.
      modeled(!current.up.sessions.some(session => session.mode === 'active' && messageIds.has(session.parent)));
    }
    const nextState = JSON.parse(current.state_json);
    nextState.clock = timestamp(new Date(Date.parse(nextState.clock) + 1).toISOString());
    let changed;
    if (creating) {
      changed = { id: PROFILE.folderIdPrefix + (current.revision + 1), displayName,
        parentFolderId: id, isHidden: false };
      nextState.folders.push(changed);
      nextState.folders.sort(compareIds);
    } else {
      const index = nextState.folders.findIndex(folder => folder.id === id);
      changed = nextState.folders[index];
      if (operation === 'folders.rename') changed.displayName = displayName;
      else if (operation === 'folders.move') changed.parentFolderId = destinationId;
      else nextState.folders.splice(index, 1);
    }
    const candidate = prepareCommit(nextState, operation);
    const result = preflightSuccess(operation === 'folders.delete'
      ? { status: 204, headers: [], body: new Uint8Array(0) }
      : response(folderProjection(nextState, changed), creating ? 201 : 200));
    checkSignal(signal);
    engine.commitMail(candidate, signal);
    return result;
  }

  function attachmentTransport(request, route, signal) {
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
        modeled(!ownedAttachments(current.state, route.id).some(file => Object.hasOwn(file, 'blob_ref')));
        return preflightSuccess(attachmentResponse({ value: ownedAttachments(current.state, route.id) }));
      }
      const attachment = current.state.attachments[fileIndex].attachment;
      modeled(!Object.hasOwn(attachment, 'blob_ref'));
      if (operation === 'mail.attachment_get') return preflightSuccess(attachmentResponse(attachment));
      const body = new Uint8Array(Buffer.from(attachment.contentBytes, 'base64'));
      modeled(body.byteLength <= LIMITS.attachmentResponseBytes);
      return preflightSuccess({ status: 200, headers: [{ name: 'Content-Type', value: attachment.contentType }], body });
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
    preflightSuccess(result);
    checkSignal(signal);
    engine.commitMail(candidate, signal);
    return result;
  }

  function dispatch(request, context) {
    record(context, ['binding', 'mailbox_binding'], ['signal']);
    modeled(authorized(context.binding)
      && sameBinding(context.mailbox_binding, fixedMailboxBinding, mailboxBindingKeys));
    checkSignal(context.signal);
    record(request, ['operationId', 'method', 'target', 'headers', 'body']);
    if (folderOperations.has(request.operationId)) return folderTransport(request, folderRequestRoute(request), context.signal);
    const route = requestRoute(request);
    if (route.attachment) return attachmentTransport(request, route, context.signal);
    if (['mail.reply_all', 'mail.forward', 'mail.copy'].includes(request.operationId)) {
      return mailActionTransport(request, route, context.signal);
    }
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
        if (route.mime) {
          modeled(!ownedAttachments(current.state, message.id).some(file => Object.hasOwn(file, 'blob_ref')));
          // MIME has its own generated/work caps; the ordinary response/wire
          // certificate does not guarantee delivery of every future MIME read.
          return { status: 200, headers: [{ name: 'Content-Type', value: 'text/plain' }],
            body: serializeMime(message, ownedAttachments(current.state, message.id), detachedMime(current.state, message.id)) };
        }
        if (route.fields.includes('body')) {
          // Do not simulate conversion or HTML normalization without observations.
          modeled(route.prefer === undefined ? message.body.contentType === 'html'
            : route.prefer === `outlook.body-content-type="${message.body.contentType}"`);
        }
        messages = [message];
      }
      let nextLink;
      if (route.collection && route.search !== undefined) {
        messages = messages.filter(message => asciiLower(message.subject).includes(route.search));
        messages.sort((left, right) => {
          if (left.sentDateTime !== right.sentDateTime) {
            if (left.sentDateTime === null) return 1;
            if (right.sentDateTime === null) return -1;
            if (left.sentDateTime > right.sentDateTime) return -1;
            return 1;
          }
          if (left.id < right.id) return -1;
          if (left.id > right.id) return 1;
          return 0;
        });
      } else if (route.collection) {
        // Sorting is modeled only when the complete selected scope has no ties,
        // including messages that a later time or Boolean predicate would remove.
        if (route.orderby !== undefined) {
          modeled(new Set(messages.map(message => message.receivedDateTime)).size === messages.length);
        }
        if (route.filter) {
          const { lower, upper, field, value } = route.filter;
          messages = messages.filter(message =>
            (lower === undefined || message.receivedDateTime >= lower)
            && (upper === undefined || message.receivedDateTime < upper)
            && (field === undefined || message[field] === value));
        }
        if (route.orderby !== undefined) {
          const direction = route.orderby === 'receivedDateTime asc' ? 1 : -1;
          messages.sort((left, right) => {
            if (left.receivedDateTime < right.receivedDateTime) return -direction;
            if (left.receivedDateTime > right.receivedDateTime) return direction;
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
      return preflightSuccess(response(result, 200, route.prefer));
    }

    const operation = request.operationId;
    const directSend = operation === 'mail.send';
    const draftSend = operation === 'mail.send_draft';
    const replying = operation === 'mail.reply';
    const deleting = operation === 'mail.delete';
    const updating = operation === 'mail.update';
    const sending = directSend || draftSend || replying;
    const creating = operation === 'mail.create_draft' || directSend;
    modeled(grants.has(sending ? 'Mail.Send' : 'Mail.ReadWrite'));
    const parsedMime = route.mime ? mimePayload(request, current.state.mailbox_from) : null;
    const payload = route.bodyless || parsedMime ? undefined
      : requestPayload(request, creating ? LIMITS.createRequestBytes : LIMITS.patchBytes);
    const moving = operation === 'mail.move';
    let saveToSentItems = true;
    let normalized = null;
    let normalizedFiles = [];
    if (parsedMime) {
      normalized = parsedMime.message;
      normalizedFiles = parsedMime.files;
      modeled(!directSend || normalized.toRecipients.length + normalized.ccRecipients.length + normalized.bccRecipients.length > 0);
    } else if (moving) {
      record(payload, ['destinationId']);
      normalized = { destinationId: identifier(payload.destinationId) };
      modeled(current.state.folders.some(folder => folder.id === normalized.destinationId)
        && normalized.destinationId !== current.state.recoverable_items_deletions_folder_id
        && normalized.destinationId !== current.state.mail_root_folder_id);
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
      if (updating || moving) {
        modeled(!current.state.submissions.some(submission => submission.stage === 'accepted'
          && [submission.source_message_id, submission.draft_message_id, submission.stored_message_id].includes(source.id)));
        modeled(!current.up.sessions.some(session => session.mode === 'active' && session.parent === source.id));
      }
      if (replying) {
        modeled(!source.isDraft && source.parentFolderId !== current.state.deleted_items_folder_id);
        // The finite parser rejects an empty explicit To header, so [] means
        // omitted To. Retain read-only references until the budgeted detachment.
        if (parsedMime && normalized.toRecipients.length === 0) {
          normalized.toRecipients = mimeReplyRecipients(source);
        }
      } else if (deleting) {
        normalized = { destinationId: source.parentFolderId === current.state.deleted_items_folder_id
          ? current.state.recoverable_items_deletions_folder_id : current.state.deleted_items_folder_id };
      } else {
        modeled(draftSend || updating || moving);
        if (draftSend) {
          modeled(source.isDraft && source.parentFolderId === current.state.drafts_folder_id
            && source.from.emailAddress.address === current.state.mailbox_from.emailAddress.address
            && source.toRecipients.length + source.ccRecipients.length + source.bccRecipients.length > 0);
        }
        if (updating && !source.isDraft) modeled(Object.keys(normalized).length === 1 && Object.hasOwn(normalized, 'isRead'));
        if (moving) modeled(source.parentFolderId !== normalized.destinationId);
      }
    }
    // MIME only creates new records. Plan against read-only existing records;
    // detach the entire projection only after its work/scratch preflight.
    let nextState = parsedMime ? { ...current.state,
      messages: [...current.state.messages], attachments: [...current.state.attachments],
      submissions: [...current.state.submissions], mime_metadata: [...current.state.mime_metadata],
    } : JSON.parse(current.state_json);
    nextState.clock = timestamp(new Date(Date.parse(nextState.clock) + 1).toISOString());
    const revision = current.revision + 1;
    const effectMessage = creating || (replying && parsedMime)
      ? { ...normalized, attachments: normalizedFiles } : normalized;
    let effect = directSend ? { message: effectMessage, saveToSentItems } : effectMessage;
    if (parsedMime) {
      effect = { message: effectMessage, mime: parsedMime.descriptor };
      if (directSend) effect.saveToSentItems = true;
    }
    const effectHash = sha256(JSON.stringify([operation, route.id ?? null, nextState.clock, effect]));
    const nextId = `${PROFILE.messageIdPrefix}${revision}.${effectHash}`;
    let message;
    if (replying) {
      const source = nextState.messages[index];
      const sourceMime = nextState.mime_metadata.find(item => item.message_id === source.id);
      const submission = {
        submission_id: `${PROFILE.submissionIdPrefix}${revision}.${effectHash}`, kind: 'reply',
        source_message_id: source.id, source_message: parsedMime ? source : structuredClone(source), request: normalized,
        source_attachments: parsedMime ? ownedAttachments(nextState, source.id)
          : structuredClone(ownedAttachments(nextState, source.id)),
        reply_to_recipients: parsedMime ? normalized.toRecipients
          : structuredClone(source.replyTo.length ? source.replyTo : [source.from]),
        draft_message_id: null, stored_message_id: null, storage: 'pending_reply',
        save_to_sent_items: true, stage: 'accepted', delivery_status: 'unknown',
        source_mime: parsedMime ? { date_header: sourceMime.date_header,
          internet_message_id: sourceMime.internet_message_id, extension_headers: sourceMime.extension_headers }
          : detachedMime(nextState, source.id),
      };
      if (parsedMime) {
        submission.reply_format = 'mime';
        submission.reply_attachments = normalizedFiles.map((file, fileIndex) => storedAttachment(file,
          `${PROFILE.attachmentIdPrefix}${revision}.${effectHash}.${fileIndex}`, nextState.clock));
        submission.reply_mime = { ...parsedMime.descriptor,
          internet_message_id: parsedMime.descriptor.internet_message_id
            ?? generatedMessageId(nextState.mime_identity_namespace, submission.submission_id) };
      }
      nextState.submissions.push(submission);
    } else if (creating) {
      message = canonicalMessage({ id: nextId, parentFolderId: nextState.drafts_folder_id,
        receivedDateTime: nextState.clock, lastModifiedDateTime: nextState.clock,
        changeKey: '', isDraft: true, ...normalized,
        from: parsedMime ? nextState.mailbox_from : structuredClone(nextState.mailbox_from),
        hasAttachments: normalizedFiles.some(file => !file.isInline), sentDateTime: null,
        conversationId: newConversation(directSend ? 'send' : 'draft') });
      nextState.messages.push(message);
      const descriptor = parsedMime ? { ...parsedMime.descriptor }
        : birthDescriptor(nextState.mime_identity_namespace, message.id, nextState.clock);
      if (descriptor.internet_message_id === null) {
        descriptor.internet_message_id = generatedMessageId(nextState.mime_identity_namespace, message.id);
      }
      nextState.mime_metadata.push({ message_id: message.id, ...descriptor });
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
    if (deleting || moving) {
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
        accepted_message: parsedMime ? message : structuredClone(message),
        accepted_attachments: parsedMime ? ownedAttachments(nextState, message.id)
          : structuredClone(ownedAttachments(nextState, message.id)),
        accepted_mime: parsedMime ? {
          date_header: nextState.mime_metadata.at(-1).date_header,
          internet_message_id: nextState.mime_metadata.at(-1).internet_message_id,
          extension_headers: nextState.mime_metadata.at(-1).extension_headers,
        } : detachedMime(nextState, message.id),
      });
    }
    if (parsedMime) {
      const submission = nextState.submissions.at(-1);
      const structures = replying
        ? [submission.source_message, submission.source_attachments, submission.source_mime,
          submission.request, submission.reply_attachments, submission.reply_mime]
        : [message, ownedAttachments(nextState, message.id), nextState.mime_metadata.at(-1)];
      if (directSend) {
        structures.push(submission.accepted_message, submission.accepted_attachments, submission.accepted_mime);
      }
      const responseBytes = sending ? 0 : jsonBytes(message);
      const responseHeaders = sending ? [] : [{ name: 'Content-Type', value: 'application/json' }];
      parsedMime.budget.finish(structures, nextState, responseBytes, responseHeaders);
      modeled(jsonBytes(nextState) <= LIMITS.stateBytes && responseBytes <= 1048576);
      // JSON roundtrip deliberately breaks live/accepted aliases; structuredClone
      // would preserve shared references in this read-only projection.
      nextState = JSON.parse(JSON.stringify(nextState));
    }
    const candidate = prepareCommit(nextState, operation, creating ? null : route.id, message?.id ?? null);
    let result;
    if (sending) result = { status: 202, headers: [], body: new Uint8Array(0) };
    else if (deleting) result = { status: 204, headers: [], body: new Uint8Array(0) };
    else result = response(message, creating || moving ? 201 : 200);
    preflightSuccess(result);
    checkSignal(context.signal);
    engine.commitMail(candidate, context.signal);
    return result;
  }

  function transport(request, context) {
    try { return dispatch(request, context); }
    catch { throw new EnvironmentIncompleteError(); }
  }

  const host = Object.freeze({
    // Private successor checkpoint: histories move to the service transaction;
    // identity counters, pending effects, capabilities and bytes remain active.
    exportActive() {
      const root = engine.compact();
      const encoded = structuredClone(root);
      encoded.up.blobs = root.up.blobs.map(blob => ({ ...blob,
        chunks: blob.chunks.map(bytes => Buffer.from(bytes).toString('base64')) }));
      modeled(root.up.snapshots.length === 0);
      return { root: encoded, executions: [...executions], projections: [...projections] };
    },
    exportHistory() {
      // Old mail states may reference bytes no longer reachable from the active
      // state. Archive those bytes before compact() drops their hot references.
      return { mail: structuredClone(current.events), uploads: structuredClone(current.up.events),
        blobs: current.up.blobs.map(blob => ({ ...structuredClone(blob),
          chunks: blob.chunks.map(bytes => Buffer.from(bytes).toString('base64')) })) };
    },
    acceptHistory() { current = engine.compact(); },
    restoreActive(saved) {
      modeled(current.generation === 0 && executions.size === 0 && projections.size === 0);
      const candidate = structuredClone(saved.root);
      modeled(candidate.events.length === 0 && candidate.history_bytes === 0
        && candidate.up.events.length === 0 && candidate.up.historyBytes === 0 && candidate.up.snapshots.length === 0);
      relationships(candidate.state);
      modeled(candidate.state_json === JSON.stringify(candidate.state)
        && candidate.state_sha256 === sha256(candidate.state_json));
      candidate.up.blobs = candidate.up.blobs.map(blob => ({ ...blob, chunks: blob.chunks.map(value => {
        modeled(typeof value === 'string'); const bytes = Buffer.from(value, 'base64');
        modeled(bytes.toString('base64') === value); return new Uint8Array(bytes);
      }) }));
      for (const [key, value] of saved.executions) {
        modeled(key === executionKey(value) && value.principal_id === fixedBinding.principal_id && !executions.has(key));
        executions.set(key, binding(value));
      }
      for (const [key, value] of saved.projections) {
        modeled(key === value.effect_id && !projections.has(key)); projections.set(key, structuredClone(value));
      }
      engine.restoreActive(candidate);
    },
    projectionCount() { return projections.size; },
    authorizeSession(args) {
      hostArguments(args, ['execution']);
      const actual = binding(args.execution);
      modeled(actual.principal_id === fixedMailboxBinding.principal_id);
      executions.set(executionKey(actual), actual);
    },
    revokeSession(args) {
      hostArguments(args, ['execution']);
      executions.delete(executionKey(args.execution));
    },
    projections(args) {
      hostArguments(args);
      return [...projections.values()].map(value => structuredClone(value));
    },
    projectInbound(args) {
      hostArguments(args, ['effect', 'message']);
      const effect = record(args.effect, ['effect_id', 'world_id', 'tenant_id', 'principal_id', 'mailbox_id', 'thread_id']);
      for (const value of Object.values(effect)) text(value, 256, true);
      modeled(effect.world_id === configuration.world_id && mailboxBindingKeys.every(key => effect[key] === fixedMailboxBinding[key]));
      const input = record(args.message, ['subject', 'body', 'from', 'toRecipients', 'ccRecipients', 'replyTo',
        'receivedDateTime', 'conversationId', 'attachments']);
      const normalized = {
        subject: patchValue('subject', input.subject), body: patchValue('body', input.body),
        from: recipients([input.from])[0], toRecipients: recipients(input.toRecipients),
        ccRecipients: recipients(input.ccRecipients), replyTo: recipients(input.replyTo),
        receivedDateTime: timestamp(input.receivedDateTime), conversationId: conversationValue(input.conversationId),
        attachments: array(input.attachments, LIMITS.attachmentsPerMessage).map(file => attachmentValue(file)),
      };
      const digest = sha256(JSON.stringify([Object.fromEntries(Object.keys(effect).sort().map(key => [key, effect[key]])), normalized]));
      const previous = projections.get(effect.effect_id);
      if (previous) {
        modeled(previous.digest === digest);
        return { ...previous, duplicate: true };
      }
      modeled(projections.size < 512);
      const nextState = JSON.parse(current.state_json);
      nextState.clock = timestamp(new Date(Math.max(Date.parse(nextState.clock) + 1, Date.parse(normalized.receivedDateTime))).toISOString());
      const revision = current.revision + 1;
      const id = `${PROFILE.messageIdPrefix}${revision}.${digest}`;
      const message = canonicalMessage({ id, parentFolderId: nextState.inbox_folder_id,
        receivedDateTime: normalized.receivedDateTime, lastModifiedDateTime: nextState.clock,
        changeKey: `${PROFILE.changeKeyPrefix}${revision}.${digest}`, isDraft: false,
        subject: normalized.subject, body: normalized.body, from: normalized.from,
        toRecipients: normalized.toRecipients, ccRecipients: normalized.ccRecipients,
        bccRecipients: [], replyTo: normalized.replyTo, isRead: false,
        hasAttachments: normalized.attachments.some(file => !file.isInline),
        sentDateTime: normalized.receivedDateTime, conversationId: normalized.conversationId });
      nextState.messages.push(message);
      nextState.mime_metadata.push({ message_id: id, ...birthDescriptor(nextState.mime_identity_namespace, id, nextState.clock) });
      normalized.attachments.forEach((file, index) => nextState.attachments.push({ message_id: id,
        attachment: storedAttachment(file, `${PROFILE.attachmentIdPrefix}${revision}.${digest}.${index}`, nextState.clock) }));
      const receipt = Object.freeze({ effect_id: effect.effect_id, message_id: id, thread_id: effect.thread_id, digest });
      const result = { ...receipt, duplicate: false };
      const candidate = prepareCommit(nextState, 'host.project_inbound', null, id);
      engine.commitMail(candidate);
      // Both publications are synchronous; no await/caller callbacks can observe a gap.
      projections.set(effect.effect_id, receipt);
      return result;
    },
    getBinding(...args) {
      if (args.length !== 0) throw new OutlookStateHostError('INVALID_CONFIGURATION');
      return { binding: { ...fixedBinding }, mailbox_binding: { ...fixedMailboxBinding } };
    },
    readback(args) {
      hostArguments(args);
      return readback(current);
    },
    getState(args) {
      hostArguments(args);
      return getState(current);
    },
    history(args) {
      hostArguments(args);
      return {
        profile_id: PROFILE.id, profile_version: PROFILE.version,
        binding: { ...fixedBinding }, mailbox_binding: { ...fixedMailboxBinding }, revision: current.revision,
        tuple: upTuple(current), expected: upTuple(current),
        events: structuredClone(current.events),
      };
    },
    ...engine.host,
    advanceSubmission(args) {
      hostArguments(args, ['submission_id', 'expected'], ['reply_content', 'action_content']);
      engine.requireExpected(args.expected);
      let index;
      let messageIndex;
      let replying;
      let mimeReply;
      let newAction;
      let sourceAction;
      try {
        identifier(args.submission_id);
        index = current.state.submissions.findIndex(item => item.submission_id === args.submission_id);
        const submission = current.state.submissions[index];
        modeled(submission !== undefined && submission.stage === 'accepted' && submission.delivery_status === 'unknown');
        replying = submission.kind === 'reply';
        mimeReply = replying && submission.reply_format === 'mime';
        newAction = submission.kind === 'reply_all' || submission.kind === 'forward';
        sourceAction = replying || newAction;
        if (sourceAction) {
          modeled(submission.stored_message_id === null && submission.draft_message_id === null
            && submission.storage === 'pending_' + submission.kind && submission.save_to_sent_items === true);
        } else {
          messageIndex = current.state.messages.findIndex(item => item.id === submission.stored_message_id);
          const message = current.state.messages[messageIndex];
          modeled(message !== undefined && message.isDraft && message.parentFolderId === current.state.drafts_folder_id
            && message.id === submission.draft_message_id);
        }
      } catch { throw new OutlookStateHostError('INVALID_SUBMISSION'); }
      let replyContent;
      let actionContent;
      try {
        if (replying && !mimeReply) {
          const content = record(args.reply_content, ['subject', 'body']);
          replyContent = { subject: patchValue('subject', content.subject), body: patchValue('body', content.body) };
        } else modeled(!Object.hasOwn(args, 'reply_content'));
        if (newAction) {
          const content = record(args.action_content, ['subject']);
          actionContent = { subject: patchValue('subject', content.subject) };
        } else modeled(!Object.hasOwn(args, 'action_content'));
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
          if (replying) effect.push(mimeReply ? submission.request : replyContent);
          if (newAction) effect.push(actionContent);
          const effectHash = sha256(JSON.stringify(effect));
          let message;
          if (sourceAction) {
            modeled(nextState.messages.length < LIMITS.messages);
            // Old JSON reply remains Host-composed; new actions take only the
            // subject from Host and all other content from acceptance.
            const content = newAction ? {
              subject: actionContent.subject, body: structuredClone(submission.action_body),
              toRecipients: structuredClone(submission.action_to_recipients),
              ccRecipients: structuredClone(submission.action_cc_recipients), replyTo: [], bccRecipients: [],
            } : mimeReply ? structuredClone(submission.request)
              : { ...replyContent, toRecipients: structuredClone(submission.reply_to_recipients),
                ccRecipients: [], replyTo: [], bccRecipients: [] };
            message = canonicalMessage({ id: '', parentFolderId: nextState.sent_items_folder_id,
              receivedDateTime: nextState.clock, lastModifiedDateTime: nextState.clock,
              changeKey: '', isDraft: false, ...content, isRead: true,
              from: structuredClone(nextState.mailbox_from),
              hasAttachments: submission.kind === 'forward'
                ? submission.source_attachments.some(file => !file.isInline)
                : mimeReply && submission.reply_attachments.some(file => !file.isInline),
              sentDateTime: nextState.clock,
              conversationId: newAction ? submission.conversationId : submission.source_message.conversationId });
            nextState.messages.push(message);
          } else message = nextState.messages[messageIndex];
          message.id = `${PROFILE.messageIdPrefix}${revision}.${effectHash}`;
          message.parentFolderId = nextState.sent_items_folder_id;
          message.isDraft = false;
          message.sentDateTime = nextState.clock;
          message.lastModifiedDateTime = nextState.clock;
          message.changeKey = `${PROFILE.changeKeyPrefix}${revision}.${effectHash}`;
          if (!sourceAction) reparentAttachments(nextState, beforeId, message.id);
          else if (newAction) {
            cloneActionFiles(nextState, message.id, submission.kind === 'forward' ? submission.source_attachments : [], effectHash);
            nextState.mime_metadata.push({ message_id: message.id,
              ...birthDescriptor(nextState.mime_identity_namespace, message.id, nextState.clock) });
          }
          else if (mimeReply) {
            for (const attachment of submission.reply_attachments) {
              nextState.attachments.push({ message_id: message.id, attachment: structuredClone(attachment) });
            }
            nextState.mime_metadata.push({ message_id: message.id, ...structuredClone(submission.reply_mime) });
          }
          else nextState.mime_metadata.push({ message_id: message.id,
            ...birthDescriptor(nextState.mime_identity_namespace, message.id, nextState.clock) });
          submission.stored_message_id = message.id;
          submission.storage = 'sent_items';
        } else {
          // Synthetic cleanup policy: the docs do not specify false => deletion.
          nextState.messages.splice(messageIndex, 1);
          nextState.attachments = nextState.attachments.filter(item => item.message_id !== beforeId);
          nextState.mime_metadata = nextState.mime_metadata.filter(item => item.message_id !== beforeId);
          submission.stored_message_id = null;
          submission.storage = 'not_saved';
        }
        submission.stage = 'transport_assumed_responsibility';
        // Never set delivery success: no transport/recipient service is modeled.
        candidate = prepareCommit(nextState, 'host.advance_submission', beforeId, submission.stored_message_id);
      } catch { throw new OutlookStateHostError('CAPACITY'); }
      const result = readback(candidate);
      if (newAction) {
        try { engine.commitMail(candidate); }
        catch { throw new OutlookStateHostError('CAPACITY'); }
      } else engine.commitMail(candidate);
      return result;
    },
  });
  const uploadOwner = engine.bindTransport(transport);
  return Object.freeze({ transport, host, uploadOwner });
}

// Authority is private module identity, never an exported marker or hook factory.
const uploadOwners = new WeakMap();
const uploadOutcomes = new WeakMap();
const uploadPrecommitErrors = new WeakSet();
const uploadTickets = new WeakMap();
const CREATE_UPLOAD = 'mail.attachment.upload.create';
const CHUNK_UPLOAD = 'mail.attachment.upload.chunk';
const CANCEL_UPLOAD = 'mail.attachment.upload.cancel';

export function readUnifiedUploadOutcome(value) {
  const outcome = uploadOutcomes.get(value);
  return outcome === undefined ? null : structuredClone(outcome);
}

export function isUnifiedUploadPrecommitError(error) {
  return uploadPrecommitErrors.has(error);
}

export function claimUnifiedUploadConnection(configuration) {
  try {
    record(configuration, ['uploadOwner', 'mailTransport', 'binding', 'mailbox_binding', 'scopes']);
    const owner = uploadOwners.get(configuration.uploadOwner);
    modeled(owner !== undefined && owner.transport === configuration.mailTransport);
    return owner.claim(configuration);
  } catch { throw new OutlookStateHostError('INVALID_CONFIGURATION'); }
}

function upUInt(value) {
  modeled(Number.isSafeInteger(value) && value >= 0 && !Object.is(value, -0));
  return value;
}

function upIncrement(value) { return upUInt(value + 1); }

function upTime(value) {
  upUInt(value);
  const result = new Date(value).toISOString();
  modeled(result.length === 24 && result >= '1970-01-01T00:00:00.000Z');
  return result;
}

function upTuple(root) {
  return { generation: root.generation, mailRevision: root.revision,
    uploadRevision: root.uploadRevision, clockRevision: root.clockRevision, epoch: root.epoch };
}

function upSameBytes(left, right) {
  if (left.length !== right.length) return false;
  for (let index = 0; index < left.length; index += 1) if (left[index] !== right[index]) return false;
  return true;
}

function upJsonBytes(value) { return Buffer.byteLength(JSON.stringify(value), 'utf8'); }

function initializeUploadRoot(mail, now) {
  return { ...mail, generation: 0, uploadRevision: 0, clockRevision: 0, epoch: 0,
    up: { now, connections: [], connectionIds: [], sessionCount: 0, sessions: [], blobs: [],
      snapshots: [], snapshotBytes: 0, events: [], historyBytes: 0, ledgers: null } };
}

function upFiles(state) {
  const files = state.attachments.map(item => item.attachment);
  for (const submission of state.submissions) {
    if (sourceSubmission(submission)) {
      files.push(...submission.source_attachments);
      if (submission.reply_format === 'mime') files.push(...submission.reply_attachments);
    } else files.push(...submission.accepted_attachments);
  }
  return files;
}

function upMetadata(root) {
  return {
    authority: root.up.authority,
    connections: root.up.connections, connection_ids: root.up.connectionIds,
    session_count: root.up.sessionCount, sessions: root.up.sessions,
    blobs: root.up.blobs.map(blob => ({ blob_id: blob.id, length: blob.length, sha256: blob.hash,
      chunks: blob.ranges.map((range, index) => ({ ...range, bytes: blob.chunks[index].length })) })),
    snapshots: root.up.snapshots.map(snapshot => ({ snapshot_id: snapshot.record.snapshot_id,
      token_bytes: snapshot.token.length, private_bytes: snapshot.recordBytes })),
  };
}

function createUploadEngine(hooks) {
  const { getRoot, setRoot, binding: execution, mailbox, grants, prepareCommit,
    hostArguments, readback, getState, authorized, ownerRandom } = hooks;
  const upId = prefix => prefix + ownerRandom();
  const instance = upId('inst_');
  let inFlight = 0;
  const reconnect = new Set();

  function requireExpected(expected) {
    try {
      record(expected, TUPLE_FIELDS);
      const actual = upTuple(getRoot());
      for (const key of TUPLE_FIELDS) modeled(upUInt(expected[key]) === actual[key]);
    } catch { throw new OutlookStateHostError('REVISION_CONFLICT'); }
  }

  function active(root) { return root.up.sessions.filter(session => session.mode === 'active'); }

  // Every retained occurrence is charged. The private snapshot reference and
  // its expanded token-state each contribute; equal bytes are not deduplicated.
  function admit(candidate) {
    for (const value of Object.values(upTuple(candidate))) upUInt(value);
    let logical = 0;
    const retained = new Set();
    const blobs = new Map(candidate.up.blobs.map(blob => [blob.id, blob]));
    function occurrence(state) {
      let total = 0;
      for (const file of upFiles(state)) {
        total += file.size;
        if (Object.hasOwn(file, 'blob_ref')) {
          const blob = blobs.get(file.blob_ref.blob_id);
          modeled(blob !== undefined && blob.length === file.size && blob.hash === file.blob_ref.sha256);
          retained.add(blob.id);
        }
      }
      return total;
    }
    logical += occurrence(candidate.state);
    for (const event of candidate.events) {
      logical += occurrence(JSON.parse(event.before_state_json));
      logical += occurrence(JSON.parse(event.after_state_json));
    }
    let tokenPayload = 0;
    for (const snapshot of candidate.up.snapshots) {
      logical += 2 * occurrence(JSON.parse(snapshot.record.reference_state_json));
      tokenPayload += snapshot.token.length;
    }
    let holds = 0, heldEvents = 0, heldMetadata = 0;
    const staging = active(candidate);
    modeled(staging.length <= UP.active);
    const parents = new Set();
    for (const session of candidate.up.sessions) {
      heldEvents += Number(session.credits.terminal) + Number(session.credits.clock) + Number(session.credits.retire);
      heldMetadata += session.credits.terminal ? UP.terminalCredit : 0;
      heldMetadata += session.credits.retire ? UP.maintenanceCredit : 0;
      if (session.mode === 'active') {
        modeled(!parents.has(session.parent)); parents.add(session.parent);
        retained.add(session.blobId);
        holds += session.total - session.prefix;
        logical += session.total;
      } else if (session.mode === 'final_receipt') {
        retained.add(session.blobId);
        logical += session.final.end - session.final.start + 1;
      }
    }
    modeled(candidate.state.attachments.length + staging.length <= LIMITS.attachments);
    for (const message of candidate.state.messages) {
      const count = candidate.state.attachments.filter(item => item.message_id === message.id).length;
      modeled(count + Number(parents.has(message.id)) <= LIMITS.attachmentsPerMessage);
    }
    const retainedBlobs = candidate.up.blobs.filter(blob => retained.has(blob.id));
    const payload = retainedBlobs.reduce((sum, blob) => sum + blob.chunks.reduce((n, bytes) => n + bytes.length, 0), tokenPayload) + holds;
    modeled(payload <= UP.payload && logical <= UP.logical);
    candidate.up = { ...candidate.up, blobs: retainedBlobs };
    const metadata = upJsonBytes(upMetadata(candidate)) + heldMetadata;
    const historyBytes = candidate.up.historyBytes + heldEvents * UP.eventCredit;
    modeled(metadata <= UP.metadata && candidate.up.events.length + heldEvents <= UP.events && historyBytes <= UP.history);
    modeled(candidate.up.snapshotBytes <= UP.snapshotBytes && candidate.up.snapshots.length <= UP.snapshots);
    modeled(candidate.up.sessionCount <= UP.sessions && candidate.up.connectionIds.length <= UP.connections);
    candidate.up = { ...candidate.up, ledgers: { payload_bytes: payload, logical_bytes: logical,
      unfilled_hold_bytes: holds, token_payload_bytes: tokenPayload, metadata_bytes: metadata,
      held_event_slots: heldEvents, upload_event_slots: candidate.up.events.length,
      upload_history_bytes: historyBytes, snapshot_lifetime_bytes: candidate.up.snapshotBytes,
      connection_issuances: candidate.up.connectionIds.length, session_issuances: candidate.up.sessionCount } };
    return candidate;
  }

  function nextRoot(base, upload = true) {
    return { ...base, generation: upIncrement(base.generation),
      uploadRevision: upload ? upIncrement(base.uploadRevision) : base.uploadRevision,
      up: { ...base.up } };
  }

  function addEvent(candidate, kind, ordinal = 0, prefix = 0) {
    const event = { ordinal: upIncrement((candidate.up.historyOffset ?? 0) + candidate.up.events.length), kind,
      generation: candidate.generation, mail_revision: candidate.revision,
      upload_revision: candidate.uploadRevision, clock_revision: candidate.clockRevision,
      epoch: candidate.epoch, session_ordinal: ordinal, upload_now: candidate.up.now, prefix };
    const bytes = upJsonBytes(event);
    modeled(bytes <= UP.eventCredit);
    candidate.up.events = [...candidate.up.events, event];
    candidate.up.historyBytes += bytes;
  }

  // Gate only observes trusted private records and a native signal. Serialization,
  // response construction, allocation and admission have already completed.
  function publish(base, candidate, signal, connection, session) {
    modeled(getRoot() === base);
    if (signal !== undefined) modeled(!signalAborted.call(signal));
    if (connection !== undefined) {
      const current = base.up.connections[connection.slot];
      modeled(current === connection && !current.closed && current.epoch === base.epoch && authorized(current.execution));
      modeled(grants.has('Mail.ReadWrite'));
    }
    if (session !== undefined) modeled(base.up.now < session.expiry);
    setRoot(candidate);
  }

  function mailLocks(base, state) {
    for (const session of active(base)) {
      const oldMessage = base.state.messages.find(item => item.id === session.parent);
      const newMessage = state.messages.find(item => item.id === session.parent);
      modeled(JSON.stringify(oldMessage) === JSON.stringify(newMessage));
      modeled(JSON.stringify(ownedAttachments(base.state, session.parent)) === JSON.stringify(ownedAttachments(state, session.parent)));
      const affected = value => value.submissions.filter(item => item.stored_message_id === session.parent
        || item.source_message_id === session.parent || item.draft_message_id === session.parent);
      modeled(JSON.stringify(affected(base.state)) === JSON.stringify(affected(state)));
    }
  }

  function commitMail(candidate, signal) {
    const base = getRoot();
    modeled(candidate.generation === base.generation + 1 && candidate.revision === base.revision + 1);
    mailLocks(base, candidate.state);
    admit(candidate);
    publish(base, candidate, signal);
  }

  function outcome(operation, response, context) {
    const decoded = decodeUploadResponse(operation, response, context);
    modeled(decoded.ok);
    const result = Object.freeze({});
    uploadOutcomes.set(result, Object.freeze(decoded.value));
    return result;
  }

  function progress(session) {
    return { status: 200, headers: [{ name: 'content-type', value: 'application/json' }],
      body: encoder.encode(JSON.stringify({ expirationDateTime: upTime(session.expiry), nextExpectedRanges: [String(session.prefix)] })) };
  }

  function completionResponse(session) {
    return { status: 201, headers: [{ name: 'location', value: session.final.location },
      { name: 'content-length', value: '0' }], body: new Uint8Array(0) };
  }

  function cancelResponse() { return { status: 204, headers: [], body: new Uint8Array(0) }; }

  function call(slot, operation, args, context) {
    try {
      record(context, ['signal']);
      modeled(context.signal !== undefined && !isProxy(context.signal));
      modeled(!signalAborted.call(context.signal));
      const signal = context.signal;
      const base = getRoot();
      const connection = base.up.connections[slot];
      modeled(connection !== undefined && !connection.closed && connection.epoch === base.epoch
        && authorized(connection.execution) && grants.has('Mail.ReadWrite'));
      modeled(operation === CREATE_UPLOAD || operation === CHUNK_UPLOAD || operation === CANCEL_UPLOAD);
      let session;
      if (operation !== CREATE_UPLOAD) {
        // Validate descriptors before reading a handle. The codec validates the
        // complete shape and canonical bytes before dispatch below.
        record(args, operation === CHUNK_UPLOAD ? ['session_handle', 'start', 'end', 'total', 'content_base64'] : ['session_handle']);
        session = base.up.sessions.find(item => item.handle === args.session_handle);
        modeled(session !== undefined && session.connectionId === connection.id && session.epoch === base.epoch
          && base.up.now < session.expiry && (session.mode === 'active' || session.mode === 'final_receipt' || session.mode === 'cancel_receipt'));
      }
      const encoded = encodeUploadRequest(operation, args, session ? { cap_url: session.capUrl } : null);
      modeled(encoded.ok);
      const request = encoded.value;
      let candidate, result;
      if (operation === CREATE_UPLOAD) {
        const item = JSON.parse(utf8.decode(request.body)).AttachmentItem;
        const parentId = decodeURIComponent(request.target.slice('/v1.0/me/messages/'.length, -'/attachments/createUploadSession'.length));
        const parent = base.state.messages.find(message => message.id === parentId);
        modeled(parent !== undefined && parent.isDraft && parent.parentFolderId !== base.state.recoverable_items_deletions_folder_id);
        modeled(!base.state.submissions.some(value => value.stage === 'accepted' && value.stored_message_id === parentId));
        modeled(active(base).length < UP.active && !active(base).some(value => value.parent === parentId) && base.up.sessionCount < UP.sessions);
        const expiry = base.up.now + UP.lifetime;
        upTime(expiry);
        const nonce = upId('');
        modeled(!base.up.sessions.some(value => value.nonce === nonce));
        const handle = 'uh_' + nonce, blobId = 'blob_' + nonce;
        const capUrl = 'https://upload.officetown.invalid/u/' + instance + '/' + nonce;
        const created = { ordinal: base.up.sessionCount + 1, nonce, handle, capUrl, connectionId: connection.id,
          epoch: base.epoch, parent: parentId, total: item.size, item, created: base.up.now, expiry,
          mode: 'active', blobId, prefix: 0, partitions: 0, final: null,
          credits: { terminal: true, clock: true, retire: true } };
        candidate = nextRoot(base);
        candidate.up.sessionCount += 1;
        candidate.up.sessions = [...base.up.sessions, created];
        candidate.up.blobs = [...base.up.blobs, { id: blobId, length: item.size, hash: null, chunks: [], ranges: [] }];
        addEvent(candidate, 'create', created.ordinal);
        result = outcome(operation, { status: 201, headers: [{ name: 'content-type', value: 'application/json' }],
          body: encoder.encode(JSON.stringify({ uploadUrl: capUrl, expirationDateTime: upTime(expiry), nextExpectedRanges: ['0'] })) },
        { cap_url: capUrl, session_handle: handle });
      } else if (operation === CANCEL_UPLOAD) {
        modeled(session.mode === 'active' || session.mode === 'cancel_receipt');
        result = outcome(operation, cancelResponse(), null);
        if (session.mode === 'cancel_receipt') return result;
        candidate = nextRoot(base);
        const updated = { ...session, mode: 'cancel_receipt', prefix: 0, partitions: 0,
          credits: { ...session.credits, terminal: false } };
        candidate.up.sessions = base.up.sessions.map(value => value === session ? updated : value);
        addEvent(candidate, 'cancel', session.ordinal);
      } else {
        const range = /^bytes (\d+)-(\d+)\/(\d+)$/u.exec(request.headers[2].value);
        modeled(range !== null);
        const start = Number(range[1]), end = Number(range[2]), total = Number(range[3]);
        modeled(total === session.total && session.mode !== 'cancel_receipt');
        const blob = base.up.blobs.find(value => value.id === session.blobId);
        modeled(blob !== undefined);
        const oldIndex = blob.ranges.findIndex(value => value.start === start && value.end === end);
        const responseContext = { total, completion_parent_id: session.parent };
        if (session.mode === 'final_receipt') {
          modeled(session.final.start === start && session.final.end === end && oldIndex >= 0
            && upSameBytes(blob.chunks[oldIndex], request.body));
          return outcome(operation, completionResponse(session), responseContext);
        }
        if (start < session.prefix) {
          modeled(oldIndex >= 0 && upSameBytes(blob.chunks[oldIndex], request.body));
          return outcome(operation, progress(session), responseContext);
        }
        modeled(start === session.prefix && session.partitions < UP.partitions);
        // Codec already returned an owned native copy. This private allocation
        // is never exposed; completion reuses it instead of duplicating bytes.
        const changedBlob = { ...blob, chunks: [...blob.chunks, request.body], ranges: [...blob.ranges, { start, end }] };
        let updated = { ...session, prefix: end + 1, partitions: session.partitions + 1 };
        candidate = nextRoot(base);
        candidate.up.blobs = base.up.blobs.map(value => value === blob ? changedBlob : value);
        if (end + 1 === total) {
          const hash = createHash('sha256');
          for (const bytes of changedBlob.chunks) hash.update(bytes);
          changedBlob.hash = hash.digest('hex');
          const nextState = JSON.parse(base.state_json);
          nextState.clock = timestamp(new Date(Date.parse(nextState.clock) + 1).toISOString());
          const attachmentId = PROFILE.attachmentIdPrefix + (base.revision + 1) + '.' + session.nonce;
          const encodeId = value => encodeURIComponent(value).replace(/[!'()*]/gu, char => '%' + char.charCodeAt(0).toString(16).toUpperCase());
          const location = 'https://outlook-synthetic.officetown.invalid/v1.0/me/messages/' + encodeId(session.parent) + '/attachments/' + encodeId(attachmentId);
          const file = { '@odata.type': '#microsoft.graph.fileAttachment', id: attachmentId, name: session.item.name,
            contentType: session.item.contentType, size: total, isInline: session.item.isInline,
            contentId: session.item.contentId, lastModifiedDateTime: nextState.clock,
            blob_ref: { blob_id: changedBlob.id, length: total, sha256: changedBlob.hash } };
          nextState.attachments.push({ message_id: session.parent, attachment: file });
          const message = nextState.messages.find(value => value.id === session.parent);
          modeled(message !== undefined && message.isDraft);
          message.hasAttachments = ownedAttachments(nextState, message.id).some(value => !value.isInline);
          message.lastModifiedDateTime = nextState.clock;
          message.changeKey = PROFILE.changeKeyPrefix + (base.revision + 1) + '.' + session.nonce;
          const mailCandidate = prepareCommit(nextState, 'mail.attachment.upload.complete', message.id, message.id);
          candidate = { ...mailCandidate, uploadRevision: candidate.uploadRevision, up: candidate.up };
          updated = { ...updated, mode: 'final_receipt',
            final: { start, end, attachment_id: attachmentId, location },
            credits: { ...session.credits, terminal: false } };
          result = outcome(operation, completionResponse(updated), responseContext);
          addEvent(candidate, 'complete', session.ordinal, total);
        } else {
          result = outcome(operation, progress(updated), responseContext);
          addEvent(candidate, 'chunk', session.ordinal, updated.prefix);
        }
        candidate.up.sessions = base.up.sessions.map(value => value === session ? updated : value);
      }
      admit(candidate);
      publish(base, candidate, signal, connection, session);
      return result;
    } catch {
      // No fallible work follows publication. Thus errors reaching this block
      // are a private precommit proof, not a user-provided effect assertion.
      const error = new EnvironmentIncompleteError();
      uploadPrecommitErrors.add(error);
      throw error;
    }
  }

  function claim(configuration) {
    modeled(authorized(configuration.binding)
      && sameBinding(configuration.mailbox_binding, mailbox, mailboxBindingKeys));
    const supplied = array(configuration.scopes, SCOPES.length);
    modeled(supplied.length === grants.size && new Set(supplied).size === grants.size && supplied.every(scope => grants.has(scope)));
    const base = getRoot();
    const restored = base.up.connections.find(value => reconnect.has(value.slot)
      && sameBinding(value.execution, configuration.binding));
    if (!restored) modeled(base.up.connectionIds.length < UP.connections);
    const id = restored?.id ?? upId('conn_');
    if (!restored) modeled(!base.up.connectionIds.includes(id));
    const slot = restored?.slot ?? base.up.connections.length;
    const authority = restored ?? { slot, id, epoch: base.epoch, closed: false, execution: binding(configuration.binding) };
    const owner = Object.freeze({
      call: (operation, args, context) => call(slot, operation, args, context),
      enter() {
        modeled(!getRoot().up.connections[slot].closed && authorized(getRoot().up.connections[slot].execution));
        const ticket = Object.freeze({});
        uploadTickets.set(ticket, { owner, consumed: false });
        inFlight += 1;
        return ticket;
      },
      leave(ticket) {
        const entry = uploadTickets.get(ticket);
        modeled(entry !== undefined && entry.owner === owner && !entry.consumed);
        entry.consumed = true;
        inFlight -= 1;
      },
      close() {
        const before = getRoot();
        const connection = before.up.connections[slot];
        if (connection.closed) return;
        const after = nextRoot(before, false);
        after.up.connections = before.up.connections.map(value => value === connection ? { ...value, closed: true } : value);
        admit(after);
        publish(before, after);
      },
    });
    if (restored) { reconnect.delete(slot); return owner; }
    const candidate = nextRoot(base, false);
    candidate.up.connections = [...base.up.connections, authority];
    candidate.up.connectionIds = [...base.up.connectionIds, id];
    admit(candidate);
    publish(base, candidate);
    return owner;
  }

  function issuedSnapshot(snapshot) {
    try {
      // Copy native storage without enumerating millions of indexed descriptors.
      // Shadow properties never participate in token authority or byte access.
      modeled(!isProxy(snapshot) && isUint8Array(snapshot)
        && Object.getPrototypeOf(snapshot) === Uint8Array.prototype
        && !isSharedArrayBuffer(bufferOf.call(snapshot)));
      const length = byteLengthOf.call(snapshot);
      modeled(length > 0 && length <= UP.snapshotBytes);
      const bytes = new Uint8Array(length);
      Uint8Array.prototype.set.call(bytes, snapshot);
      const text = utf8.decode(bytes);
      const token = JSON.parse(text);
      record(token, ['snapshot_id', 'profile_id', 'profile_version', 'instance_id', 'binding', 'mailbox_binding',
        'issued_mail_revision', 'mail_clock', 'state_json', 'state_sha256', 'blob_manifest']);
      const issued = getRoot().up.snapshots.find(value => value.record.snapshot_id === token.snapshot_id);
      modeled(issued !== undefined && upSameBytes(bytes, issued.token) && JSON.stringify(token) === text);
      return issued;
    } catch { throw new OutlookStateHostError('INVALID_SNAPSHOT'); }
  }

  function snapshotToken(base) {
    const snapshotId = upId('snap_');
    modeled(!base.up.snapshots.some(value => value.record.snapshot_id === snapshotId));
    const files = upFiles(base.state);
    const ids = new Set(files.filter(file => Object.hasOwn(file, 'blob_ref')).map(file => file.blob_ref.blob_id));
    const manifest = base.up.blobs.filter(blob => ids.has(blob.id)).map(blob => ({ blob_id: blob.id, length: blob.length, sha256: blob.hash }));
    const skeleton = { snapshot_id: snapshotId, profile_id: PROFILE.id, profile_version: PROFILE.version,
      instance_id: instance, binding: { ...execution }, mailbox_binding: { ...mailbox },
      issued_mail_revision: base.revision, mail_clock: base.state.clock, state_json: '',
      state_sha256: '0'.repeat(64), blob_manifest: manifest };
    // Measure escaped token state before creating any expanded large base64.
    let escapedStateBytes = Buffer.byteLength(JSON.stringify(base.state_json), 'utf8') - 2;
    for (const file of files) {
      if (!Object.hasOwn(file, 'blob_ref')) continue;
      const oldField = ',"blob_ref":' + JSON.stringify(file.blob_ref);
      const newFieldEscapedBytes = Buffer.byteLength(JSON.stringify(',"contentBytes":""'), 'utf8') - 2 + 4 * Math.ceil(file.size / 3);
      escapedStateBytes += newFieldEscapedBytes - (Buffer.byteLength(JSON.stringify(oldField), 'utf8') - 2);
    }
    const tokenBytes = upJsonBytes(skeleton) + escapedStateBytes;
    const privateRecord = { snapshot_id: snapshotId, instance_id: instance, issued_generation: base.generation,
      issued_mail_revision: base.revision, mail_clock: base.state.clock,
      reference_state_json: base.state_json, reference_state_sha256: base.state_sha256,
      blob_manifest: manifest, token_bytes: tokenBytes, token_sha256: '0'.repeat(64) };
    const recordBytes = upJsonBytes(privateRecord);
    modeled(base.up.snapshots.length < UP.snapshots && base.up.snapshotBytes + tokenBytes + recordBytes <= UP.snapshotBytes);
    modeled(base.up.ledgers.payload_bytes + tokenBytes <= UP.payload);
    const fileLogical = files.reduce((sum, file) => sum + file.size, 0);
    modeled(base.up.ledgers.logical_bytes + 2 * fileLogical <= UP.logical);
    const fullState = JSON.parse(base.state_json);
    for (const file of upFiles(fullState)) {
      if (!Object.hasOwn(file, 'blob_ref')) continue;
      const blob = base.up.blobs.find(value => value.id === file.blob_ref.blob_id);
      const bytes = new Uint8Array(blob.length);
      let offset = 0;
      for (const chunk of blob.chunks) { bytes.set(chunk, offset); offset += chunk.length; }
      delete file.blob_ref;
      file.contentBytes = Buffer.from(bytes).toString('base64');
    }
    const fullJson = JSON.stringify(fullState);
    const token = encoder.encode(JSON.stringify({ ...skeleton, state_json: fullJson, state_sha256: sha256(fullJson) }));
    modeled(token.length === tokenBytes);
    privateRecord.token_sha256 = sha256(token);
    return { token, record: privateRecord, recordBytes };
  }

  const host = Object.freeze({
    uploadState(args) {
      hostArguments(args);
      const root = getRoot();
      return { profile_id: PROFILE.id, profile_version: PROFILE.version, tuple: upTuple(root), expected: upTuple(root),
        upload_now: root.up.now, ledgers: { ...root.up.ledgers },
        sessions: root.up.sessions.map(value => ({ ordinal: value.ordinal, mode: value.mode, parent: value.parent,
          total: value.total, prefix: value.prefix, partitions: value.partitions, expiry: value.expiry,
          credits: { ...value.credits } })), events: structuredClone(root.up.events),
        connections: root.up.connections.map(value => ({ slot: value.slot, epoch: value.epoch, closed: value.closed })) };
    },
    readBlobRange(args) {
      hostArguments(args, ['expected', 'blob_id', 'start', 'length']); requireExpected(args.expected);
      try {
        upUInt(args.start); upUInt(args.length);
        modeled(args.length > 0 && args.length <= UP.chunk);
        const root = getRoot(), blob = root.up.blobs.find(value => value.id === args.blob_id);
        modeled(blob !== undefined && args.start + args.length <= blob.chunks.reduce((sum, bytes) => sum + bytes.length, 0));
        const result = new Uint8Array(args.length);
        let copied = 0;
        for (let index = 0; index < blob.ranges.length; index += 1) {
          const range = blob.ranges[index];
          const start = Math.max(args.start, range.start), end = Math.min(args.start + args.length, range.end + 1);
          if (start < end) { result.set(blob.chunks[index].subarray(start - range.start, end - range.start), start - args.start); copied += end - start; }
        }
        modeled(copied === args.length && getRoot() === root);
        return result;
      } catch { throw new OutlookStateHostError('INVALID_CONFIGURATION'); }
    },
    advanceUploadClock(args) {
      hostArguments(args, ['expected', 'upload_now']); requireExpected(args.expected);
      try {
        upTime(args.upload_now);
        const base = getRoot(); modeled(args.upload_now > base.up.now);
        const candidate = nextRoot(base);
        candidate.clockRevision = upIncrement(base.clockRevision); candidate.up.now = args.upload_now;
        const eligible = base.up.sessions.filter(value => value.credits.clock && value.expiry <= args.upload_now)
          .sort((left, right) => left.expiry - right.expiry || left.ordinal - right.ordinal);
        // One clock transition consumes at most one eligible credit. Other
        // eligible credits are released by their terminal/retirement cleanup.
        if (eligible.length) candidate.up.sessions = base.up.sessions.map(value => value === eligible[0]
          ? { ...value, credits: { ...value.credits, clock: false } } : value);
        addEvent(candidate, 'clock', eligible[0]?.ordinal ?? 0);
        admit(candidate); const result = { ...readback(candidate), upload_now: candidate.up.now };
        publish(base, candidate); return result;
      } catch { throw new OutlookStateHostError('CAPACITY'); }
    },
    maintainUploads(args) {
      hostArguments(args, ['expected']); requireExpected(args.expected);
      const base = getRoot();
      const eligible = base.up.sessions.filter(value => value.mode !== 'retired' && value.mode !== 'expired' && value.expiry <= base.up.now);
      if (!eligible.length) return { ...readback(base), reclaimed: 0 };
      try {
        const candidate = nextRoot(base);
        const ordinals = new Set(eligible.map(value => value.ordinal));
        candidate.up.sessions = base.up.sessions.map(value => ordinals.has(value.ordinal)
          ? { ...value, mode: value.mode === 'active' ? 'expired' : 'retired', prefix: 0, partitions: 0, final: null,
            item: null, credits: { terminal: false, clock: false, retire: false } } : value);
        for (const session of eligible) addEvent(candidate, session.mode === 'active' ? 'expire' : 'retire', session.ordinal);
        admit(candidate); const result = { ...readback(candidate), reclaimed: eligible.length };
        publish(base, candidate); return result;
      } catch { throw new OutlookStateHostError('CAPACITY'); }
    },
    snapshot(args) {
      hostArguments(args, ['expected']); requireExpected(args.expected);
      try {
        const base = getRoot(); modeled(active(base).length === 0);
        const issued = snapshotToken(base), candidate = nextRoot(base, false);
        candidate.up.snapshots = [...base.up.snapshots, issued];
        candidate.up.snapshotBytes += issued.token.length + issued.recordBytes;
        admit(candidate); const result = new Uint8Array(issued.token);
        publish(base, candidate); return result;
      } catch { throw new OutlookStateHostError('CAPACITY'); }
    },
    readSnapshot(args) {
      hostArguments(args, ['snapshot']);
      const issued = issuedSnapshot(args.snapshot), root = getRoot();
      return { ...getState({ ...root, state_json: issued.record.reference_state_json,
        state_sha256: issued.record.reference_state_sha256 }),
        issued_mail_revision: issued.record.issued_mail_revision,
        issued_generation: issued.record.issued_generation };
    },
    restore(args) {
      hostArguments(args, ['expected', 'snapshot']); requireExpected(args.expected);
      const issued = issuedSnapshot(args.snapshot);
      try {
        const base = getRoot(); modeled(active(base).length === 0 && inFlight === 0);
        const live = base.up.connections.filter(value => !value.closed);
        modeled(base.up.connectionIds.length + live.length <= UP.connections);
        const ids = new Set(base.up.connectionIds), replacements = new Map();
        for (const connection of live) {
          const id = upId('conn_'); modeled(!ids.has(id)); ids.add(id);
          replacements.set(connection.slot, { ...connection, id, epoch: upIncrement(base.epoch) });
        }
        const candidate = prepareCommit(JSON.parse(issued.record.reference_state_json), 'host.restore');
        candidate.epoch = upIncrement(base.epoch); candidate.uploadRevision = upIncrement(base.uploadRevision);
        candidate.up = { ...base.up,
          connections: base.up.connections.map(value => replacements.get(value.slot) ?? value), connectionIds: [...ids],
          sessions: base.up.sessions.map(value => ({ ...value, mode: 'retired', prefix: 0, partitions: 0, final: null,
            item: null, credits: { terminal: false, clock: false, retire: false } })) };
        addEvent(candidate, 'restore'); admit(candidate); const result = readback(candidate);
        publish(base, candidate); return result;
      } catch { throw new OutlookStateHostError('CAPACITY'); }
    },
  });

  // Initial accounting validates the real selected limits, never test overrides.
  const initial = getRoot();
  setRoot(admit({ ...initial, up: { ...initial.up, authority: {
    instance_id: instance, binding: { ...execution }, mailbox_binding: { ...mailbox },
    profile_id: PROFILE.id, profile_version: PROFILE.version, scopes: [...grants],
  } } }));
  return { host, commitMail, requireExpected,
    compact() {
      const base = getRoot();
      return admit({ ...base, events: [], history_bytes: 0,
        up: { ...base.up, events: [], historyBytes: 0,
          historyOffset: upUInt((base.up.historyOffset ?? 0) + base.up.events.length) } });
    },
    restoreActive(candidate) {
      modeled(inFlight === 0 && getRoot().generation === 0
        && candidate.up.authority.instance_id === instance
        && sameBinding(candidate.up.authority.binding, execution)
        && sameBinding(candidate.up.authority.mailbox_binding, mailbox, mailboxBindingKeys));
      for (const [slot, connection] of candidate.up.connections.entries()) {
        modeled(connection.slot === slot && candidate.up.connectionIds.includes(connection.id));
        if (!connection.closed) { modeled(authorized(connection.execution) && connection.epoch === candidate.epoch); reconnect.add(slot); }
      }
      setRoot(admit(candidate));
    },
    bindTransport(transport) {
      const owner = Object.freeze({});
      uploadOwners.set(owner, { transport, claim });
      return owner;
    } };
}
