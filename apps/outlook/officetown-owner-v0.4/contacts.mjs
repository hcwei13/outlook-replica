import { EnvironmentIncompleteError } from '../adapter/core.mjs';
import {
  ordinaryRecord, denseArray, scalarString, copyNativeBytes, validateNativeSignal, checkAbort,
} from '../cc-common-v0.1/data.mjs';
import { parseStrictJson } from '../cc-common-v0.1/json.mjs';
import { jsonBytes, jsonResponse, emptyResponse, preflightSuccess } from '../cc-common-v0.1/wire.mjs';
import { PROFILE, LIMITS, BINDING_FIELDS, WRITABLE_FIELDS, CONTACT_FIELDS } from '../contacts-patch-v0.1/profile.mjs';

const collection = '/v1.0/me/contacts';
// An absolute end assertion also rejects a final line terminator.
const idPattern = /^[A-Za-z0-9._~-]{1,128}(?![\s\S])/;
const seedIdPattern = /^seed-[A-Za-z0-9._~-]{1,96}(?![\s\S])/;
const operations = new Map([
  ['contact.list', { method: 'GET', item: false, read: true }],
  ['contact.get', { method: 'GET', item: true, read: true }],
  ['contact.create', { method: 'POST', item: false, read: false }],
  ['contact.update', { method: 'PATCH', item: true, read: false }],
  ['contact.delete', { method: 'DELETE', item: true, read: false }],
]);

function requireModeled(condition) {
  if (!condition) throw new TypeError();
}

// Every public boundary intentionally discards private diagnostics and causes.
function boundary(action) {
  return (...args) => {
    try { return action(...args); }
    catch { throw new EnvironmentIncompleteError(); }
  };
}

function bindingValue(value) {
  requireModeled(ordinaryRecord(value, { required: BINDING_FIELDS }));
  const result = {};
  for (const key of BINDING_FIELDS) {
    requireModeled(scalarString(value[key], { min: 1, max: 256 }));
    result[key] = value[key];
  }
  return result;
}

function emailValues(value) {
  requireModeled(denseArray(value, 3));
  return value.map(email => {
    requireModeled(ordinaryRecord(email, { required: ['name', 'address'] }));
    requireModeled(scalarString(email.name, { max: 256 })
      && scalarString(email.address, { min: 1, max: 512 }));
    return { name: email.name, address: email.address };
  });
}

function writableValues(value, previous) {
  const patch = previous !== undefined;
  requireModeled(ordinaryRecord(value, {
    required: patch ? [] : ['displayName'],
    optional: patch ? WRITABLE_FIELDS : WRITABLE_FIELDS.filter(key => key !== 'displayName'),
  }));
  requireModeled(!patch || Object.keys(value).length > 0);
  const result = {};
  for (const key of WRITABLE_FIELDS) {
    const supplied = Object.hasOwn(value, key);
    const field = supplied ? value[key] : previous?.[key] ?? (key === 'emailAddresses' ? [] : '');
    if (key === 'emailAddresses') result[key] = emailValues(field);
    else {
      const max = key === 'personalNotes' ? 4096 : key === 'mobilePhone' ? 128 : 256;
      requireModeled(scalarString(field, { min: key === 'displayName' ? 1 : 0, max }));
      result[key] = field;
    }
  }
  return result;
}

function contactValue(value, folder, freshSeed = false) {
  requireModeled(ordinaryRecord(value, { required: CONTACT_FIELDS }));
  requireModeled(typeof value.id === 'string'
    && (freshSeed ? seedIdPattern : idPattern).test(value.id)
    && value.parentFolderId === folder);
  const writable = {};
  for (const key of WRITABLE_FIELDS) writable[key] = value[key];
  const result = { id: value.id, parentFolderId: folder, ...writableValues(writable) };
  requireModeled(jsonBytes(result).byteLength <= LIMITS.contactBytes);
  return result;
}

function stateValue(value, folder, freshSeed = false) {
  requireModeled(ordinaryRecord(value, { required: ['contacts'] })
    && denseArray(value.contacts, LIMITS.contacts));
  const contacts = value.contacts.map(contact => contactValue(contact, folder, freshSeed));
  requireModeled(new Set(contacts.map(contact => contact.id)).size === contacts.length);
  contacts.sort((left, right) => left.id < right.id ? -1 : left.id > right.id ? 1 : 0);
  const state = { contacts };
  requireModeled(jsonBytes(state).byteLength <= LIMITS.stateBytes);
  // A state is admissible only when every reachable GET and the complete list
  // fit the exact doubled adapter envelope with the worst-case MCP request ID.
  preflightSuccess(jsonResponse(200, { value: contacts }));
  for (const contact of contacts) preflightSuccess(jsonResponse(200, contact));
  return state;
}

export const createOutlookContactsBackend = boundary(configuration => {
  requireModeled(ordinaryRecord(configuration, { required: ['seed'] }));
  const seed = configuration.seed;
  requireModeled(ordinaryRecord(seed, {
    required: ['binding', 'default_contacts_folder_id', 'contacts'],
  }));
  const fixedBinding = Object.freeze(bindingValue(seed.binding));
  const folder = seed.default_contacts_folder_id;
  requireModeled(typeof folder === 'string' && idPattern.test(folder));
  let current = {
    state: stateValue({ contacts: seed.contacts }, folder, true),
    revision: 0, next_id: 1, history: [],
  };
  let snapshots = { records: new Map(), bytes: 0 };

  function checkBinding(value) {
    const binding = bindingValue(value);
    requireModeled(BINDING_FIELDS.every(key => binding[key] === fixedBinding[key]));
  }

  function view(source = current) {
    return {
      profile_id: PROFILE.id, profile_version: PROFILE.version, binding: { ...fixedBinding },
      default_contacts_folder_id: folder, state: structuredClone(source.state),
      revision: source.revision, next_id: source.next_id, history: structuredClone(source.history),
    };
  }

  function prepareCommit(state, operation, nextId = current.next_id) {
    requireModeled(current.revision < Number.MAX_SAFE_INTEGER && current.history.length < LIMITS.history);
    requireModeled(Number.isSafeInteger(nextId) && nextId >= 1 && nextId <= LIMITS.lastId + 1);
    const after = stateValue(state, folder);
    const revision = current.revision + 1;
    const history = [...current.history, {
      revision, operation, before: structuredClone(current.state), after: structuredClone(after),
    }];
    requireModeled(jsonBytes(history).byteLength <= LIMITS.historyBytes);
    return { state: after, revision, next_id: nextId, history };
  }

  const transport = boundary((request, context) => {
    requireModeled(ordinaryRecord(context, { required: ['binding', 'grants'], optional: ['signal'] }));
    checkBinding(context.binding);
    requireModeled(denseArray(context.grants, 64)
      && context.grants.every(grant => scalarString(grant, { max: 256 })));
    const grants = context.grants.slice();
    const signal = validateNativeSignal(context.signal);
    checkAbort(signal);
    requireModeled(ordinaryRecord(request, { required: ['operationId', 'method', 'target', 'headers', 'body'] }));
    const operation = operations.get(request.operationId);
    requireModeled(operation && request.method === operation.method);
    requireModeled(grants.includes('Contacts.ReadWrite') || (operation.read && grants.includes('Contacts.Read')));
    requireModeled(typeof request.target === 'string');
    let targetId = null;
    if (operation.item) {
      requireModeled(request.target.startsWith(`${collection}/`));
      targetId = request.target.slice(collection.length + 1);
      requireModeled(idPattern.test(targetId));
    } else requireModeled(request.target === collection);

    const writeBody = operation.method === 'POST' || operation.method === 'PATCH';
    requireModeled(denseArray(request.headers, writeBody ? 1 : 0));
    if (writeBody) {
      requireModeled(request.headers.length === 1
        && ordinaryRecord(request.headers[0], { required: ['name', 'value'] })
        && request.headers[0].name === 'Content-Type'
        && request.headers[0].value === 'application/json');
    }
    const bytes = copyNativeBytes(request.body, { maxBytes: LIMITS.requestBytes, allowNull: !writeBody });
    if (!writeBody) requireModeled(bytes.byteLength === 0);
    const existing = targetId === null ? undefined : current.state.contacts.find(contact => contact.id === targetId);
    if (operation.item) requireModeled(existing !== undefined);

    if (operation.read) {
      const result = jsonResponse(200, operation.item ? existing : { value: current.state.contacts });
      preflightSuccess(result);
      checkAbort(signal);
      return result;
    }

    let contacts;
    let nextId = current.next_id;
    let result;
    if (request.operationId === 'contact.delete') {
      contacts = current.state.contacts.filter(contact => contact.id !== targetId);
      result = emptyResponse(204);
    } else {
      const input = parseStrictJson(bytes, { maxBytes: LIMITS.requestBytes, maxDepth: LIMITS.jsonDepth });
      const writable = writableValues(input, existing);
      if (request.operationId === 'contact.create') {
        requireModeled(nextId <= LIMITS.lastId);
        const contact = { id: `cc-c1-${String(nextId).padStart(12, '0')}`, parentFolderId: folder, ...writable };
        nextId += 1;
        contacts = [...current.state.contacts, contact];
        result = jsonResponse(201, contact);
      } else {
        const contact = { id: targetId, parentFolderId: folder, ...writable };
        contacts = current.state.contacts.map(value => value.id === targetId ? contact : value);
        result = jsonResponse(200, contact);
      }
    }
    const candidate = prepareCommit({ contacts }, request.operationId, nextId);
    preflightSuccess(result);
    checkAbort(signal);
    current = candidate; // One synchronous publication; rejected work consumes no counter/history.
    return result;
  });

  function hostArguments(args, required = [], optional = []) {
    requireModeled(ordinaryRecord(args, { required: ['binding', ...required], optional }));
    checkBinding(args.binding);
  }

  function recognized(handle) {
    requireModeled(snapshots.records.has(handle));
    return snapshots.records.get(handle);
  }

  const host = Object.freeze({
    exportActive() { return structuredClone({ ...current, history: [] }); },
    exportHistory() { return structuredClone(current.history); },
    acceptHistory() { current = { ...current, history: [] }; },
    restoreActive(saved) {
      requireModeled(current.revision === 0 && snapshots.records.size === 0
        && Number.isSafeInteger(saved.revision) && saved.revision >= 0
        && Number.isSafeInteger(saved.next_id) && saved.next_id >= 1 && saved.next_id <= LIMITS.lastId + 1
        && Array.isArray(saved.history) && saved.history.length === 0);
      current = { ...structuredClone(saved), state: stateValue(saved.state, folder) };
    },
    readback: boundary(args => {
      hostArguments(args);
      return view();
    }),
    snapshot: boundary(args => {
      hostArguments(args);
      const state = structuredClone(current.state);
      const bytes = snapshots.bytes + jsonBytes(state).byteLength;
      requireModeled(snapshots.records.size < LIMITS.snapshots && bytes <= LIMITS.snapshotBytes);
      const handle = Object.freeze(Object.create(null));
      const records = new Map(snapshots.records);
      records.set(handle, { state, revision: current.revision });
      snapshots = { records, bytes };
      return handle;
    }),
    readSnapshot: boundary(args => {
      hostArguments(args, ['snapshot']);
      return structuredClone(recognized(args.snapshot).state);
    }),
    restore: boundary(args => {
      hostArguments(args, ['snapshot', 'expected_revision'], ['signal']);
      const signal = validateNativeSignal(args.signal);
      checkAbort(signal);
      const saved = recognized(args.snapshot);
      requireModeled(Number.isSafeInteger(args.expected_revision) && args.expected_revision >= 0
        && args.expected_revision === current.revision);
      const candidate = prepareCommit(saved.state, 'host.restore');
      const result = view(candidate);
      checkAbort(signal);
      current = candidate;
      return result;
    }),
  });
  return Object.freeze({ transport, host });
});
