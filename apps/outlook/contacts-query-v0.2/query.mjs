import { EnvironmentIncompleteError } from '../adapter/core.mjs';
import { denseArray, fields, scalarString, signalAborted } from '../adapter-v0.2/data.mjs';
import { jsonResponse, preflightSuccess } from '../cc-common-v0.1/wire.mjs';
import { COLLECTION, CONTACT_FIELDS, FILTER_FIELDS, FILTER_OPERATORS, LIMITS, ORDERS, QUERY_KEYS } from './profile.mjs';

const requestKeys = ['operationId', 'method', 'target', 'headers', 'body'];
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

function requireQuery(condition) {
  if (!condition) throw new TypeError('Invalid contact query.');
}

function encodeComponent(value) {
  return encodeURIComponent(value).replace(/[!'()*]/gu,
    character => `%${character.charCodeAt(0).toString(16).toUpperCase()}`);
}

function filterExpression(filter) {
  const literal = filter.value.replaceAll("'", "''");
  if (filter.op === 'eq') return `${filter.field} eq '${literal}'`;
  return `startswith(${filter.field},'${literal}')`;
}

// Shared structured validation also validates the detached result of parsing.
export function compileContactQuery(args) {
  requireQuery(fields(args, [], ['query']));
  const query = Object.hasOwn(args, 'query') ? args.query : {};
  requireQuery(fields(query, [], QUERY_KEYS));
  let select = CONTACT_FIELDS;
  if (Object.hasOwn(query, '$select')) {
    const selected = query.$select;
    requireQuery(denseArray(selected, CONTACT_FIELDS.length) && selected.length > 0);
    requireQuery(selected.every(field => CONTACT_FIELDS.includes(field))
      && new Set(selected).size === selected.length);
    select = CONTACT_FIELDS.filter(field => selected.includes(field));
  }
  let filter = null;
  if (Object.hasOwn(query, '$filter')) {
    const supplied = query.$filter;
    requireQuery(fields(supplied, ['field', 'op', 'value']));
    requireQuery(FILTER_FIELDS.includes(supplied.field) && FILTER_OPERATORS.includes(supplied.op)
      && scalarString(supplied.value, 0, LIMITS.filterScalars));
    filter = { field: supplied.field, op: supplied.op, value: supplied.value };
  }
  let orderby = 'id asc';
  if (Object.hasOwn(query, '$orderby')) {
    requireQuery(ORDERS.includes(query.$orderby));
    orderby = query.$orderby;
  }
  for (const key of ['$top', '$skip']) {
    if (Object.hasOwn(query, key)) {
      requireQuery(Number.isInteger(query[key]) && query[key] >= 0 && query[key] <= LIMITS.pageSize);
    }
  }
  const parameters = [];
  if (Object.hasOwn(query, '$select')) parameters.push(`$select=${select.join(',')}`);
  if (filter !== null) parameters.push(`$filter=${encodeComponent(filterExpression(filter))}`);
  if (Object.hasOwn(query, '$orderby')) parameters.push(`$orderby=${encodeComponent(orderby)}`);
  for (const key of ['$top', '$skip']) {
    if (Object.hasOwn(query, key)) parameters.push(`${key}=${query[key]}`);
  }
  const target = COLLECTION + (parameters.length ? `?${parameters.join('&')}` : '');
  requireQuery(target.length <= LIMITS.targetCharacters);
  return {
    target, select, filter, orderby,
    top: Object.hasOwn(query, '$top') ? query.$top : LIMITS.pageSize,
    skip: Object.hasOwn(query, '$skip') ? query.$skip : 0,
  };
}

function parseFilter(expression) {
  for (const field of FILTER_FIELDS) {
    for (const op of FILTER_OPERATORS) {
      let prefix;
      let suffix;
      if (op === 'eq') {
        prefix = `${field} eq '`;
        suffix = "'";
      } else {
        prefix = `startswith(${field},'`;
        suffix = "')";
      }
      if (!expression.startsWith(prefix) || !expression.endsWith(suffix)
          || expression.length < prefix.length + suffix.length) continue;
      const literal = expression.slice(prefix.length, -suffix.length);
      const characters = [];
      for (let index = 0; index < literal.length; index += 1) {
        const character = literal[index];
        if (character === "'") {
          requireQuery(literal[index + 1] === "'");
          index += 1;
        }
        characters.push(character);
      }
      return { field, op, value: characters.join('') };
    }
  }
  throw new TypeError('Invalid contact query.');
}

function parseTarget(target) {
  requireQuery(typeof target === 'string' && target.length <= LIMITS.targetCharacters
    && !/[^\x00-\x7f]/u.test(target));
  if (target === COLLECTION) return compileContactQuery({});
  requireQuery(target.startsWith(`${COLLECTION}?`));
  const query = Object.create(null);
  const parameters = target.slice(COLLECTION.length + 1).split('&');
  requireQuery(parameters.length > 0 && parameters.length <= QUERY_KEYS.length);
  for (const parameter of parameters) {
    const parts = parameter.split('=');
    requireQuery(parts.length === 2 && QUERY_KEYS.includes(parts[0]) && !Object.hasOwn(query, parts[0]));
    const [key, value] = parts;
    if (key === '$select') query[key] = value.split(',');
    else if (key === '$filter') query[key] = parseFilter(decodeURIComponent(value));
    else if (key === '$orderby') query[key] = decodeURIComponent(value);
    else query[key] = Number(value);
  }
  const compiled = compileContactQuery({ query });
  // Decode only filter/order once. Exact reconstruction rejects alternate
  // encodings, parameter order, whitespace, number spellings and extra syntax.
  requireQuery(compiled.target === target);
  return compiled;
}

function compareStrings(left, right) {
  if (left < right) return -1;
  if (left > right) return 1;
  return 0;
}

function compareContacts(left, right, orderby) {
  const byId = compareStrings(left.id, right.id);
  if (orderby === 'id asc') return byId;
  if (orderby === 'id desc') return -byId;
  let byName = compareStrings(left.displayName, right.displayName);
  if (orderby === 'displayName desc') byName = -byName;
  return byName || byId; // Name ties always use ascending ID, even for desc.
}

// Internal composition helper: transport is the trusted synchronous original
// complete-list transport, never an already paginated query or Host readback.
export function withContactQuery(transport) {
  return function queryTransport(request, context) {
    try {
      if (!fields(request, requestKeys) || request.operationId !== 'contact.list') {
        return transport(request, context);
      }
      const query = parseTarget(request.target);
      // Empty matches/top0 still require the original complete authorized read.
      const response = transport({ ...request, target: COLLECTION }, context);
      let contacts = JSON.parse(utf8.decode(response.body)).value;
      if (query.filter !== null) {
        const { field, op, value } = query.filter;
        contacts = contacts.filter(contact => {
          if (op === 'eq') return contact[field] === value;
          return contact[field].startsWith(value);
        });
      }
      contacts.sort((left, right) => compareContacts(left, right, query.orderby));
      const value = contacts.slice(query.skip, query.skip + query.top).map(contact => {
        const selected = {};
        for (const field of query.select) selected[field] = contact[field];
        return selected;
      });
      const result = preflightSuccess(jsonResponse(200, { value }));
      if (signalAborted(context.signal)) throw new TypeError();
      return result;
    } catch {
      throw new EnvironmentIncompleteError();
    }
  };
}
