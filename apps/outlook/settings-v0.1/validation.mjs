import { EnvironmentIncompleteError } from '../adapter/core.mjs';
import { copyBytes, denseArray, fields, scalarString } from '../adapter-v0.2/data.mjs';
import { BINDING_FIELDS, LIMITS, PROFILE, REPLY_FIELDS, SETTINGS_FIELDS, WEEKDAYS, WRITABLE_FIELDS } from './profile.mjs';

export function modeled(condition) {
  if (!condition) throw new EnvironmentIncompleteError();
}

function exactRecord(value, keys) {
  modeled(fields(value, keys));
  return value;
}

function enumeration(value, values) {
  modeled(typeof value === 'string' && values.includes(value));
  return value;
}

export function validateBinding(value) {
  exactRecord(value, BINDING_FIELDS);
  const copy = {};
  for (const key of BINDING_FIELDS) {
    modeled(scalarString(value[key], 1, LIMITS.bindingCodepoints));
    copy[key] = value[key];
  }
  return copy;
}

export function sameBinding(value, expected) {
  const checked = validateBinding(value);
  return BINDING_FIELDS.every(key => checked[key] === expected[key]);
}

function dateTimeZone(value) {
  exactRecord(value, ['dateTime', 'timeZone']);
  const { dateTime } = value;
  modeled(typeof dateTime === 'string' && dateTime.length === 19
    && /^20[0-9]{2}-(0[1-9]|1[0-2])-(0[1-9]|[12][0-9]|3[01])T([01][0-9]|2[0-3]):[0-5][0-9]:[0-5][0-9]$/u.test(dateTime));
  const year = Number(dateTime.slice(0, 4));
  const month = Number(dateTime.slice(5, 7));
  const day = Number(dateTime.slice(8, 10));
  const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  const days = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  modeled(day <= days[month - 1]);
  return { dateTime, timeZone: enumeration(value.timeZone, ['UTC']) };
}

function replies(value) {
  exactRecord(value, REPLY_FIELDS);
  modeled(scalarString(value.externalReplyMessage, 0, LIMITS.replyCodepoints)
    && scalarString(value.internalReplyMessage, 0, LIMITS.replyCodepoints));
  const result = {
    externalAudience: enumeration(value.externalAudience, ['none', 'contactsOnly', 'all']),
    externalReplyMessage: value.externalReplyMessage,
    internalReplyMessage: value.internalReplyMessage,
    scheduledEndDateTime: dateTimeZone(value.scheduledEndDateTime),
    scheduledStartDateTime: dateTimeZone(value.scheduledStartDateTime),
    status: enumeration(value.status, ['disabled', 'alwaysEnabled', 'scheduled']),
  };
  modeled(result.scheduledStartDateTime.dateTime < result.scheduledEndDateTime.dateTime);
  return result;
}

function language(value) {
  exactRecord(value, ['locale', 'displayName']);
  modeled((value.locale === 'en-US' && value.displayName === 'English (United States)')
    || (value.locale === 'en-GB' && value.displayName === 'English (United Kingdom)'));
  return { locale: value.locale, displayName: value.displayName };
}

function workingTime(value) {
  modeled(typeof value === 'string' && value.length === 16
    && /^([01][0-9]|2[0-3]):[0-5][0-9]:[0-5][0-9]\.0000000$/u.test(value));
  return value;
}

function workingHours(value) {
  exactRecord(value, ['daysOfWeek', 'startTime', 'endTime', 'timeZone']);
  modeled(denseArray(value.daysOfWeek, 7) && value.daysOfWeek.length > 0);
  const daysOfWeek = value.daysOfWeek.map(day => enumeration(day, WEEKDAYS));
  modeled(new Set(daysOfWeek).size === daysOfWeek.length);
  exactRecord(value.timeZone, ['name']);
  const result = { daysOfWeek, startTime: workingTime(value.startTime), endTime: workingTime(value.endTime),
    timeZone: { name: enumeration(value.timeZone.name, ['UTC']) } };
  modeled(result.startTime < result.endTime);
  return result;
}

function setting(key, value) {
  switch (key) {
    case 'archiveFolder':
      modeled(scalarString(value, 1, LIMITS.archiveCodepoints));
      return value;
    case 'automaticRepliesSetting': return replies(value);
    case 'dateFormat': return enumeration(value, ['yyyy-MM-dd', 'M/d/yyyy', 'dd/MM/yyyy']);
    case 'delegateMeetingMessageDeliveryOptions':
      return enumeration(value, ['sendToDelegateAndInformationToPrincipal', 'sendToDelegateAndPrincipal', 'sendToDelegateOnly']);
    case 'language': return language(value);
    case 'timeFormat': return enumeration(value, ['HH:mm', 'h:mm tt']);
    case 'timeZone': return enumeration(value, ['UTC']);
    case 'userPurpose': return enumeration(value, ['user', 'linked', 'shared', 'room', 'equipment', 'others']);
    case 'workingHours': return workingHours(value);
    default: throw new EnvironmentIncompleteError();
  }
}

// Rebuild every accepted object in canonical order, with no mutable caller aliases.
export function validateSettings(value, patch = false) {
  modeled(fields(value, patch ? [] : SETTINGS_FIELDS, patch ? WRITABLE_FIELDS : []));
  modeled(Object.keys(value).length > 0);
  const result = {};
  for (const key of SETTINGS_FIELDS) {
    if (Object.hasOwn(value, key)) result[key] = setting(key, value[key]);
  }
  return result;
}

export function validateSeed(seed) {
  exactRecord(seed, ['contractVersion', 'binding', 'mailboxSettings']);
  modeled(seed.contractVersion === PROFILE.contractVersion);
  return { binding: validateBinding(seed.binding), mailboxSettings: validateSettings(seed.mailboxSettings) };
}

// Scan bounded JSON before JSON.parse loses duplicate names. Native JSON.parse is
// still the grammar authority, including numbers, escapes and trailing commas.
export function parsePatch(bytes) {
  let source;
  try { source = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(copyBytes(bytes, LIMITS.bodyBytes)); }
  catch { throw new EnvironmentIncompleteError(); }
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
        const value = JSON.parse(source.slice(start, cursor));
        modeled(value.isWellFormed());
        return value;
      }
      if (character === '\\') cursor += 1;
    }
    throw new EnvironmentIncompleteError();
  }
  function value(depth) {
    modeled(depth <= LIMITS.jsonDepth);
    whitespace();
    const opening = source[cursor];
    if (opening === '"') { stringToken(); return; }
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
    const scalar = JSON.parse(source.slice(start, cursor));
    modeled(typeof scalar !== 'number' || Number.isFinite(scalar));
  }
  try {
    value(0);
    whitespace();
    modeled(cursor === source.length);
    return validateSettings(JSON.parse(source), true);
  } catch { throw new EnvironmentIncompleteError(); }
}
