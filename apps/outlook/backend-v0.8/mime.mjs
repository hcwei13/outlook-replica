import { Buffer } from 'node:buffer';
import { createHash } from 'node:crypto';
import { EnvironmentIncompleteError } from '../adapter/core.mjs';
import { MIME_LIMITS as L } from './profile.mjs';

const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const fileTypes = new Set(['application/octet-stream', 'application/pdf', 'image/png', 'image/jpeg']);
const rootFields = new Set(['date', 'from', 'to', 'cc', 'bcc', 'reply-to', 'subject',
  'message-id', 'mime-version', 'content-type', 'content-transfer-encoding']);
const textFields = new Set(['content-type', 'content-transfer-encoding']);
const fileFields = new Set([...textFields, 'content-disposition', 'content-id']);
const atext = /^[A-Za-z0-9!#$%&'*+\-/=?^_`{|}~]+$/u;
const token = /^[!#$%&'*+.^_`|~0-9A-Za-z-]+$/u;
const weekdays = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function requireModeled(condition) {
  if (!condition) throw new EnvironmentIncompleteError();
}

function size(value) { return Buffer.byteLength(value, 'utf8'); }
function hash(value) { return createHash('sha256').update(value).digest('hex'); }
function trim(value) { return value.replace(/^[ \t]+|[ \t]+$/gu, ''); }

function scalar(value, maximum, nonempty = false) {
  requireModeled(typeof value === 'string' && value.isWellFormed()
    && (!nonempty || value.length > 0) && size(value) <= maximum
    && !/[\u0000-\u001f\u007f]/u.test(value));
  return value;
}

// Used only with detached internal JSON data, never caller objects/getters.
// Account expansion before JSON.stringify allocates the representation.
export function jsonBytes(value) {
  if (value === null) return 4;
  if (typeof value === 'boolean') return value ? 4 : 5;
  if (typeof value === 'number') return String(value).length;
  if (typeof value === 'string') {
    let bytes = 2;
    for (const c of value) {
      const code = c.codePointAt(0);
      if (c === '"' || c === '\\' || '\b\f\n\r\t'.includes(c)) bytes += 2;
      else if (code < 32 || (code >= 0xd800 && code <= 0xdfff)) bytes += 6;
      else bytes += size(c);
    }
    return bytes;
  }
  if (Array.isArray(value)) return 2 + Math.max(0, value.length - 1) + value.reduce((n, v) => n + jsonBytes(v), 0);
  const keys = Object.keys(value);
  return 2 + Math.max(0, keys.length - 1) + keys.reduce((n, k) => n + jsonBytes(k) + 1 + jsonBytes(value[k]), 0);
}

class ParseBudget {
  constructor(outer, decoded) {
    this.work = 0;
    this.scratch = 0;
    this.headerBytes = 0;
    this.fields = 0;
    this.charge(outer + decoded);
  }
  charge(bytes, scratch = true) {
    requireModeled(Number.isSafeInteger(bytes) && bytes >= 0
      && this.work + bytes <= L.parserWork
      && (!scratch || this.scratch + bytes <= L.parserScratch));
    this.work += bytes;
    if (scratch) this.scratch += bytes;
  }
  retain(bytes) {
    requireModeled(Number.isSafeInteger(bytes) && bytes >= 0 && this.scratch + bytes <= L.parserScratch);
    this.scratch += bytes;
  }
  finish(structures, state, responseBytes, responseHeaders) {
    for (const item of structures) this.charge(jsonBytes(item), false);
    this.retain(jsonBytes(state) + responseBytes + jsonBytes(responseHeaders));
  }
}

export function validateAddress(value) {
  scalar(value, L.address, true);
  const at = value.indexOf('@');
  requireModeled(at > 0 && value.indexOf('@', at + 1) < 0);
  const local = value.slice(0, at).split('.');
  const domain = value.slice(at + 1).split('.');
  requireModeled(local.every(atom => atext.test(atom)) && domain.every(label =>
    label.length >= 1 && label.length <= 63 && /^[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?$/u.test(label)));
  return value;
}

export function validateMessageId(value) {
  scalar(value, L.messageId, true);
  requireModeled(value.startsWith('<') && value.endsWith('>'));
  validateAddress(value.slice(1, -1));
  return value;
}

export function validateDate(value) {
  const match = /^(Sun|Mon|Tue|Wed|Thu|Fri|Sat), (\d{2}) (Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) (\d{4}) (\d{2}):(\d{2}):(\d{2}) ([+-])(\d{2})(\d{2})$/u.exec(value);
  requireModeled(match !== null);
  const [, dayName, day, month, year, hour, minute, second, , zoneHour, zoneMinute] = match;
  requireModeled(Number(year) >= 1900 && Number(year) <= 9999 && Number(hour) <= 23
    && Number(minute) <= 59 && Number(second) <= 59 && Number(zoneHour) <= 23 && Number(zoneMinute) <= 59);
  const date = new Date(Date.UTC(Number(year), months.indexOf(month), Number(day), Number(hour), Number(minute), Number(second)));
  requireModeled(date.getUTCFullYear() === Number(year) && date.getUTCMonth() === months.indexOf(month)
    && date.getUTCDate() === Number(day) && weekdays[date.getUTCDay()] === dayName);
  return value;
}

export function validateDescriptor(value, live = false) {
  validateDate(value.date_header);
  validateMessageId(value.internet_message_id);
  requireModeled(Array.isArray(value.extension_headers) && value.extension_headers.length <= L.extensionHeaders);
  for (const extension of value.extension_headers) {
    requireModeled(typeof extension.name === 'string' && /^[Xx]-[A-Za-z0-9-]{1,62}$/u.test(extension.name));
    scalar(extension.value, L.extensionValue);
    requireModeled(/^[\x20-\x7e]*$/u.test(extension.value));
  }
  requireModeled(jsonBytes(value) <= L.descriptor);
  if (live) requireModeled(typeof value.message_id === 'string');
  return value;
}

export function birthDescriptor(namespace, id, clock) {
  const date = new Date(clock);
  const two = n => String(n).padStart(2, '0');
  return {
    date_header: `${weekdays[date.getUTCDay()]}, ${two(date.getUTCDate())} ${months[date.getUTCMonth()]} ${date.getUTCFullYear()} ${two(date.getUTCHours())}:${two(date.getUTCMinutes())}:${two(date.getUTCSeconds())} +0000`,
    internet_message_id: generatedMessageId(namespace, id), extension_headers: [],
  };
}

export function generatedMessageId(namespace, id) {
  return `<${hash(namespace + '\u0000' + id)}@officetown.invalid>`;
}

function base64Length(value, maximum, nonempty = false, whitespace = false) {
  requireModeled(typeof value === 'string');
  let characters = 0;
  let padding = 0;
  let last = 0;
  for (const c of value) {
    if (whitespace && ' \t\r\n'.includes(c)) continue;
    characters += 1;
    requireModeled(characters <= 4 * Math.ceil(maximum / 3));
    if (c === '=') { padding += 1; requireModeled(padding <= 2); }
    else {
      last = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/'.indexOf(c);
      requireModeled(padding === 0 && last >= 0);
    }
  }
  const length = characters / 4 * 3 - padding;
  requireModeled((!nonempty || characters > 0) && characters % 4 === 0
    && length >= 0 && length <= maximum
    && (!padding || (last & (padding === 2 ? 15 : 3)) === 0));
  return length;
}

// First scan validates/counts; only then reserve and allocate the decoded bytes.
// The second scan fills a fixed buffer, never a growing octet array.
function decodedOctets(maximum, budget, scan) {
  let length = 0;
  scan(() => { requireModeled(length < maximum); length += 1; });
  budget.charge(length);
  const bytes = Buffer.alloc(length);
  let cursor = 0;
  scan(byte => { bytes[cursor++] = byte; });
  return bytes;
}

function decodeUtf8(bytes) {
  try { return utf8.decode(bytes); }
  catch { throw new EnvironmentIncompleteError(); }
}

function decodedWords(value, phrase, budget) {
  const maximum = phrase ? L.name : L.subject;
  let result = value;
  if (value.includes('=?')) {
    const words = value.split(/[ \t]+/u);
    const chunks = [];
    let length = 0;
    for (const word of words) {
      const match = /^=\?utf-8\?([bq])\?([^?]*)\?=$/iu.exec(word);
      requireModeled(match !== null && word.length <= 75);
      let bytes;
      if (match[1].toLowerCase() === 'b') {
        const decoded = base64Length(match[2], 75, true);
        requireModeled(length + decoded <= maximum);
        budget.charge(decoded);
        bytes = Buffer.from(match[2], 'base64');
      }
      else {
        requireModeled(match[2].length > 0);
        bytes = decodedOctets(maximum - length, budget, emit => {
          for (let i = 0; i < match[2].length; i += 1) {
            const c = match[2][i];
            if (c === '_') emit(32);
            else if (c === '=') {
              const hex = match[2].slice(i + 1, i + 3);
              requireModeled(/^[0-9A-F]{2}$/u.test(hex));
              emit(Number.parseInt(hex, 16));
              i += 2;
            } else {
              requireModeled(phrase ? /^[A-Za-z0-9!*+\-/]$/u.test(c) : /^[\x21-\x7e]$/u.test(c));
              emit(c.charCodeAt(0));
            }
          }
        });
      }
      length += bytes.length;
      chunks.push(decodeUtf8(bytes));
    }
    result = chunks.join('');
  } else {
    requireModeled(phrase ? value.split(' ').every(word => atext.test(word)) : /^[\x20-\x7e]*$/u.test(value));
    budget.charge(size(result));
  }
  scalar(result, maximum, phrase);
  return result;
}

function addresses(value, budget) {
  const elements = value.split(',');
  requireModeled(elements.length <= 64);
  return elements.map(element => {
    const item = trim(element);
    const named = /^(.*)[ \t]+<([^<>]+)>$/u.exec(item);
    const emailAddress = { address: validateAddress(named ? named[2] : item) };
    if (named) emailAddress.name = decodedWords(trim(named[1]), true, budget);
    return { emailAddress };
  });
}

// One monotone physical scan. Header bytes include the terminating empty line.
function headers(source, root, budget) {
  const result = [];
  const maximum = root ? L.rootHeaders : L.partHeaders;
  let cursor = 0;
  let complete = false;
  while (cursor < source.length) {
    const end = source.indexOf('\r\n', cursor);
    requireModeled(end >= cursor && end + 2 <= maximum && end - cursor <= L.line
      && budget.headerBytes + end + 2 <= L.aggregateHeaders);
    const line = source.slice(cursor, end);
    requireModeled(/^[\x20-\x7e\t]*$/u.test(line));
    if (line.includes('=?')) requireModeled(line.length <= L.encodedLine);
    let start = cursor;
    cursor = end + 2;
    if (line === '') { complete = true; break; }
    if (/^[ \t]/u.test(line)) {
      requireModeled(result.length > 0);
    } else {
      const colon = line.indexOf(':');
      requireModeled(colon > 0 && /^[\x21-\x39\x3b-\x7e]+$/u.test(line.slice(0, colon)));
      requireModeled(result.length < L.fields && budget.fields + result.length < L.aggregateFields);
      result.push({ name: line.slice(0, colon), spans: [], length: 0 });
      start += colon + 1;
    }
    const field = result[result.length - 1];
    requireModeled(field.length + end - start <= L.fieldValue);
    field.length += end - start;
    field.spans.push([start, end]);
  }
  requireModeled(complete);
  budget.headerBytes += cursor;
  budget.fields += result.length;
  requireModeled(budget.headerBytes <= L.aggregateHeaders && budget.fields <= L.aggregateFields);
  const fields = result.map(field => {
    // Preserve the raw unfolded-value cap, but charge exactly the trimmed value.
    for (const span of field.spans) {
      while (span[0] < span[1] && ' \t'.includes(source[span[0]])) span[0] += 1;
      if (span[0] < span[1]) break;
    }
    for (let i = field.spans.length - 1; i >= 0; i -= 1) {
      const span = field.spans[i];
      while (span[1] > span[0] && ' \t'.includes(source[span[1] - 1])) span[1] -= 1;
      if (span[0] < span[1]) break;
    }
    budget.charge(field.spans.reduce((sum, [start, end]) => sum + end - start, 0));
    return { name: field.name, value: field.spans.map(([start, end]) => source.slice(start, end)).join('') };
  });
  return { fields, body: source.slice(cursor), bytes: cursor };
}

function fieldMap(fields, allowed, extensions = false) {
  const map = new Map();
  const x = [];
  for (const { name, value } of fields) {
    const key = name.toLowerCase();
    if (extensions && /^x-[a-z0-9-]{1,62}$/u.test(key)) {
      scalar(value, L.extensionValue);
      x.push({ name, value });
      requireModeled(x.length <= L.extensionHeaders);
    } else {
      requireModeled(allowed.has(key) && !map.has(key));
      map.set(key, value);
    }
  }
  return { map, x };
}

function parameters(value) {
  let cursor = value.indexOf(';');
  const main = trim(cursor < 0 ? value : value.slice(0, cursor)).toLowerCase();
  const params = new Map();
  const quoted = new Set();
  if (cursor < 0) return { main, params, quoted };
  while (cursor < value.length) {
    requireModeled(value[cursor++] === ';');
    while (value[cursor] === ' ' || value[cursor] === '\t') cursor += 1;
    const start = cursor;
    while (cursor < value.length && value[cursor] !== '=' && value[cursor] !== ';' && !/[ \t]/u.test(value[cursor])) cursor += 1;
    const name = value.slice(start, cursor).toLowerCase();
    requireModeled(token.test(name) && !params.has(name) && params.size < 64);
    while (value[cursor] === ' ' || value[cursor] === '\t') cursor += 1;
    requireModeled(value[cursor++] === '=');
    while (value[cursor] === ' ' || value[cursor] === '\t') cursor += 1;
    let parameter = '';
    if (value[cursor] === '"') {
      quoted.add(name);
      cursor += 1;
      let closed = false;
      while (cursor < value.length) {
        const c = value[cursor++];
        if (c === '"') { closed = true; break; }
        if (c === '\\') {
          requireModeled(value[cursor] === '"' || value[cursor] === '\\');
          parameter += value[cursor++];
        } else {
          requireModeled(/^[\x20-\x7e]$/u.test(c));
          parameter += c;
        }
      }
      requireModeled(closed);
    } else {
      const begin = cursor;
      while (cursor < value.length && value[cursor] !== ';' && !/[ \t]/u.test(value[cursor])) cursor += 1;
      parameter = value.slice(begin, cursor);
      requireModeled(token.test(parameter));
    }
    params.set(name, parameter);
    while (value[cursor] === ' ' || value[cursor] === '\t') cursor += 1;
    requireModeled(cursor === value.length || value[cursor] === ';');
  }
  return { main, params, quoted };
}

function physicalLines(value, maximum) {
  let length = 0;
  for (let i = 0; i < value.length; i += 1) {
    if (value[i] === '\r') {
      requireModeled(value[i + 1] === '\n');
      i += 1; length = 0;
    } else {
      requireModeled(value[i] !== '\n' && length < maximum);
      length += 1;
    }
  }
}

function transfer(value, encoding, maximum, budget) {
  let bytes;
  if (encoding === 'base64') {
    physicalLines(value, 76);
    budget.charge(base64Length(value, maximum, false, true));
    bytes = Buffer.from(value, 'base64');
  } else if (encoding === '7bit') {
    physicalLines(value, L.line);
    requireModeled(/^[\x00-\x7f]*$/u.test(value) && value.length <= maximum);
    budget.charge(value.length);
    bytes = Buffer.from(value, 'ascii');
  } else {
    requireModeled(encoding === 'quoted-printable');
    physicalLines(value, 76);
    bytes = decodedOctets(maximum, budget, emit => {
      for (let i = 0; i < value.length; i += 1) {
        const c = value[i];
        if (c === '=') {
          const next = value.slice(i + 1, i + 3);
          if (next !== '\r\n') {
            requireModeled(/^[0-9A-F]{2}$/u.test(next));
            emit(Number.parseInt(next, 16));
          }
          i += 2;
        } else if (c === '\r') {
          requireModeled(value[i + 1] === '\n');
          emit(13); emit(10); i += 1;
        } else {
          requireModeled(/^[\x20-\x3c\x3e-\x7e\t]$/u.test(c));
          if (c === ' ' || c === '\t') requireModeled(i + 1 < value.length && value[i + 1] !== '\r');
          emit(c.charCodeAt(0));
        }
      }
    });
  }
  return bytes;
}

function textDomain(value, maximum) {
  requireModeled(value.isWellFormed() && size(value) <= maximum
    && !/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/u.test(value)
    && !/\r(?!\n)|(?<!\r)\n/u.test(value));
  return value;
}

function textLeaf(map, body, budget) {
  const { main, params } = parameters(map.get('content-type') ?? 'text/plain');
  requireModeled((main === 'text/plain' || main === 'text/html')
    && params.size <= 1 && [...params.keys()].every(key => key === 'charset'));
  const charset = (params.get('charset') ?? 'us-ascii').toLowerCase();
  requireModeled(charset === 'us-ascii' || charset === 'utf-8');
  const bytes = transfer(body, (map.get('content-transfer-encoding') ?? '7bit').toLowerCase(), L.text, budget);
  if (charset === 'us-ascii') requireModeled(bytes.every(byte => byte <= 127));
  return { contentType: main === 'text/html' ? 'html' : 'text', content: textDomain(decodeUtf8(bytes), L.text) };
}

function filename(params, quoted, budget) {
  let result;
  if (params.has('filename')) {
    requireModeled(params.size === 1 && quoted.has('filename'));
    result = params.get('filename');
    budget.charge(size(result));
  } else {
    requireModeled(quoted.size === 0 && params.size > 0);
    let segments;
    if (params.has('filename*')) {
      requireModeled(params.size === 1);
      segments = [params.get('filename*')];
    } else {
      segments = [];
      for (let i = 0; i < params.size; i += 1) {
        requireModeled(params.has(`filename*${i}*`));
        segments.push(params.get(`filename*${i}*`));
      }
    }
    requireModeled(/^utf-8''/iu.test(segments[0]));
    segments[0] = segments[0].slice(7);
    const bytes = decodedOctets(L.filename, budget, emit => {
      for (const segment of segments) {
        for (let i = 0; i < segment.length; i += 1) {
          if (segment[i] === '%') {
            requireModeled(/^[0-9A-F]{2}$/u.test(segment.slice(i + 1, i + 3)));
            emit(Number.parseInt(segment.slice(i + 1, i + 3), 16)); i += 2;
          } else {
            requireModeled(/^[A-Za-z0-9!#$&+.^_`|~-]$/u.test(segment[i]));
            emit(segment.charCodeAt(i));
          }
        }
      }
    });
    result = decodeUtf8(bytes);
  }
  scalar(result, L.filename, true);
  return result;
}

function fileLeaf(map, body, budget) {
  const type = (map.get('content-type') ?? '').toLowerCase();
  requireModeled(fileTypes.has(type) && (map.get('content-transfer-encoding') ?? '').toLowerCase() === 'base64'
    && map.has('content-disposition'));
  const { main, params, quoted } = parameters(map.get('content-disposition'));
  requireModeled(main === 'inline' || main === 'attachment');
  const name = filename(params, quoted, budget);
  const cid = map.has('content-id') ? validateMessageId(map.get('content-id')).slice(1, -1) : '';
  const bytes = transfer(body, 'base64', 65536, budget);
  budget.retain(4 * Math.ceil(bytes.length / 3));
  return { '@odata.type': '#microsoft.graph.fileAttachment', name, contentType: type,
    size: bytes.length, isInline: main === 'inline', contentId: cid, contentBytes: bytes.toString('base64') };
}

function mixedParts(body, boundary, budget) {
  requireModeled(boundary.length >= 1 && boundary.length <= 70
    && /^[A-Za-z0-9'()+_,\-./:=? ]+$/u.test(boundary) && !boundary.endsWith(' '));
  const opening = `--${boundary}\r\n`;
  requireModeled(body.startsWith(opening));
  const marker = `\r\n--${boundary}`;
  const parts = [];
  let start = opening.length;
  let cursor = start;
  while (cursor < body.length) {
    const found = body.indexOf(marker, cursor);
    requireModeled(found >= 0);
    const after = found + marker.length;
    const closing = body.slice(after, after + 4) === '--\r\n';
    const next = body.slice(after, after + 2) === '\r\n';
    if (!closing && !next) { cursor = after; continue; }
    requireModeled(parts.length < L.leaves);
    budget.retain(found - start);
    parts.push(body.slice(start, found));
    if (closing) {
      requireModeled(after + 4 === body.length && parts.length >= 2);
      return parts;
    }
    start = after + 2;
    cursor = start;
  }
  throw new EnvironmentIncompleteError();
}

export function parseMime(outerBytes, mailboxFrom) {
  requireModeled(outerBytes.length > 0 && outerBytes.length <= L.outer && outerBytes.every(byte => byte <= 127));
  const budget = new ParseBudget(outerBytes.length, 0);
  const outer = Buffer.from(outerBytes).toString('ascii');
  budget.charge(base64Length(outer, L.decoded, true));
  const decoded = Buffer.from(outer, 'base64');
  const root = headers(decoded.toString('latin1'), true, budget);
  const { map, x } = fieldMap(root.fields, rootFields, true);
  requireModeled(map.has('date') && map.has('from') && map.get('mime-version') === '1.0');
  const from = addresses(map.get('from'), budget);
  requireModeled(from.length === 1 && JSON.stringify(from[0]) === JSON.stringify(mailboxFrom));
  const descriptor = { date_header: validateDate(map.get('date')),
    internet_message_id: map.has('message-id') ? validateMessageId(map.get('message-id')) : null,
    extension_headers: x };
  const subject = decodedWords(map.get('subject') ?? '', false, budget);
  const toRecipients = map.has('to') ? addresses(map.get('to'), budget) : [];
  const ccRecipients = map.has('cc') ? addresses(map.get('cc'), budget) : [];
  const replyTo = map.has('reply-to') ? addresses(map.get('reply-to'), budget) : [];
  const bccRecipients = map.has('bcc') ? addresses(map.get('bcc'), budget) : [];
  const type = parameters(map.get('content-type') ?? 'text/plain');
  let body;
  const files = [];
  if (type.main === 'multipart/mixed') {
    requireModeled(type.params.size === 1 && type.params.has('boundary')
      && (map.get('content-transfer-encoding') ?? '7bit').toLowerCase() === '7bit');
    const parts = mixedParts(root.body, type.params.get('boundary'), budget);
    for (let i = 0; i < parts.length; i += 1) {
      const part = headers(parts[i], false, budget);
      const fields = fieldMap(part.fields, i === 0 ? textFields : fileFields).map;
      if (i === 0) body = textLeaf(fields, part.body, budget);
      else files.push(fileLeaf(fields, part.body, budget));
    }
  } else body = textLeaf(map, root.body, budget);
  return { message: { subject, body, toRecipients, ccRecipients, replyTo, isRead: false, bccRecipients },
    files, descriptor, budget };
}

function* encodedWords(value, maximum) {
  scalar(value, maximum, true);
  function word(start, end, bytes) {
    return { length: 12 + 4 * Math.ceil(bytes / 3), encodedWord: true,
      render: () => `=?UTF-8?B?${Buffer.from(value.slice(start, end), 'utf8').toString('base64')}?=` };
  }
  let start = 0;
  let end = 0;
  let bytes = 0;
  for (const c of value) {
    const length = size(c);
    if (bytes + length > 39) { yield word(start, end, bytes); start = end; bytes = 0; }
    end += c.length; bytes += length;
  }
  if (bytes) yield word(start, end, bytes);
}

function addressHeader(header, name, recipients) {
  if (recipients.length === 0) return;
  header.line(`${name}:`);
  for (let index = 0; index < recipients.length; index += 1) {
    const email = recipients[index].emailAddress;
    validateAddress(email.address);
    let address = email.address;
    if (Object.hasOwn(email, 'name')) {
      for (const word of encodedWords(email.name, L.name)) header.line(' ', word);
      address = `<${address}>`;
    }
    header.line(' ' + address + (index + 1 < recipients.length ? ',' : ''));
  }
}

function filenameHeader(header, file) {
  scalar(file.name, L.filename, true);
  const length = size(file.name);
  const count = Math.ceil(length / 16);
  let bytes;
  header.line(`Content-Disposition: ${file.isInline ? 'inline' : 'attachment'};`);
  for (let i = 0; i < count; i += 1) {
    const key = count === 1 ? 'filename*' : `filename*${i}*`;
    const suffix = i + 1 < count ? ';' : '';
    header.line(` ${key}=${i === 0 ? "utf-8''" : ''}`, {
      length: Math.min(16, length - i * 16) * 3 + suffix.length,
      render() {
        bytes ??= Buffer.from(file.name, 'utf8');
        return [...bytes.subarray(i * 16, (i + 1) * 16)]
          .map(byte => '%' + byte.toString(16).toUpperCase().padStart(2, '0')).join('') + suffix;
      },
    });
  }
}

export function serializeMime(message, files, descriptor) {
  validateDescriptor(descriptor);
  let work = jsonBytes(message) + jsonBytes(files) + jsonBytes(descriptor);
  function charge(bytes) {
    requireModeled(Number.isSafeInteger(bytes) && bytes >= 0 && work + bytes <= L.serializerWork);
    work += bytes;
  }
  scalar(message.subject, L.subject);
  requireModeled(message.body.contentType === 'text' || message.body.contentType === 'html');
  let canonicalLength = size(message.body.content);
  for (let i = 0; i < message.body.content.length; i += 1) {
    const c = message.body.content[i];
    if ((c === '\r' && message.body.content[i + 1] !== '\n')
      || (c === '\n' && message.body.content[i - 1] !== '\r')) canonicalLength += 1;
  }
  requireModeled(canonicalLength <= L.canonicalText);
  charge(canonicalLength);
  // Keep all encodings deferred until every header and output layer is admitted.
  const pieces = [];
  let generated = 0;
  let escaped = 0;
  let nested = 0;
  function literal(value) {
    generated += value.length;
    for (const c of value) {
      if (c === '"' || c === '\\') { escaped += 2; nested += 4; }
      else if (c === '\r' || c === '\n' || c === '\t') { escaped += 2; nested += 3; }
      else { escaped += 1; nested += 1; }
    }
    requireModeled(generated <= L.generated);
    pieces.push(() => value);
  }
  const headerBudget = { bytes: 0, fields: 0 };
  function headerBlock(root) {
    const maximum = root ? L.rootHeaders : L.partHeaders;
    let bytes = 2; // Reserve the terminating empty line before any field.
    let fields = 0;
    let rawLength = 0;
    requireModeled(headerBudget.bytes + 2 <= L.aggregateHeaders);
    headerBudget.bytes += 2;
    charge(2);
    return {
      line(prefix, expansion = null) {
        // Expansions are encoded words or percent octets: ASCII, no JSON escapes.
        const length = prefix.length + (expansion?.length ?? 0);
        requireModeled(/^[\x20-\x7e\t]+$/u.test(prefix) && length <= L.line
          && (!(prefix.includes('=?') || expansion?.encodedWord) || length <= L.encodedLine)
          && bytes + length + 2 <= maximum
          && headerBudget.bytes + length + 2 <= L.aggregateHeaders);
        let start = 0;
        if (/^[ \t]/u.test(prefix)) requireModeled(fields > 0);
        else {
          const colon = prefix.indexOf(':');
          requireModeled(colon > 0 && /^[\x21-\x39\x3b-\x7e]+$/u.test(prefix.slice(0, colon))
            && fields < L.fields && headerBudget.fields < L.aggregateFields);
          fields += 1; headerBudget.fields += 1;
          rawLength = 0; start = colon + 1;
        }
        requireModeled(rawLength + length - start <= L.fieldValue);
        rawLength += length - start;
        bytes += length + 2; headerBudget.bytes += length + 2;
        charge(length + 2);
        literal(prefix);
        if (expansion) {
          generated += expansion.length; escaped += expansion.length; nested += expansion.length;
          requireModeled(generated <= L.generated);
          pieces.push(expansion.render);
        }
        literal('\r\n');
      },
      finish() { literal('\r\n'); },
    };
  }
  function payload(length, encode) {
    charge(length);
    const breaks = Math.max(0, Math.ceil(length / 76) - 1);
    generated += length + 2 * breaks;
    escaped += length + 4 * breaks;
    nested += length + 6 * breaks;
    requireModeled(generated <= L.generated);
    pieces.push(() => {
      const encoded = encode();
      const lines = [];
      for (let index = 0; index < encoded.length; index += 76) lines.push(encoded.slice(index, index + 76));
      return lines.join('\r\n');
    });
  }
  const root = headerBlock(true);
  root.line(`Date: ${descriptor.date_header}`);
  addressHeader(root, 'From', [message.from]);
  addressHeader(root, 'To', message.toRecipients);
  addressHeader(root, 'Cc', message.ccRecipients);
  addressHeader(root, 'Bcc', message.bccRecipients);
  addressHeader(root, 'Reply-To', message.replyTo);
  if (message.subject === '') root.line('Subject:');
  else {
    let prefix = 'Subject: ';
    for (const word of encodedWords(message.subject, L.subject)) { root.line(prefix, word); prefix = ' '; }
  }
  root.line(`Message-ID: ${descriptor.internet_message_id}`);
  for (const extension of descriptor.extension_headers) root.line(extension.name + ':' + (extension.value ? ' ' + extension.value : ''));
  root.line('MIME-Version: 1.0');
  function textHeaders(header) {
    header.line(`Content-Type: text/${message.body.contentType === 'html' ? 'html' : 'plain'}; charset=utf-8`);
    header.line('Content-Transfer-Encoding: base64');
    header.finish();
  }
  function textPayload() {
    payload(4 * Math.ceil(canonicalLength / 3), () => {
      const canonical = textDomain(message.body.content.replace(/\r\n|\r|\n/gu, '\r\n'), L.canonicalText);
      return Buffer.from(canonical, 'utf8').toString('base64');
    });
  }
  requireModeled(files.length <= L.files);
  if (files.length === 0) {
    textHeaders(root);
    textPayload();
    if (canonicalLength > 0) literal('\r\n');
  }
  else {
    const boundary = 'ar-mime-' + hash(descriptor.internet_message_id).slice(0, 48);
    root.line(`Content-Type: multipart/mixed; boundary="${boundary}"`);
    root.finish();
    literal(`--${boundary}\r\n`);
    textHeaders(headerBlock(false));
    textPayload();
    for (const file of files) {
      const type = file.contentType.toLowerCase();
      requireModeled(fileTypes.has(type));
      base64Length(file.contentBytes, 65536);
      literal(`\r\n--${boundary}\r\n`);
      const header = headerBlock(false);
      header.line(`Content-Type: ${type}`);
      header.line('Content-Transfer-Encoding: base64');
      filenameHeader(header, file);
      if (file.contentId !== '' && file.contentId !== null) header.line(`Content-ID: ${validateMessageId('<' + file.contentId + '>')}`);
      header.finish();
      payload(file.contentBytes.length, () => file.contentBytes);
    }
    literal(`\r\n--${boundary}--\r\n`);
  }
  charge(generated * 2); // Generated MIME and backend body are distinct layers.
  // Empty-data templates account for wrapper punctuation without materializing
  // either full wrapper. MIME is ASCII; content and nested content are counted above.
  const envelope = { kind: 'http', status: 200, headers: [{ name: 'Content-Type', value: 'text/plain' }], body: { encoding: 'utf8', data: '' } };
  charge(jsonBytes(envelope) + escaped);
  const toolResult = { content: [{ type: 'text', text: JSON.stringify(envelope) }], structuredContent: envelope, isError: false };
  // Wire0.4: <=256 UTF-8 bytes in an ID; all NULs need 6 bytes each,
  // plus quotes, replacing the four-byte null in the template. 4096 is a count.
  charge(jsonBytes({ jsonrpc: '2.0', id: null, result: toolResult }) + escaped + nested + (256 * 6 + 2 - 4));
  const result = pieces.map(render => render()).join('');
  return new Uint8Array(Buffer.from(result, 'ascii'));
}
