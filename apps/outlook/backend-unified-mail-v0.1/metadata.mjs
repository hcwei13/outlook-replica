import { Buffer } from 'node:buffer';
import { EnvironmentIncompleteError } from '../adapter/core.mjs';
import { generatedMessageId, jsonBytes, validateDate, validateMessageId } from '../backend-v0.8/mime.mjs';
import { MIME_LIMITS as L } from './profile.mjs';

const weekdays = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function modeled(condition) {
  if (!condition) throw new EnvironmentIncompleteError();
}

// Internal storage also admits canonical UTC dates for Host years 0000–1899.
// This does not widen the frozen MIME parser/serializer's 1900–9999 language.
function validateStoredDate(value) {
  const match = /^(Sun|Mon|Tue|Wed|Thu|Fri|Sat), (\d{2}) (Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) (\d{4}) (\d{2}):(\d{2}):(\d{2}) (.+)$/u.exec(value);
  modeled(match !== null);
  const [, dayName, dayText, monthName, yearText, hourText, minuteText, secondText, zone] = match;
  const year = Number(yearText);
  if (year >= 1900) return validateDate(value);
  const month = months.indexOf(monthName);
  const day = Number(dayText);
  const hour = Number(hourText);
  const minute = Number(minuteText);
  const second = Number(secondText);
  modeled(zone === '+0000' && hour <= 23 && minute <= 59 && second <= 59);
  // Date.UTC treats 0–99 as 1900–1999. setUTCFullYear preserves the actual year.
  const date = new Date(0);
  date.setUTCFullYear(year, month, day);
  date.setUTCHours(hour, minute, second, 0);
  modeled(date.getUTCFullYear() === year && date.getUTCMonth() === month
    && date.getUTCDate() === day && weekdays[date.getUTCDay()] === dayName);
  return value;
}

// core.mjs has already detached and checked the closed ordinary-record shapes.
export function validateStoredDescriptor(value) {
  validateStoredDate(value.date_header);
  validateMessageId(value.internet_message_id);
  modeled(value.extension_headers.length <= L.extensionHeaders);
  for (const extension of value.extension_headers) {
    modeled(/^[Xx]-[A-Za-z0-9-]{1,62}$/u.test(extension.name)
      && /^[\x20-\x7e]*$/u.test(extension.value)
      && Buffer.byteLength(extension.value, 'utf8') <= L.extensionValue);
  }
  modeled(jsonBytes(value) <= L.descriptor);
  return value;
}

export function birthDescriptor(namespace, id, clock) {
  const date = new Date(clock);
  const two = n => String(n).padStart(2, '0');
  return {
    date_header: `${weekdays[date.getUTCDay()]}, ${two(date.getUTCDate())} ${months[date.getUTCMonth()]} ${String(date.getUTCFullYear()).padStart(4, '0')} ${two(date.getUTCHours())}:${two(date.getUTCMinutes())}:${two(date.getUTCSeconds())} +0000`,
    internet_message_id: generatedMessageId(namespace, id), extension_headers: [],
  };
}
