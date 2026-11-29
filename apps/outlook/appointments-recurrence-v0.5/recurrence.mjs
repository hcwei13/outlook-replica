import { ordinaryRecord, denseArray } from '../cc-common-v0.1/data.mjs';
import { RECURRENCE_LIMITS, WRITABLE_FIELDS } from './profile.mjs';

const dayMs = 86400000;
const weekdays = Object.freeze(['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday']);
const datePattern = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})\.0000000(?![\s\S])/;
const instancesPattern = /^\/v1\.0\/me\/calendar\/events\/([A-Za-z0-9_-]{1,128})\/instances\?startDateTime=([^&]+)&endDateTime=([^&]+)(?![\s\S])/;

function requireModeled(condition) {
  if (!condition) throw new TypeError();
}

function daysInMonth(year, month) {
  const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  return [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1];
}

export function timeValue(value) {
  requireModeled(ordinaryRecord(value, { required: ['dateTime', 'timeZone'] })
    && value.timeZone === 'UTC' && typeof value.dateTime === 'string');
  const match = datePattern.exec(value.dateTime);
  requireModeled(match !== null);
  const [year, month, day, hour, minute, second] = match.slice(1).map(Number);
  requireModeled(year >= 1 && month >= 1 && month <= 12 && day >= 1
    && hour <= 23 && minute <= 59 && second <= 59);
  requireModeled(day <= daysInMonth(year, month));
  return { dateTime: value.dateTime, timeZone: 'UTC' };
}

// Only validated canonical UTC values enter arithmetic. setUTCFullYear avoids
// Date.UTC's special interpretation of years 00..99 as 1900..1999.
function milliseconds(value) {
  const text = value.dateTime;
  const date = new Date(0);
  date.setUTCFullYear(Number(text.slice(0, 4)), Number(text.slice(5, 7)) - 1, Number(text.slice(8, 10)));
  date.setUTCHours(Number(text.slice(11, 13)), Number(text.slice(14, 16)), Number(text.slice(17, 19)), 0);
  return date.getTime();
}

export function childTimePair(startValue, endValue) {
  const start = timeValue(startValue);
  const end = timeValue(endValue);
  const duration = milliseconds(end) - milliseconds(start);
  requireModeled(duration > 0 && duration <= dayMs);
  return { start, end };
}

function shiftedTime(value, offset) {
  const date = new Date(milliseconds(value) + offset);
  const year = date.getUTCFullYear();
  requireModeled(year >= 1 && year <= 9999);
  return { dateTime: date.toISOString().slice(0, 19) + '.0000000', timeZone: 'UTC' };
}

// Monthly candidates are anchored to the original month. Missing dates do not
// consume ordinals. The contract bounds this to 1 + 8 * (N - 1) <= 121 checks.
function monthlyOffsets(pattern, count, startMs) {
  const start = new Date(startMs);
  const anchor = 12 * (start.getUTCFullYear() - 1) + start.getUTCMonth();
  const offsets = [];
  for (let index = 0; index < RECURRENCE_LIMITS.monthlyCandidates; index += 1) {
    const candidateMonth = anchor + index * pattern.interval;
    const year = Math.floor(candidateMonth / 12) + 1;
    const month = candidateMonth % 12 + 1;
    requireModeled(year <= 9999);
    // Validate before date construction: no native rollover or month-end clamp.
    if (pattern.dayOfMonth > daysInMonth(year, month)) continue;
    const candidate = new Date(startMs);
    candidate.setUTCFullYear(year, month - 1, pattern.dayOfMonth);
    offsets.push(candidate.getTime() - startMs);
    if (offsets.length === count) return offsets;
  }
  throw new TypeError();
}

// Yearly candidates retain the original-year anchor. A missing February 29
// does not consume an ordinal or shift the anchor. At most 121 years are checked.
function yearlyOffsets(pattern, count, startMs) {
  const anchorYear = new Date(startMs).getUTCFullYear();
  const offsets = [];
  for (let index = 0; index < RECURRENCE_LIMITS.yearlyCandidates; index += 1) {
    const year = anchorYear + index * pattern.interval;
    requireModeled(year >= 1 && year <= 9999);
    if (pattern.dayOfMonth > daysInMonth(year, pattern.month)) continue;
    const candidate = new Date(startMs);
    candidate.setUTCFullYear(year, pattern.month - 1, pattern.dayOfMonth);
    offsets.push(candidate.getTime() - startMs);
    if (offsets.length === count) return offsets;
  }
  throw new TypeError();
}

// Input is normalized recurrence and a validated UTC start. Daily and weekly
// bounds remain N and N * 7 candidates; monthly/yearly skip intervening days.
function occurrenceOffsets(recurrence, start) {
  const { pattern, range } = recurrence;
  const count = range.numberOfOccurrences;
  const offsets = [];
  if (pattern.type === 'daily') {
    for (let index = 0; index < count; index += 1) offsets.push(index * pattern.interval * dayMs);
    return offsets;
  }
  const startMs = milliseconds(start);
  if (pattern.type === 'absoluteMonthly') return monthlyOffsets(pattern, count, startMs);
  if (pattern.type === 'absoluteYearly') return yearlyOffsets(pattern, count, startMs);
  const startDay = Math.floor(startMs / dayMs);
  const startWeekday = new Date(startMs).getUTCDay();
  const firstWeekday = weekdays.indexOf(pattern.firstDayOfWeek);
  const anchor = startDay - ((startWeekday - firstWeekday + 7) % 7);
  for (let week = 0; week < count; week += 1) {
    const activeWeek = anchor + 7 * pattern.interval * week;
    for (let day = 0; day < 7; day += 1) {
      const candidate = activeWeek + day;
      // An internal anchor may precede year 0001. Never convert skipped days
      // or unneeded days after the Nth occurrence to a calendar date.
      if (candidate < startDay) continue;
      if (!pattern.daysOfWeek.includes(weekdays[(firstWeekday + day) % 7])) continue;
      offsets.push((candidate - startDay) * dayMs);
      if (offsets.length === count) return offsets;
    }
  }
  throw new TypeError(); // Validated start-weekday membership guarantees N.
}

export function recurrenceValue(value, start, end) {
  requireModeled(ordinaryRecord(value, { required: ['pattern', 'range'] })
    && ordinaryRecord(value.pattern, {
      required: ['type', 'interval'], optional: ['daysOfWeek', 'firstDayOfWeek', 'dayOfMonth', 'month'],
    })
    && ordinaryRecord(value.range, {
      required: ['type', 'startDate', 'numberOfOccurrences', 'recurrenceTimeZone'],
    }));
  const { pattern, range } = value;
  let intervalLimit = RECURRENCE_LIMITS.interval;
  if (pattern.type === 'absoluteMonthly') intervalLimit = RECURRENCE_LIMITS.monthlyInterval;
  else if (pattern.type === 'absoluteYearly') intervalLimit = RECURRENCE_LIMITS.yearlyInterval;
  requireModeled(Number.isInteger(pattern.interval)
    && pattern.interval >= 1 && pattern.interval <= intervalLimit
    && range.type === 'numbered' && range.startDate === start.dateTime.slice(0, 10)
    && range.recurrenceTimeZone === 'UTC' && Number.isInteger(range.numberOfOccurrences)
    && range.numberOfOccurrences >= 2 && range.numberOfOccurrences <= RECURRENCE_LIMITS.occurrences);
  let normalizedPattern;
  if (pattern.type === 'daily') {
    requireModeled(ordinaryRecord(pattern, { required: ['type', 'interval'] }));
    normalizedPattern = { type: 'daily', interval: pattern.interval };
  } else if (pattern.type === 'absoluteMonthly') {
    requireModeled(ordinaryRecord(pattern, { required: ['type', 'interval', 'dayOfMonth'] })
      && Number.isInteger(pattern.dayOfMonth) && pattern.dayOfMonth >= 1 && pattern.dayOfMonth <= 31
      && pattern.dayOfMonth === Number(start.dateTime.slice(8, 10)));
    normalizedPattern = {
      type: 'absoluteMonthly', interval: pattern.interval, dayOfMonth: pattern.dayOfMonth,
    };
  } else if (pattern.type === 'absoluteYearly') {
    requireModeled(ordinaryRecord(pattern, { required: ['type', 'interval', 'month', 'dayOfMonth'] })
      && Number.isInteger(pattern.month) && pattern.month >= 1 && pattern.month <= 12
      && Number.isInteger(pattern.dayOfMonth) && pattern.dayOfMonth >= 1 && pattern.dayOfMonth <= 31
      && pattern.month === Number(start.dateTime.slice(5, 7))
      && pattern.dayOfMonth === Number(start.dateTime.slice(8, 10)));
    normalizedPattern = {
      type: 'absoluteYearly', interval: pattern.interval, month: pattern.month, dayOfMonth: pattern.dayOfMonth,
    };
  } else {
    requireModeled(pattern.type === 'weekly' && ordinaryRecord(pattern, {
      required: ['type', 'interval', 'daysOfWeek', 'firstDayOfWeek'],
    }));
    requireModeled(denseArray(pattern.daysOfWeek, 7) && pattern.daysOfWeek.length >= 1
      && pattern.daysOfWeek.every(day => weekdays.includes(day))
      && new Set(pattern.daysOfWeek).size === pattern.daysOfWeek.length
      && weekdays.includes(pattern.firstDayOfWeek)
      && pattern.daysOfWeek.includes(weekdays[new Date(milliseconds(start)).getUTCDay()]));
    normalizedPattern = {
      type: 'weekly', interval: pattern.interval,
      daysOfWeek: weekdays.filter(day => pattern.daysOfWeek.includes(day)),
      firstDayOfWeek: pattern.firstDayOfWeek,
    };
  }
  const duration = milliseconds(end) - milliseconds(start);
  requireModeled(duration > 0 && duration <= dayMs);
  const normalized = {
    pattern: normalizedPattern,
    range: { type: 'numbered', startDate: range.startDate,
      numberOfOccurrences: range.numberOfOccurrences, recurrenceTimeZone: 'UTC' },
  };
  // Validate every required endpoint before the full-state wire preflight;
  // overflow rejects atomically, never truncating a series.
  for (const offset of occurrenceOffsets(normalized, start)) {
    shiftedTime(start, offset);
    shiftedTime(end, offset);
  }
  return normalized;
}

export function instancesTarget(target) {
  const match = instancesPattern.exec(target);
  requireModeled(match !== null);
  function queryTime(encoded) {
    const decoded = decodeURIComponent(encoded);
    requireModeled(decoded.endsWith('Z'));
    const value = timeValue({ dateTime: decoded.slice(0, -1), timeZone: 'UTC' });
    requireModeled(encodeURIComponent(value.dateTime + 'Z') === encoded);
    return value;
  }
  const start = queryTime(match[2]);
  const end = queryTime(match[3]);
  const span = milliseconds(end) - milliseconds(start);
  requireModeled(span > 0 && span <= RECURRENCE_LIMITS.windowDays * dayMs);
  return { eventId: match[1], start, end };
}

export function expandInstances(master, window, slotIndex) {
  // Enumerate all original slots before applying overlays or considering the
  // window. Moved-in children can originate arbitrarily far outside the query.
  const originals = occurrenceOffsets(master.recurrence, master.start).map((offset, index) => {
    const start = shiftedTime(master.start, offset);
    return {
      id: master.id + '-o-' + (index + 1), subject: master.subject, body: { ...master.body },
      start, end: shiftedTime(master.end, offset), location: { ...master.location },
      locations: [{ displayName: master.location.displayName }],
      type: 'occurrence', isAllDay: false, isDraft: false, isOnlineMeeting: false,
      attendees: [], recurrence: null, seriesMasterId: master.id, originalStart: { ...start },
    };
  });
  const instances = [];
  for (let index = 0; index < originals.length; index += 1) {
    const ordinal = index + 1;
    const instance = originals[index];
    const overlay = slotIndex?.get(ordinal);
    if (overlay?.kind === 'cancelled') continue;
    if (overlay) {
      for (const key of WRITABLE_FIELDS) {
        if (Object.hasOwn(overlay.overrides, key)) instance[key] = structuredClone(overlay.overrides[key]);
      }
      instance.locations = [{ displayName: instance.location.displayName }];
      instance.type = 'exception';
    }
    if (window && !(instance.start.dateTime < window.end.dateTime
        && instance.end.dateTime > window.start.dateTime)) continue;
    instances.push({ ordinal, event: instance });
  }
  instances.sort((left, right) => left.event.start.dateTime < right.event.start.dateTime ? -1
    : left.event.start.dateTime > right.event.start.dateTime ? 1 : left.ordinal - right.ordinal);
  return instances.map(instance => instance.event);
}
