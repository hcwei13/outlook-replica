import { Buffer } from 'node:buffer';
import { createHash } from 'node:crypto';
import { RULE_TEXT } from './timezone-rules.mjs';
import { ordinaryRecord, denseArray } from '../cc-common-v0.1/data.mjs';
import { PROFILE, RECURRENCE_LIMITS } from './profile.mjs';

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
    && (value.timeZone === 'UTC' || value.timeZone === 'America/New_York')
    && typeof value.dateTime === 'string');
  const match = datePattern.exec(value.dateTime);
  requireModeled(match !== null);
  const [year, month, day, hour, minute, second] = match.slice(1).map(Number);
  requireModeled(year >= 1 && month >= 1 && month <= 12 && day >= 1
    && hour <= 23 && minute <= 59 && second <= 59);
  requireModeled(day <= daysInMonth(year, month));
  return { dateTime: value.dateTime, timeZone: value.timeZone };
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

function utcRecurrenceValue(value, start, end) {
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

function expandUtcInstances(master, window) {
  const instances = [];
  const offsets = occurrenceOffsets(master.recurrence, master.start);
  for (let index = 0; index < offsets.length; index += 1) {
    const ordinal = index + 1;
    const offset = offsets[index];
    const start = shiftedTime(master.start, offset);
    const end = shiftedTime(master.end, offset);
    if (window && !(start.dateTime < window.end.dateTime && end.dateTime > window.start.dateTime)) continue;
    instances.push({
      id: master.id + '-o-' + ordinal, subject: master.subject, body: { ...master.body },
      start, end, location: { ...master.location },
      locations: [{ displayName: master.location.displayName }],
      type: 'occurrence', isAllDay: false, isDraft: false, isOnlineMeeting: false,
      attendees: [], recurrence: null, seriesMasterId: master.id,
    });
  }
  // Selected UTC dates make start times strictly increasing; there are
  // no equal-start ties needing an additional ordinal-ID comparison.
  return instances;
}

// Manual CR-TZ1-TABLE-001 projection of declared IANA 2024b; not live tzdata.
// Called exactly once by each backend factory, before any domain is published.
function verifiedRules() {
  const pin = PROFILE.rulePin;
  requireModeled(ordinaryRecord(pin, { required: ['id', 'sha256', 'bytes'] })
    && pin.id === 'TZ-R1-NY-2024b-2026-2028-001' && pin.bytes === 376
    && pin.sha256 === '94d95706b15e50562a5842bb7dc9a130c060da9ebe6022dfe696a305533518e0');
  requireModeled(typeof RULE_TEXT === 'string' && RULE_TEXT.length <= 1024);
  const length = Buffer.byteLength(RULE_TEXT, 'utf8');
  requireModeled(length <= 1024 && length === pin.bytes);
  requireModeled(createHash('sha256').update(RULE_TEXT, 'utf8').digest('hex') === pin.sha256);
  // No parse is reachable until the exact length and digest have matched.
  const rules = JSON.parse(RULE_TEXT);
  const keys = ['id', 'zone', 'sourceRelease', 'local', 'offsets', 'segments'];
  requireModeled(ordinaryRecord(rules, { required: keys })
    && Object.keys(rules).every((key, index) => key === keys[index])
    && rules.id === pin.id && rules.zone === 'America/New_York' && rules.sourceRelease === '2024b');
  function exactIntegers(actual, expected) {
    return denseArray(actual, expected.length) && actual.length === expected.length
      && actual.every((value, index) => Number.isSafeInteger(value) && value === expected[index]);
  }
  requireModeled(exactIntegers(rules.local, [1767225600, 1861920000])
    && exactIntegers(rules.offsets, [-18000, -14400])
    && denseArray(rules.segments, 7) && rules.segments.length === 7);
  const rows = [
    [1767240000, 1772953200, -18000], [1772953200, 1793512800, -14400],
    [1793512800, 1805007600, -18000], [1805007600, 1825567200, -14400],
    [1825567200, 1836457200, -18000], [1836457200, 1857016800, -14400],
    [1857016800, 1861938000, -18000],
  ];
  for (let index = 0; index < 7; index += 1) {
    const row = rules.segments[index];
    requireModeled(exactIntegers(row, rows[index]) && row[0] < row[1]
      && (index === 0 || rules.segments[index - 1][1] === row[0]));
    Object.freeze(row);
  }
  requireModeled(rules.segments[0][0] === 1767240000 && rules.segments[6][1] === 1861938000
    && JSON.stringify(rules) + '\n' === RULE_TEXT);
  Object.freeze(rules.local);
  Object.freeze(rules.offsets);
  Object.freeze(rules.segments);
  return Object.freeze(rules);
}

// Gregorian civil coordinate, with the Unix epoch's day origin, without a
// machine-local Date conversion. Inputs already passed canonical timeValue.
function civilSeconds(value) {
  const text = value.dateTime;
  const year = Number(text.slice(0, 4));
  const month = Number(text.slice(5, 7));
  const day = Number(text.slice(8, 10));
  const prior = year - 1;
  const monthDays = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334];
  const leapDay = month > 2 && daysInMonth(year, 2) === 29 ? 1 : 0;
  const days = 365 * prior + Math.floor(prior / 4) - Math.floor(prior / 100)
    + Math.floor(prior / 400) + monthDays[month - 1] + leapDay + day - 1 - 719162;
  return days * 86400 + Number(text.slice(11, 13)) * 3600
    + Number(text.slice(14, 16)) * 60 + Number(text.slice(17, 19));
}

// Two offset probes, seven intervals each: gap=0, unique=1, fold=2.
// Neither gaps nor folds receive a choice, clamp, skip, or fallback.
function resolveLocal(rules, local) {
  requireModeled(Number.isSafeInteger(local) && local >= rules.local[0] && local < rules.local[1]);
  let matches = 0;
  let resolved;
  let resolvedOffset;
  for (const offset of rules.offsets) {
    const utc = local - offset;
    requireModeled(utc >= rules.segments[0][0] && utc < rules.segments[6][1]);
    for (const [lower, upper, segmentOffset] of rules.segments) {
      if (utc >= lower && utc < upper && segmentOffset === offset && utc + offset === local) {
        matches += 1;
        resolved = utc;
        resolvedOffset = offset;
      }
    }
  }
  requireModeled(matches === 1);
  return { utc: resolved, offset: resolvedOffset };
}

function utcTime(seconds) {
  return { dateTime: new Date(seconds * 1000).toISOString().slice(0, 19) + '.0000000', timeZone: 'UTC' };
}

// Exactly N required slots; both ORIGINAL civil endpoints receive the same
// day shift. There is no post-N inspection and no query-based early stop.
function visitZonedSlots(rules, recurrence, start, end, visit) {
  const originalStart = civilSeconds(start);
  const originalEnd = civilSeconds(end);
  for (let index = 0; index < recurrence.range.numberOfOccurrences; index += 1) {
    const shift = index * recurrence.pattern.interval * 86400;
    const localStart = originalStart + shift;
    const localEnd = originalEnd + shift;
    const startInstant = resolveLocal(rules, localStart);
    const endInstant = resolveLocal(rules, localEnd);
    const civilDuration = localEnd - localStart;
    const elapsed = endInstant.utc - startInstant.utc;
    requireModeled(civilDuration > 0 && civilDuration <= 86400 && elapsed > 0 && elapsed <= 86400
      && elapsed === civilDuration - (endInstant.offset - startInstant.offset));
    if (visit) visit(startInstant.utc, endInstant.utc, index + 1);
  }
}

function zonedRecurrenceValue(rules, value, start, end) {
  requireModeled(ordinaryRecord(value, { required: ['pattern', 'range'] })
    && ordinaryRecord(value.pattern, { required: ['type', 'interval'] })
    && ordinaryRecord(value.range, {
      required: ['type', 'startDate', 'numberOfOccurrences', 'recurrenceTimeZone'],
    }));
  const { pattern, range } = value;
  requireModeled(pattern.type === 'daily' && Number.isInteger(pattern.interval)
    && pattern.interval >= 1 && pattern.interval <= RECURRENCE_LIMITS.interval
    && range.type === 'numbered' && range.startDate === start.dateTime.slice(0, 10)
    && range.recurrenceTimeZone === rules.zone && Number.isInteger(range.numberOfOccurrences)
    && range.numberOfOccurrences >= 2 && range.numberOfOccurrences <= RECURRENCE_LIMITS.occurrences);
  const normalized = {
    pattern: { type: 'daily', interval: pattern.interval },
    range: { type: 'numbered', startDate: range.startDate,
      numberOfOccurrences: range.numberOfOccurrences, recurrenceTimeZone: rules.zone },
  };
  visitZonedSlots(rules, normalized, start, end);
  return normalized;
}

// The verified decoded table is captured privately, never returned or injected
// through backend configuration. Exposed helpers cannot replace that table.
export function createRecurrenceContext() {
  const rules = verifiedRules();
  return Object.freeze({
    recurrenceValue(value, start, end) {
      requireModeled(start.timeZone === end.timeZone);
      return start.timeZone === 'UTC'
        ? utcRecurrenceValue(value, start, end) : zonedRecurrenceValue(rules, value, start, end);
    },
    expandInstances(master, window) {
      if (master.start.timeZone === 'UTC') return expandUtcInstances(master, window);
      const instances = [];
      visitZonedSlots(rules, master.recurrence, master.start, master.end, (startUtc, endUtc, ordinal) => {
        const start = utcTime(startUtc);
        const end = utcTime(endUtc);
        if (window && !(start.dateTime < window.end.dateTime && end.dateTime > window.start.dateTime)) return;
        instances.push({
          id: master.id + '-o-' + ordinal, subject: master.subject, body: { ...master.body },
          start, end, location: { ...master.location },
          locations: [{ displayName: master.location.displayName }],
          type: 'occurrence', isAllDay: false, isDraft: false, isOnlineMeeting: false,
          attendees: [], recurrence: null, seriesMasterId: master.id,
        });
      });
      // Positive daily civil shifts and the fixed offsets make starts strictly
      // increasing, so emitted ordinal order is also the required start/ID order.
      return instances;
    },
  });
}
