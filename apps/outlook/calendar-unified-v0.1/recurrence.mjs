// Compose immutable predecessor algorithms, not predecessor state owners.
import {
  childTimePair, recurrenceValue as utcRecurrenceValue, instancesTarget,
  expandInstances as expandUtcOriginals,
} from '../appointments-recurrence-v0.5/recurrence.mjs';
import {
  timeValue, createRecurrenceContext as createZonedContext,
} from '../appointments-timezone-v0.1/recurrence.mjs';
import { PROFILE as ZONED_PROFILE } from '../appointments-timezone-v0.1/profile.mjs';
import { PROFILE, WRITABLE_FIELDS } from './profile.mjs';

export { timeValue, childTimePair, instancesTarget };

export function createRecurrenceContext() {
  const pin = PROFILE.rulePin;
  if (pin.id !== ZONED_PROFILE.rulePin.id || pin.sha256 !== ZONED_PROFILE.rulePin.sha256
      || pin.bytes !== ZONED_PROFILE.rulePin.bytes) throw new TypeError();
  // Verifies the pinned rule payload before parsing it, once per factory.
  const zoned = createZonedContext();
  return Object.freeze({
    recurrenceValue(value, start, end) {
      if (start.timeZone !== end.timeZone) throw new TypeError();
      return start.timeZone === 'UTC'
        ? utcRecurrenceValue(value, start, end) : zoned.recurrenceValue(value, start, end);
    },
    expandInstances(master, window, slotIndex) {
      // No window or stored overlay enters either original expansion. UTC's
      // inherited overlay loop sees no index, so applies no override/tombstone.
      const originals = master.start.timeZone === 'UTC'
        ? expandUtcOriginals(master)
        : zoned.expandInstances(master).map(child => ({
          ...child, originalStart: { ...child.start },
        }));
      const effective = [];
      for (let index = 0; index < originals.length; index += 1) {
        const ordinal = index + 1;
        const child = originals[index];
        const overlay = slotIndex?.get(ordinal);
        if (overlay?.kind === 'cancelled') continue;
        if (overlay?.kind === 'override') {
          for (const key of WRITABLE_FIELDS) {
            if (Object.hasOwn(overlay.overrides, key)) {
              child[key] = structuredClone(overlay.overrides[key]);
            }
          }
          child.locations = [{ displayName: child.location.displayName }];
          child.type = 'exception';
        }
        if (window && !(child.start.dateTime < window.end.dateTime
            && child.end.dateTime > window.start.dateTime)) continue;
        effective.push({ ordinal, child });
      }
      effective.sort((left, right) => left.child.start.dateTime < right.child.start.dateTime ? -1
        : left.child.start.dateTime > right.child.start.dateTime ? 1 : left.ordinal - right.ordinal);
      return effective.map(entry => entry.child);
    },
  });
}
