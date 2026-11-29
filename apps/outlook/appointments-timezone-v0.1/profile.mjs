export const PROFILE = Object.freeze({
  id: 'app-replica.outlook-appointments-state',
  version: '0.6.0-timezone.1',
  synthetic: true,
  rulePin: Object.freeze({
    id: 'TZ-R1-NY-2024b-2026-2028-001',
    sha256: '94d95706b15e50562a5842bb7dc9a130c060da9ebe6022dfe696a305533518e0',
    bytes: 376,
  }),
});

export const LIMITS = Object.freeze({
  requestBytes: 65536,
  jsonDepth: 8,
  events: 64,
  stateBytes: 262144,
  history: 256,
  historyBytes: 4194304,
  snapshots: 32,
  snapshotBytes: 4194304,
  lastId: Number.MAX_SAFE_INTEGER - 1,
});

export const BINDING_FIELDS = Object.freeze(['principal_id', 'tenant_id', 'mailbox_id', 'calendar_id']);
export const WRITABLE_FIELDS = Object.freeze(['subject', 'body', 'start', 'end', 'location']);
export const EVENT_FIELDS = Object.freeze([
  'id', ...WRITABLE_FIELDS, 'locations', 'type', 'isAllDay', 'isDraft',
  'isOnlineMeeting', 'attendees', 'recurrence',
]);

export const MASTER_WRITABLE_FIELDS = Object.freeze(['subject', 'body', 'location']);
export const RECURRENCE_LIMITS = Object.freeze({
  interval: 7, monthlyInterval: 12, monthlyCandidates: 121,
  yearlyInterval: 12, yearlyCandidates: 121, occurrences: 16, windowDays: 112,
});
