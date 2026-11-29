import {
  ADAPTER as CC_ADAPTER, OPERATIONS as CC_OPERATIONS, PATTERNS as CC_PATTERNS,
} from '../adapter-cc-v0.1/contract.mjs';

export const ADAPTER = Object.freeze({ ...CC_ADAPTER, version: '0.2.0-recurrence.1' });
export const PATTERNS = Object.freeze({
  ...CC_PATTERNS,
  instancesEventId: '^[A-Za-z0-9_-]{1,128}(?![\\s\\S])',
  instancesDateTime: '^[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}\\.0000000(?![\\s\\S])',
});

function freezeTree(value) {
  if (value && typeof value === 'object' && !Object.isFrozen(value)) {
    for (const child of Object.values(value)) freezeTree(child);
    Object.freeze(value);
  }
  return value;
}

const timeSchema = {
  type: 'object',
  properties: {
    dateTime: { type: 'string', minLength: 27, maxLength: 27, pattern: PATTERNS.instancesDateTime },
    timeZone: { type: 'string', const: 'UTC' },
  },
  required: ['dateTime', 'timeZone'],
  additionalProperties: false,
};

const instances = freezeTree({
  id: 'event.instances', method: 'GET', idKey: 'event_id', hasId: true, hasBody: false,
  pattern: PATTERNS.instancesEventId, path: '/me/calendar/events',
  tool: {
    name: 'outlook_event_instances',
    description: 'List finite numbered UTC daily occurrences under the bounded local CR-ND1-0.1 contract.',
    inputSchema: {
      type: 'object',
      properties: {
        event_id: { type: 'string', minLength: 1, maxLength: 128, pattern: PATTERNS.instancesEventId },
        start: timeSchema,
        end: timeSchema,
      },
      required: ['event_id', 'start', 'end'],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, openWorldHint: true },
  },
});

// Preserve the ten predecessor operation and tool objects by identity.
export const OPERATIONS = Object.freeze([...CC_OPERATIONS, instances]);

export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
