import { OPERATIONS as CALENDAR_OPERATIONS } from '../adapter-recurrence-v0.5/contract.mjs';
import { ADAPTER as PREDECESSOR_ADAPTER, OPERATIONS as PREDECESSOR_OPERATIONS,
  MAIL_TOOL_NAMES, CONTACT_TOOL_NAMES, FOLDER_TOOL_NAMES } from '../unified-v0.2/contract.mjs';

export { MAIL_TOOL_NAMES, CONTACT_TOOL_NAMES, FOLDER_TOOL_NAMES };
export const ADAPTER = Object.freeze({ ...PREDECESSOR_ADAPTER, version: '0.3.0' });
export const CALENDAR_TOOL_NAMES = Object.freeze([
  'outlook_event_list', 'outlook_event_get', 'outlook_event_create',
  'outlook_event_update', 'outlook_event_delete', 'outlook_event_instances',
]);

const descriptions = Object.freeze({
  outlook_event_list: 'List stored single events and series masters under synthetic UC-C1 bounded UTC/NY recurrence; expanded children are available through instances.',
  outlook_event_get: 'Get a stored event or live occurrence/exception under synthetic UC-C1 bounded UTC/NY recurrence; cancelled children are unavailable.',
  outlook_event_create: 'Create a synthetic UC-C1 UTC single event or finite numbered UTC/NY recurring master under the bounded supported rules; not a meeting invitation.',
  outlook_event_update: 'Update a synthetic UC-C1 single event, master text or live occurrence/exception; child time changes require both UTC endpoints and retain originalStart.',
  outlook_event_delete: 'Delete a synthetic UC-C1 single/master event or cancel a live child; master deletion removes all its exception and cancellation overlays.',
  outlook_event_instances: 'List synthetic UC-C1 bounded UTC/NY occurrences and exceptions, applying overrides and cancellations before effective-window filtering; no arbitrary zones or rules.',
});

function select(source, names, describe = false) {
  const byName = new Map(source.map(operation => [operation.tool.name, operation]));
  if (byName.size !== source.length) throw new TypeError('Duplicate source tool definition.');
  return names.map(name => {
    const operation = byName.get(name);
    if (!operation) throw new TypeError('Missing selected tool definition.');
    if (!describe) return operation;
    return Object.freeze({ ...operation,
      tool: Object.freeze({ ...operation.tool, description: descriptions[name] }) });
  });
}

// First30 retain exact identities/order; only six explicitly selected events are
// reachable. Historical contacts in the recurrence adapter are never inherited.
export const OPERATIONS = Object.freeze([
  ...select(PREDECESSOR_OPERATIONS, [...MAIL_TOOL_NAMES, ...CONTACT_TOOL_NAMES, ...FOLDER_TOOL_NAMES]),
  ...select(CALENDAR_OPERATIONS, CALENDAR_TOOL_NAMES, true),
]);

export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
