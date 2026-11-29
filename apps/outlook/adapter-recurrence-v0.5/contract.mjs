import {
  ADAPTER as PREDECESSOR_ADAPTER, OPERATIONS as PREDECESSOR_OPERATIONS, PATTERNS,
} from '../adapter-recurrence-v0.4/contract.mjs';

export { PATTERNS };
export const ADAPTER = Object.freeze({ ...PREDECESSOR_ADAPTER, version: '0.6.0-recurrence.1' });

const descriptions = new Map([
  ['event.get', 'Get a stored single/master event or live occurrence/exception under the bounded local CR-NE1-0.1 contract.'],
  ['event.update', 'Update a stored single event, master text, or live occurrence/exception under the bounded local CR-NE1-0.1 contract; occurrence time changes require both start and end.'],
  ['event.delete', 'Delete a stored single/master event or cancel a live occurrence/exception under the bounded local CR-NE1-0.1 contract; master deletion removes its overlays, and cancelled children reject further item operations.'],
  ['event.instances', 'List live finite numbered UTC daily/weekly/absoluteMonthly/absoluteYearly occurrences and exceptions with stable IDs and originalStart, applying overrides and omitting cancellations before window filtering, under the bounded local CR-NE1-0.1 contract.'],
]);

// Seven definitions/tools retain identity. The four replaced entries retain
// every wire field and their already-frozen schema and annotation identities.
export const OPERATIONS = Object.freeze(PREDECESSOR_OPERATIONS.map(function describe(operation) {
  const description = descriptions.get(operation.id);
  if (description === undefined) return operation;
  return Object.freeze({
    ...operation,
    tool: Object.freeze({ ...operation.tool, description }),
  });
}));

export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
