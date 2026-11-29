import {
  ADAPTER as PREDECESSOR_ADAPTER, OPERATIONS as PREDECESSOR_OPERATIONS, PATTERNS,
} from '../adapter-recurrence-v0.3/contract.mjs';

export { PATTERNS };
export const ADAPTER = Object.freeze({ ...PREDECESSOR_ADAPTER, version: '0.5.0-recurrence.1' });

const predecessorInstances = PREDECESSOR_OPERATIONS[10];
const instances = Object.freeze({
  ...predecessorInstances,
  tool: Object.freeze({
    ...predecessorInstances.tool,
    description: 'List finite numbered UTC daily/weekly/absoluteMonthly/absoluteYearly occurrences under the bounded local CR-NY1-0.1 contract.',
  }),
});

// The first ten definitions/tools retain identity. Only instances metadata is
// replaced; its already-frozen schema, annotations and wire fields are reused.
export const OPERATIONS = Object.freeze([...PREDECESSOR_OPERATIONS.slice(0, 10), instances]);

export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
