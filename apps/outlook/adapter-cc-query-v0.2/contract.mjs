import { ADAPTER as ORIGINAL_ADAPTER, OPERATIONS as ORIGINAL_OPERATIONS, PATTERNS } from '../adapter-cc-v0.1/contract.mjs';
import { CONTACT_FIELDS, FILTER_FIELDS, FILTER_OPERATORS, LIMITS, ORDERS } from '../contacts-query-v0.2/profile.mjs';

export { PATTERNS };
export const ADAPTER = Object.freeze({ ...ORIGINAL_ADAPTER, version: '0.2.0-contact-query.1' });

function freezeTree(value) {
  if (value && typeof value === 'object' && !Object.isFrozen(value)) {
    for (const child of Object.values(value)) freezeTree(child);
    Object.freeze(value);
  }
  return value;
}

// Preserve the other nine operation definitions by identity, not just by name.
export const OPERATIONS = freezeTree(ORIGINAL_OPERATIONS.map(operation => {
  if (operation.id !== 'contact.list') return operation;
  return { ...operation, tool: { ...operation.tool,
    description: 'List contacts with bounded local CQ2-0.1 filter, order, field selection and offset pages; not Graph fidelity.',
    inputSchema: {
      type: 'object', properties: {
        query: { type: 'object', properties: {
          $select: { type: 'array', items: { type: 'string', enum: [...CONTACT_FIELDS] },
            minItems: 1, maxItems: CONTACT_FIELDS.length, uniqueItems: true },
          $filter: { type: 'object', properties: {
            field: { type: 'string', enum: [...FILTER_FIELDS] },
            op: { type: 'string', enum: [...FILTER_OPERATORS] },
            value: { type: 'string', minLength: 0, maxLength: LIMITS.filterScalars },
          }, required: ['field', 'op', 'value'], additionalProperties: false },
          $orderby: { type: 'string', enum: [...ORDERS] },
          $top: { type: 'integer', minimum: 0, maximum: 128 },
          $skip: { type: 'integer', minimum: 0, maximum: 128 },
        }, required: [], additionalProperties: false },
      }, required: [], additionalProperties: false,
    },
  } };
}));

export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
