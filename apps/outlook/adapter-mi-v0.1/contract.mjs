const freeze = value => {
  if (value && typeof value === 'object') {
    for (const child of Object.values(value)) freeze(child);
    Object.freeze(value);
  }
  return value;
};

export const ADAPTER = freeze({
  id: 'app-replica.outlook-mi-adapter', version: '0.1.0',
  collection: '/local/mi1/meetings', qualification: 'synthetic_local_unqualified',
});

const objectSchema = properties => ({
  type: 'object', properties, required: Object.keys(properties), additionalProperties: false,
});
const idSchema = {
  type: 'string', minLength: 1, maxLength: 128,
  pattern: '^[A-Za-z0-9_-]{1,128}(?![\\s\\S])',
};
const rawSchema = objectSchema({
  content_type: { type: 'string', const: 'application/json' },
  text: { type: 'string', minLength: 1, maxLength: 65536,
    description: 'Raw JSON text, at most 65536 UTF-8 bytes; encoded once without parsing or rewriting.' },
});
const headerSchema = objectSchema({
  name: { type: 'string', const: 'Content-Type' },
  value: { type: 'string', const: 'application/json' },
});
const outputSchema = status => objectSchema({
  kind: { type: 'string', const: 'http' },
  status: { type: 'integer', const: status },
  headers: status === 202 ? { type: 'array', maxItems: 0 }
    : { type: 'array', minItems: 1, maxItems: 1, items: headerSchema },
  body: objectSchema({
    encoding: { type: 'string', const: 'utf8' },
    data: status === 202 ? { type: 'string', const: '' }
      : { type: 'string', minLength: 1, maxLength: 131072 },
  }),
});

export const OPERATIONS = freeze([
  ['list', 'GET', false, false, 200],
  ['get', 'GET', true, false, 200],
  ['invite', 'POST', false, true, 201],
  ['update', 'PATCH', true, true, 200],
  ['cancel', 'POST', true, true, 202],
  ['accept', 'POST', true, true, 202],
  ['tentative', 'POST', true, true, 202],
  ['decline', 'POST', true, true, 202],
].map(([action, method, hasId, hasBody, status]) => {
  const properties = {};
  if (hasId) properties.meeting_id = idSchema;
  if (hasBody) properties.body = rawSchema;
  const suffix = ['cancel', 'accept', 'tentative', 'decline'].includes(action) ? '/' + action : '';
  return {
    id: 'meeting.' + action, method,
    path: ADAPTER.collection + (hasId ? '/{meeting_id}' : '') + suffix,
    hasId, hasBody, status,
    tool: {
      name: 'outlook_meeting_' + action,
      description: action + ' meeting data under the bounded local MI1-0.1 contract.',
      inputSchema: objectSchema(properties), outputSchema: outputSchema(status),
      annotations: { readOnlyHint: !hasBody, destructiveHint: hasBody, openWorldHint: false },
    },
  };
}));

export function listTools() {
  return { tools: OPERATIONS.map(operation => JSON.parse(JSON.stringify(operation.tool))) };
}
