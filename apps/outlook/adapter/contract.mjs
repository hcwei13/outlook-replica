// Project-owned wrapper contract, not a Microsoft MCP catalog or Graph schema.
export const ADAPTER = Object.freeze({
  id: 'app-replica.outlook-graph-mail',
  version: '0.1.0',
  graphOrigin: 'https://graph.microsoft.com',
  graphVersion: '/v1.0',
});

export const PATTERNS = Object.freeze({
  // The final assertion is an absolute end, including when input ends in LF.
  id: '^[^\\u0000-\\u001f\\u007f]+(?![\\s\\S])',
  query: "^(?!\\?)(?:[A-Za-z0-9._~!$&'()*+,;=:@/?-]|%[0-9A-Fa-f]{2})*(?![\\s\\S])",
  requestHeader: '^(?:[Pp][Rr][Ee][Ff][Ee][Rr]|[Aa][Cc][Cc][Ee][Pp][Tt])(?![\\s\\S])',
  headerName: "^[!#$%&'*+.^_`|~0-9A-Za-z-]+(?![\\s\\S])",
  headerValue: '^[\\t\\x20-\\x7e\\x80-\\xff]*(?![\\s\\S])',
});

function freezeTree(value) {
  if (value && typeof value === 'object') {
    for (const child of Object.values(value)) freezeTree(child);
    Object.freeze(value);
  }
  return value;
}

function objectSchema(properties, required = [], constraints = {}) {
  return { type: 'object', properties, required, additionalProperties: false, ...constraints };
}

const idSchema = {
  type: 'string', minLength: 1, pattern: PATTERNS.id, not: { enum: ['.', '..'] },
  description: 'Case-sensitive opaque ID, encoded as one URI segment. No trimming or ID translation.',
};
const querySchema = {
  type: 'string', pattern: PATTERNS.query,
  description: 'Already percent-encoded query component, without a leading ?. Preserved verbatim; OData semantics are evaluated by the backend.',
};
const requestHeaders = {
  type: 'array',
  description: 'Ordered Prefer/Accept headers only; duplicates and casing are preserved. No implicit ImmutableId preference.',
  items: objectSchema({
    name: { type: 'string', pattern: PATTERNS.requestHeader },
    value: { type: 'string', pattern: PATTERNS.headerValue },
  }, ['name', 'value']),
};
const responseHeaders = {
  type: 'array',
  items: objectSchema({
    name: { type: 'string', pattern: PATTERNS.headerName },
    value: { type: 'string', pattern: PATTERNS.headerValue },
  }, ['name', 'value']),
};
const outputSchema = objectSchema({
  kind: { type: 'string', enum: ['http'] },
  status: { type: 'integer', minimum: 100, maximum: 599 },
  headers: responseHeaders,
  body: {
    description: 'null means transport-declared absent body; empty data is zero bytes, not JSON null. UTF-8 includes any BOM; otherwise bytes are base64.',
    anyOf: [
      { type: 'null' },
      objectSchema({
        encoding: { type: 'string', enum: ['utf8', 'base64'] },
        data: { type: 'string' },
      }, ['encoding', 'data']),
    ],
  },
}, ['kind', 'status', 'headers', 'body']);

const json = ['application/json'];
const jsonOrMime = ['application/json', 'text/plain'];
const definitions = [
  ['mail.list', 'GET', '/me/messages', [], 'List messages; query and next_link are mutually exclusive.', 'Mail.ReadBasic'],
  ['mail.folder_list', 'GET', '/me/mailFolders/{folder_id}/messages', [], 'List messages in one folder; query and next_link are mutually exclusive.', 'Mail.ReadBasic'],
  ['mail.get', 'GET', '/me/messages/{message_id}', [], 'Read a message; format mime selects /$value.', 'Mail.ReadBasic'],
  ['mail.create_draft', 'POST', '/me/messages', jsonOrMime, 'Create a draft, not a sent message.', 'Mail.ReadWrite'],
  ['mail.update', 'PATCH', '/me/messages/{message_id}', json, 'Update supplied fields only; backend applies draft and permission rules.', 'Mail.ReadWrite'],
  ['mail.send_draft', 'POST', '/me/messages/{message_id}/send', [], 'Send an existing draft. 202 is acceptance, not delivery confirmation.', 'Mail.Send'],
  ['mail.send', 'POST', '/me/sendMail', jsonOrMime, 'Send JSON or base64 MIME. 202 is acceptance, not delivery confirmation.', 'Mail.Send'],
  ['mail.delete', 'DELETE', '/me/messages/{message_id}', [], 'Delete a message. 204 does not prove permanent deletion or subsequent 404.', 'Mail.ReadWrite'],
  ['mail.reply', 'POST', '/me/messages/{message_id}/reply', jsonOrMime, 'Reply to a message. 202 is acceptance, not delivery confirmation.', 'Mail.Send'],
  ['mail.move', 'POST', '/me/messages/{message_id}/move', json, 'Move within the bound mailbox; ordinary IDs need not remain stable.', 'Mail.ReadWrite'],
];

export const OPERATIONS = freezeTree(definitions.map(([id, method, path, bodyTypes, description, permission]) => {
  const properties = {};
  const required = [];
  for (const key of ['folder_id', 'message_id']) {
    if (path.includes(`{${key}}`)) {
      properties[key] = idSchema;
      required.push(key);
    }
  }
  const collection = id === 'mail.list' || id === 'mail.folder_list';
  if (method === 'GET') properties.query = querySchema;
  if (collection) {
    properties.next_link = {
      type: 'string', minLength: 1,
      description: 'Complete Graph v1.0 nextLink, restricted to the exact same /me collection path. Query bytes are not parsed or rewritten; other aliases/origins are unsupported.',
    };
  }
  if (id === 'mail.get') {
    properties.format = { type: 'string', enum: ['json', 'mime'], description: 'Omitted means json; does not parse the returned body.' };
  }
  properties.headers = requestHeaders;
  if (bodyTypes.length) {
    properties.body = objectSchema({
      content_type: { type: 'string', enum: bodyTypes },
      text: {
        type: 'string',
        description: 'Well-formed Unicode encoded once as UTF-8. Raw JSON text (including invalid JSON for negative probes), or already-base64 MIME for text/plain. Never parsed, defaulted or re-encoded as JSON.',
      },
    }, ['content_type', 'text']);
    required.push('body');
  }
  return {
    id, method, path, bodyTypes, collection, leastDelegatedPermission: permission,
    tool: {
      name: `outlook_${id.replaceAll('.', '_')}`,
      description,
      inputSchema: objectSchema(properties, required, collection ? { not: { required: ['query', 'next_link'] } } : {}),
      outputSchema,
      annotations: { readOnlyHint: method === 'GET', destructiveHint: method !== 'GET', openWorldHint: true },
    },
  };
}));

// Detached copies prevent a client from changing the next listing or validation.
export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
