export const PROFILE = Object.freeze({
  id: 'app-replica.outlook-contacts-state',
  version: '0.2.0-patch.1',
  synthetic: true,
});

export const LIMITS = Object.freeze({
  requestBytes: 65536,
  jsonDepth: 8,
  contactBytes: 16384,
  contacts: 128,
  stateBytes: 98304,
  history: 256,
  historyBytes: 16777216,
  snapshots: 16,
  snapshotBytes: 1572864,
  lastId: 999999999999,
});

export const BINDING_FIELDS = Object.freeze(['principal_id', 'tenant_id', 'mailbox_id']);
export const WRITABLE_FIELDS = Object.freeze([
  'displayName', 'givenName', 'surname', 'companyName', 'department', 'jobTitle',
  'mobilePhone', 'personalNotes', 'emailAddresses',
]);
export const CONTACT_FIELDS = Object.freeze(['id', 'parentFolderId', ...WRITABLE_FIELDS]);
