// Explicit reconstruction supplement; not a captured or fidelity-qualified Graph server.
export const PROFILE = Object.freeze({
  id: 'app-replica.outlook-mail-state',
  version: '0.4.0',
  qualification: 'synthetic_partial_unqualified',
  adapterId: 'app-replica.outlook-graph-mail',
  adapterVersion: '0.3.0',
  changeKeyPrefix: 'ar.synthetic.',
  messageIdPrefix: 'ar.synthetic.message.',
  submissionIdPrefix: 'ar.synthetic.submission.',
});

export const FIELDS = Object.freeze([
  'id', 'parentFolderId', 'receivedDateTime', 'lastModifiedDateTime',
  'changeKey', 'isDraft', 'isRead', 'subject', 'toRecipients',
  'ccRecipients', 'replyTo', 'body', 'from',
]);

// Requiring explicit create values avoids inventing Graph omission defaults.
export const CREATE_FIELDS = Object.freeze([
  'subject', 'body', 'toRecipients', 'ccRecipients', 'replyTo', 'isRead',
]);
export const PATCH_FIELDS = CREATE_FIELDS;

export const METHODS = Object.freeze({
  'mail.list': 'GET',
  'mail.folder_list': 'GET',
  'mail.get': 'GET',
  'mail.create_draft': 'POST',
  'mail.update': 'PATCH',
  'mail.move': 'POST',
  'mail.send': 'POST',
  'mail.send_draft': 'POST',
  'mail.reply': 'POST',
  'mail.delete': 'DELETE',
});

export const SCOPES = Object.freeze([
  'Mail.Read', 'Mail.ReadWrite', 'Mail.ReadBasic', 'Mail.Send',
]);

// Local bounds, not Graph limits; no agent-controlled tuning.
export const LIMITS = Object.freeze({
  stateBytes: 1024 * 1024,
  patchBytes: 64 * 1024,
  bodyBytes: 32 * 1024,
  messages: 128,
  submissions: 64,
  folders: 64,
  recipients: 64,
  idBytes: 1024,
  subjectBytes: 4096,
  addressBytes: 1024,
  nameBytes: 1024,
  queryBytes: 4096,
  targetBytes: 8192,
  jsonDepth: 16,
  historyEvents: 128,
  historyBytes: 16 * 1024 * 1024,
  snapshots: 32,
  snapshotBytes: 8 * 1024 * 1024,
});
