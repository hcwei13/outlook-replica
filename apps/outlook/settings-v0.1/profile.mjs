export const PROFILE = Object.freeze({
  id: 'app-replica.outlook-mailbox-settings-state',
  version: '0.1.0',
  contractId: 'app-replica.outlook-mailbox-settings-bounded',
  contractVersion: '0.1.0',
  synthetic: true,
});

export const LIMITS = Object.freeze({
  bodyBytes: 65536, jsonDepth: 8, replyCodepoints: 4096, archiveCodepoints: 2048,
  bindingCodepoints: 256, history: 256, snapshots: 32, revision: Number.MAX_SAFE_INTEGER,
});

export const BINDING_FIELDS = Object.freeze(['principal_id', 'tenant_id', 'mailbox_id']);
export const SETTINGS_FIELDS = Object.freeze([
  'archiveFolder', 'automaticRepliesSetting', 'dateFormat', 'delegateMeetingMessageDeliveryOptions',
  'language', 'timeFormat', 'timeZone', 'userPurpose', 'workingHours',
]);
export const WRITABLE_FIELDS = Object.freeze(SETTINGS_FIELDS.filter(key => key !== 'archiveFolder' && key !== 'userPurpose'));
export const REPLY_FIELDS = Object.freeze([
  'externalAudience', 'externalReplyMessage', 'internalReplyMessage',
  'scheduledEndDateTime', 'scheduledStartDateTime', 'status',
]);
export const WEEKDAYS = Object.freeze(['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday']);
