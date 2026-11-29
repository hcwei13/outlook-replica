// MA-C1.2: bounded synthetic local mail actions, not observed Graph behavior.
import { PROFILE as BASE, FIELDS as BASE_FIELDS, METHODS as BASE_METHODS } from '../backend-unified-mail-v0.1/profile.mjs';
export { ATTACHMENT_FIELDS, CREATE_FIELDS, CREATE_OPTIONAL_FIELDS,
  FOLDER_FIELDS, LIMITS, MIME_LIMITS, PATCH_FIELDS, SCOPES
} from '../backend-unified-mail-v0.1/profile.mjs';
export const FIELDS = Object.freeze([...BASE_FIELDS, 'conversationId']);
export const METHODS = Object.freeze({ ...BASE_METHODS,
  'mail.reply_all': 'POST', 'mail.forward': 'POST', 'mail.copy': 'POST',
});
export const SEED_SCHEMA = 'MA-C1.2';
export const PROFILE = Object.freeze({ ...BASE, id: 'outlook.unified-mail-actions.local', version: '0.1' });
export const UP = Object.freeze({
  minimum: 4194304, maximum: 8388608, chunk: 131072, partitions: 128,
  active: 2, sessions: 64, connections: 64, lifetime: 3600000,
  payload: 67108864, logical: 1073741824, metadata: 2097152,
  events: 16384, history: 16777216, eventCredit: 1024,
  terminalCredit: 49152, maintenanceCredit: 4096,
  snapshots: 32, snapshotBytes: 8388608,
});
export const TUPLE_FIELDS = Object.freeze(['generation', 'mailRevision', 'uploadRevision', 'clockRevision', 'epoch']);
