// MQF-C1.0: one LOCAL mail/MIME/query/folder state, not observed Graph behavior.
import { PROFILE as PREDECESSOR_PROFILE } from '../backend-folders-v0.1/profile.mjs';

export { ATTACHMENT_FIELDS, CREATE_FIELDS, CREATE_OPTIONAL_FIELDS, FIELDS,
  FOLDER_FIELDS, LIMITS, METHODS, PATCH_FIELDS, SCOPES } from '../backend-folders-v0.1/profile.mjs';
export { MIME_LIMITS } from '../backend-v0.8/profile.mjs';

export const SEED_SCHEMA = 'MQF-C1.0';
export const PROFILE = Object.freeze({ ...PREDECESSOR_PROFILE,
  version: '0.9.0', adapterId: 'app-replica.outlook-unified-adapter', adapterVersion: '0.2.0',
});
