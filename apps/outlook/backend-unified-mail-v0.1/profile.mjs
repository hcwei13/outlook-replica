// UM-C1.0: one LOCAL mail/MIME/query/search/folder state; no observed Graph claim.
import { FIELDS as MQF_FIELDS, PROFILE as MQF_PROFILE } from '../backend-mqf-v0.1/profile.mjs';

export { ATTACHMENT_FIELDS, CREATE_FIELDS, CREATE_OPTIONAL_FIELDS,
  FOLDER_FIELDS, LIMITS, METHODS, MIME_LIMITS, PATCH_FIELDS, SCOPES } from '../backend-mqf-v0.1/profile.mjs';

export const FIELDS = Object.freeze([...MQF_FIELDS, 'sentDateTime']);
export const SEED_SCHEMA = 'UM-C1.0';
export const PROFILE = Object.freeze({ ...MQF_PROFILE,
  id: 'outlook.unified-mail.local', version: '0.1',
});
