// BC0.1: bounded JSON Bcc policy, not observed Graph behavior or confidentiality.
import { FIELDS as PREDECESSOR_FIELDS, PATCH_FIELDS as PREDECESSOR_PATCH_FIELDS,
  PROFILE as PREDECESSOR_PROFILE } from '../backend-v0.5/profile.mjs';

export { ATTACHMENT_FIELDS, CREATE_FIELDS, LIMITS, METHODS, SCOPES } from '../backend-v0.5/profile.mjs';
export const PROFILE = Object.freeze({ ...PREDECESSOR_PROFILE, version: '0.6.0' });
export const FIELDS = Object.freeze([...PREDECESSOR_FIELDS, 'bccRecipients']);
export const CREATE_OPTIONAL_FIELDS = Object.freeze(['bccRecipients']);
export const PATCH_FIELDS = Object.freeze([...PREDECESSOR_PATCH_FIELDS, 'bccRecipients']);
