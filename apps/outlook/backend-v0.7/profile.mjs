// JC0.1: bounded same-request JSON files, not observed Graph behavior.
import { LIMITS as PREDECESSOR_LIMITS, PROFILE as PREDECESSOR_PROFILE } from '../backend-v0.6/profile.mjs';

export { ATTACHMENT_FIELDS, CREATE_FIELDS, FIELDS, METHODS, PATCH_FIELDS, SCOPES } from '../backend-v0.6/profile.mjs';
export const PROFILE = Object.freeze({ ...PREDECESSOR_PROFILE, version: '0.7.0' });
export const CREATE_OPTIONAL_FIELDS = Object.freeze(['bccRecipients', 'attachments']);
export const LIMITS = Object.freeze({ ...PREDECESSOR_LIMITS, createRequestBytes: 131072 });
