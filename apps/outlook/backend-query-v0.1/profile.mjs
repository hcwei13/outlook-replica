// QUERY-0.1: finite collection queries over the unchanged D026 state schema.
import { PROFILE as PREDECESSOR_PROFILE } from '../backend-v0.7/profile.mjs';

export { ATTACHMENT_FIELDS, CREATE_FIELDS, CREATE_OPTIONAL_FIELDS, FIELDS, LIMITS, METHODS, PATCH_FIELDS, SCOPES } from '../backend-v0.7/profile.mjs';
export const PROFILE = Object.freeze({ ...PREDECESSOR_PROFILE, version: '0.7.1-query.1' });
