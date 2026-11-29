// MIME-CANDIDATE-0.1: local finite MIME policy, not observed Graph behavior.
import { LIMITS as PREDECESSOR_LIMITS, PROFILE as PREDECESSOR_PROFILE } from '../backend-v0.7/profile.mjs';

export { ATTACHMENT_FIELDS, CREATE_FIELDS, CREATE_OPTIONAL_FIELDS, FIELDS, METHODS, PATCH_FIELDS, SCOPES } from '../backend-v0.7/profile.mjs';
export const PROFILE = Object.freeze({ ...PREDECESSOR_PROFILE, version: '0.8.0' });
export const LIMITS = PREDECESSOR_LIMITS;
export const MIME_LIMITS = Object.freeze({
  outer: 131072, decoded: 98304, rootHeaders: 16384, partHeaders: 8192,
  aggregateHeaders: 32768, fields: 32, aggregateFields: 96, fieldValue: 8192,
  entities: 10, leaves: 9, files: 8, line: 998, encodedLine: 76,
  extensionHeaders: 16, extensionValue: 512, address: 254, messageId: 256,
  subject: 4096, name: 1024, filename: 1024, text: 32768, canonicalText: 65536,
  generated: 524288, descriptor: 16384, retainedDescriptors: 262144,
  parserWork: 2097152, parserScratch: 1048576, serializerWork: 4194304,
});
