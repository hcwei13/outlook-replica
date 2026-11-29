// AC0.1: bounded source reconstruction, not an observed or complete Graph server.
import { LIMITS as PREDECESSOR_LIMITS, METHODS as PREDECESSOR_METHODS,
  PROFILE as PREDECESSOR_PROFILE, FIELDS as PREDECESSOR_FIELDS } from '../backend-v0.4/profile.mjs';

export { CREATE_FIELDS, PATCH_FIELDS, SCOPES } from '../backend-v0.4/profile.mjs';
export const PROFILE = Object.freeze({ ...PREDECESSOR_PROFILE,
  version: '0.5.0', adapterVersion: '0.4.0', attachmentIdPrefix: 'ar.synthetic.attachment.',
});
export const FIELDS = Object.freeze([...PREDECESSOR_FIELDS, 'hasAttachments']);
export const ATTACHMENT_FIELDS = Object.freeze([
  '@odata.type', 'id', 'name', 'contentType', 'size', 'isInline', 'contentId',
  'lastModifiedDateTime', 'contentBytes',
]);
export const METHODS = Object.freeze({ ...PREDECESSOR_METHODS,
  'mail.attachment_add': 'POST', 'mail.attachment_list': 'GET',
  'mail.attachment_get': 'GET', 'mail.attachment_delete': 'DELETE',
  'mail.attachment_raw': 'GET',
});
// These are local limits, not Microsoft Graph or tenant quotas.
export const LIMITS = Object.freeze({ ...PREDECESSOR_LIMITS,
  attachmentBytes: 65536, attachmentBase64Chars: 87384,
  attachmentRequestBytes: 131072, attachmentResponseBytes: 131072,
  attachmentsPerMessage: 8, attachments: 128, retainedAttachmentBytes: 262144,
  contentTypeBytes: 127,
});
