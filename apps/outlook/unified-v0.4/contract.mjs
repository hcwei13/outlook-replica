import { ADAPTER as PREDECESSOR_ADAPTER, OPERATIONS as PREDECESSOR_OPERATIONS,
  MAIL_TOOL_NAMES, CONTACT_TOOL_NAMES, FOLDER_TOOL_NAMES, CALENDAR_TOOL_NAMES } from '../unified-v0.3/contract.mjs';
import { OPERATIONS as MEETING_OPERATIONS } from '../adapter-mi-v0.1/contract.mjs';

export { MAIL_TOOL_NAMES, CONTACT_TOOL_NAMES, FOLDER_TOOL_NAMES, CALENDAR_TOOL_NAMES };
export const ADAPTER = Object.freeze({ ...PREDECESSOR_ADAPTER, version: '0.4.0' });
export const MEETING_TOOL_NAMES = Object.freeze([
  'outlook_meeting_list', 'outlook_meeting_get', 'outlook_meeting_invite',
  'outlook_meeting_update', 'outlook_meeting_cancel', 'outlook_meeting_accept',
  'outlook_meeting_tentative', 'outlook_meeting_decline',
]);

// Original identities, schemas and order; this is composition, not a new domain.
export const OPERATIONS = Object.freeze([...PREDECESSOR_OPERATIONS, ...MEETING_OPERATIONS]);

export function listTools() {
  return structuredClone({ tools: OPERATIONS.map(({ tool }) => tool) });
}
