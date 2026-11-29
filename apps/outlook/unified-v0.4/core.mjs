import { types } from 'node:util';
import { AdapterHostError, AdapterInputError } from '../adapter/core.mjs';
import { fields } from '../adapter-v0.2/data.mjs';
import { createOutlookMiAdapter } from '../adapter-mi-v0.1/core.mjs';
import { createOutlookAdapter as createPredecessorAdapter } from '../unified-v0.3/core.mjs';
import { CALENDAR_TOOL_NAMES, CONTACT_TOOL_NAMES, FOLDER_TOOL_NAMES, MAIL_TOOL_NAMES,
  MEETING_TOOL_NAMES, listTools } from './contract.mjs';

export { AdapterHostError, AdapterInputError, EnvironmentIncompleteError } from '../adapter/core.mjs';

const predecessorNames = new Set([...MAIL_TOOL_NAMES, ...CONTACT_TOOL_NAMES, ...FOLDER_TOOL_NAMES, ...CALENDAR_TOOL_NAMES]);
const meetingNames = new Set(MEETING_TOOL_NAMES);
const transportKeys = ['mailTransport', 'contactsTransport', 'calendarTransport', 'meetingTransport'];

// Direct Host transport composition is deliberately claim-free.
export function createOutlookAdapter(configuration) {
  if (!fields(configuration, ['binding', ...transportKeys])
      || !fields(configuration.binding, ['principal_id', 'task_id', 'attempt_id'])
      || !transportKeys.every(key => typeof configuration[key] === 'function' && !types.isProxy(configuration[key]))) {
    throw new AdapterHostError('INVALID_CONFIGURATION');
  }
  const binding = Object.freeze({ ...configuration.binding });
  const previous = createPredecessorAdapter({ binding, mailTransport: configuration.mailTransport,
    contactsTransport: configuration.contactsTransport, calendarTransport: configuration.calendarTransport });
  const meetings = createOutlookMiAdapter({ binding, transport: configuration.meetingTransport });
  return Object.freeze({
    listTools,
    async callTool(name, args, options = {}) {
      if (predecessorNames.has(name)) return previous.callTool(name, args, options);
      if (meetingNames.has(name)) return meetings.callTool(name, args, options);
      throw new AdapterInputError('UNKNOWN_TOOL');
    },
  });
}
