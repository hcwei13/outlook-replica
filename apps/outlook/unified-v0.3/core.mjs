import { types } from 'node:util';
import { AdapterHostError, AdapterInputError } from '../adapter/core.mjs';
import { fields } from '../adapter-v0.2/data.mjs';
import { createOutlookAdapter as createCalendarAdapter } from '../adapter-recurrence-v0.5/core.mjs';
import { createOutlookAdapter as createPredecessorAdapter } from '../unified-v0.2/core.mjs';
import { CALENDAR_TOOL_NAMES, CONTACT_TOOL_NAMES, FOLDER_TOOL_NAMES, MAIL_TOOL_NAMES, listTools } from './contract.mjs';

export { AdapterHostError, AdapterInputError, EnvironmentIncompleteError } from '../adapter/core.mjs';

const predecessorNames = new Set([...MAIL_TOOL_NAMES, ...CONTACT_TOOL_NAMES, ...FOLDER_TOOL_NAMES]);
const calendarNames = new Set(CALENDAR_TOOL_NAMES);
const transportKeys = ['mailTransport', 'contactsTransport', 'calendarTransport'];

export function createOutlookAdapter(configuration) {
  if (!fields(configuration, ['binding', ...transportKeys])
      || !fields(configuration.binding, ['principal_id', 'task_id', 'attempt_id'])
      || !transportKeys.every(key => typeof configuration[key] === 'function' && !types.isProxy(configuration[key]))) {
    throw new AdapterHostError('INVALID_CONFIGURATION');
  }
  const binding = Object.freeze({ ...configuration.binding });
  const predecessor = createPredecessorAdapter({ binding,
    mailTransport: configuration.mailTransport, contactsTransport: configuration.contactsTransport });
  const calendar = createCalendarAdapter({ binding, transport: configuration.calendarTransport });
  return Object.freeze({
    listTools,
    async callTool(name, args, options = {}) {
      if (predecessorNames.has(name)) return predecessor.callTool(name, args, options);
      if (calendarNames.has(name)) return calendar.callTool(name, args, options);
      throw new AdapterInputError('UNKNOWN_TOOL');
    },
  });
}
