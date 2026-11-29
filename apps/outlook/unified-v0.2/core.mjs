import { types } from 'node:util';
import { AdapterHostError, AdapterInputError } from '../adapter/core.mjs';
import { fields } from '../adapter-v0.2/data.mjs';
import { createOutlookAdapter as createMailAdapter } from '../adapter-v0.4/core.mjs';
import { createOutlookAdapter as createContactsAdapter } from '../adapter-cc-query-v0.2/core.mjs';
import { createOutlookAdapter as createFolderAdapter } from '../adapter-unified-v0.1/core.mjs';
import { CONTACT_TOOL_NAMES, FOLDER_TOOL_NAMES, MAIL_TOOL_NAMES, listTools } from './contract.mjs';

export { AdapterHostError, AdapterInputError, EnvironmentIncompleteError } from '../adapter/core.mjs';

const mailNames = new Set(MAIL_TOOL_NAMES);
const contactNames = new Set(CONTACT_TOOL_NAMES);
const folderNames = new Set(FOLDER_TOOL_NAMES);

export function createOutlookAdapter(configuration) {
  if (!fields(configuration, ['binding', 'mailTransport', 'contactsTransport'])
      || !fields(configuration.binding, ['principal_id', 'task_id', 'attempt_id'])
      || typeof configuration.mailTransport !== 'function' || types.isProxy(configuration.mailTransport)
      || typeof configuration.contactsTransport !== 'function' || types.isProxy(configuration.contactsTransport)) {
    throw new AdapterHostError('INVALID_CONFIGURATION');
  }
  const binding = Object.freeze({ ...configuration.binding });
  const mail = createMailAdapter({ binding, transport: configuration.mailTransport });
  const contacts = createContactsAdapter({ binding, transport: configuration.contactsTransport });
  // This historical factory creates protocol adapters without dispatch. Only
  // its eight folder routes, never its old mail/CC catalog, are reachable here.
  const folders = createFolderAdapter({ binding, transport: configuration.mailTransport });
  return Object.freeze({
    listTools,
    async callTool(name, args, options = {}) {
      if (mailNames.has(name)) return mail.callTool(name, args, options);
      if (contactNames.has(name)) return contacts.callTool(name, args, options);
      if (folderNames.has(name)) return folders.callTool(name, args, options);
      throw new AdapterInputError('UNKNOWN_TOOL');
    },
  });
}
