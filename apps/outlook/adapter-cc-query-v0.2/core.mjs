import { AdapterInputError, createOutlookAdapter as createOriginalAdapter } from '../adapter-cc-v0.1/core.mjs';
import { compileContactQuery } from '../contacts-query-v0.2/query.mjs';
import { listTools } from './contract.mjs';

export { AdapterHostError, AdapterInputError, EnvironmentIncompleteError } from '../adapter-cc-v0.1/core.mjs';

export function createOutlookAdapter(configuration) {
  // Original configuration validation runs before any supplied properties are
  // captured, retaining detached binding and trusted-function requirements.
  const original = createOriginalAdapter(configuration);
  const binding = Object.freeze({ ...configuration.binding });
  const transport = configuration.transport;
  return Object.freeze({
    listTools,
    async callTool(name, args, options = {}) {
      if (name !== 'outlook_contact_list') return original.callTool(name, args, options);
      let target;
      try { ({ target } = compileContactQuery(args)); }
      catch { throw new AdapterInputError(); }
      // Per-call closure, never shared pending-query state. The original
      // dispatcher owns cancellation/listener cleanup and keeps the exact
      // native signal that MCP uses as its transport-lease key.
      const adapter = createOriginalAdapter({ binding,
        transport(request, context) {
          return transport(Object.freeze({ ...request, target }), context);
        },
      });
      return adapter.callTool(name, {}, options);
    },
  });
}
