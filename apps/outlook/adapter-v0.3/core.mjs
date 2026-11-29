import { createOutlookAdapter as createPredecessor } from '../adapter-v0.2/core.mjs';

export { AdapterHostError, AdapterInputError, EnvironmentIncompleteError } from '../adapter-v0.2/core.mjs';

// Reuse the twelve pinned definitions and execution paths. Only the documented
// bodyless existing-draft-send header changes; arbitrary headers stay unavailable.
export function createOutlookAdapter(configuration) {
  // Validate the original transport before wrapping it. Factory creation does not
  // dispatch; an invalid transport must not become valid merely through a wrapper.
  createPredecessor(configuration);
  const transport = configuration.transport;
  return createPredecessor({ ...configuration, transport(request, context) {
    if (request.operationId !== 'mail.send_draft') return transport(request, context);
    const headers = Object.freeze([...request.headers, Object.freeze({ name: 'Content-Length', value: '0' })]);
    return transport(Object.freeze({ ...request, headers }), context);
  } });
}
