import { types } from 'node:util';
import { AdapterHostError } from '../adapter/core.mjs';
import { createOutlookAdapter as createOrdinaryAdapter } from '../unified-v0.4/core.mjs';
import { claimUnifiedUploadConnection } from '../backend-unified-mail-actions-v0.1/core.mjs';
import { listTools } from './contract.mjs';
import { actionOperation, invokeMailAction, callSignal, connectionConfiguration, incompleteOutcome, invokeUpload,
  ordinaryMailRoute, ownsMail, prepareConfiguration, uploadOperation, uploadResult } from './bridge.mjs';

export { AdapterHostError, AdapterInputError, EnvironmentIncompleteError } from '../adapter/core.mjs';

export function createOutlookAdapter(input) {
  const configuration = prepareConfiguration(input);
  let connection;
  let closed = false;
  const calls = new WeakMap();
  const route = ordinaryMailRoute(configuration);
  function release(call) {
    if (call.ticket && call.done && !call.pending) {
      connection.leave(call.ticket);
      call.ticket = null;
    }
  }
  function mailTransport(request, context) {
    const call = calls.get(context.signal);
    call.pending = true;
    try {
      const returned = route(request, context);
      if (types.isPromise(returned)) return Promise.prototype.then.call(returned,
        value => { call.pending = false; release(call); return value; },
        error => { call.pending = false; release(call); throw error; });
      call.pending = false;
      release(call);
      return returned;
    } catch (error) { call.pending = false; release(call); throw error; }
  }
  // All ordinary adapter constructors validate before claim. No second upload
  // connection, no local mailbox construction and no caller wrapper registration.
  const ordinary = createOrdinaryAdapter({ binding: configuration.binding,
    mailTransport, contactsTransport: configuration.contactsTransport, calendarTransport: configuration.calendarTransport,
    meetingTransport: configuration.meetingTransport });
  const shell = Object.freeze({ listTools,
    async callTool(name, args, options = {}) {
      if (closed) throw new AdapterHostError('INVALID_CONFIGURATION');
      const signal = callSignal(options);
      const operation = uploadOperation(name);
      const call = { ticket: null, pending: false, done: false };
      // Separate native signal per direct invocation avoids aliasing a caller's
      // reused signal in the logical-call/ticket map. Cancellation is forwarded.
      const controller = new AbortController();
      const abort = () => controller.abort();
      const nativeAborted = Object.getOwnPropertyDescriptor(AbortSignal.prototype, 'aborted').get;
      if (nativeAborted.call(signal)) controller.abort();
      else AbortSignal.prototype.addEventListener.call(signal, 'abort', abort, { once: true });
      calls.set(controller.signal, call);
      try {
        if (ownsMail(name)) call.ticket = connection.enter();
        if (operation) {
          const outcome = invokeUpload(connection, operation, args, controller.signal);
          // Retain the restore fence through the logical response boundary,
          // not merely through the synchronous native publication.
          await Promise.resolve();
          return uploadResult(outcome);
        }
        if (actionOperation(name)) return await invokeMailAction(mailTransport, name, args,
          { binding: configuration.binding, signal: controller.signal });
        return await ordinary.callTool(name, args, { signal: controller.signal });
      } catch (error) {
        if (operation && call.ticket === null) return uploadResult(incompleteOutcome('none'));
        throw error;
      } finally {
        AbortSignal.prototype.removeEventListener.call(signal, 'abort', abort);
        call.done = true;
        release(call);
      }
    },
    close() { if (!closed) { closed = true; connection.close(); } },
  });
  try { connection = claimUnifiedUploadConnection(connectionConfiguration(configuration)); }
  catch { throw new AdapterHostError('INVALID_CONFIGURATION'); }
  return shell;
}

