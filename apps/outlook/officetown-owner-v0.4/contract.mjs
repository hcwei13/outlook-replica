export * from '../unified-mail-actions-v0.1/contract.mjs';
function freezeLiteral(value) {
  if (value !== null && typeof value === 'object') {
    for (const child of Object.values(value)) freezeLiteral(child);
    Object.freeze(value);
  }
  return value;
}
export const OWNER_CONTRACT = freezeLiteral({
  version: 'outlook-officetown-owner-0.4',
  configuration: ['world_id', 'binding', 'mail', 'contacts', 'settings', 'calendar', 'meetings'],
  execution: ['principal_id', 'task_id', 'attempt_id'],
  effect: ['effect_id', 'world_id', 'tenant_id', 'principal_id', 'mailbox_id', 'thread_id'],
  inbound_required: ['subject', 'body', 'from', 'toRecipients', 'ccRecipients', 'replyTo',
    'receivedDateTime', 'conversationId', 'attachments'],
  inbound_attachment_required: ['@odata.type', 'name', 'contentBytes'],
  inbound_attachment_optional: ['contentType', 'isInline', 'contentId'],
  inbound_note: 'Graph-style recipients and body; canonical base64 fileAttachment bytes; no Bcc or host paths.',
  call_result: 'Unmodified adapter MCP result: ordinary tools={content,structuredContent,isError}, structuredContent HTTP envelope body={encoding:"utf8",data:JSON text}; upload tools={content,isError}, JSON.parse(content[0].text) gives created/progress/completed/canceled/environment_incomplete. 202 is acceptance, never delivery.',
  submissions: 'Array of native immutable accepted records plus payload:{subject,body,from,toRecipients,ccRecipients,bccRecipients,replyTo,conversationId,attachments}. Native records retain stage,delivery_status,source/accepted snapshots.',
  read_state: 'Object {mail:{...native readback,state:{messages,attachments,submissions,...}},contacts,settings,calendar,uploads,projections}.',
  capacity: 'host.capacity() is readonly private Host diagnostics, including while busy/fenced: {journal_events,journal_bytes,inbound_effects:{used,limit,remaining},fenced,busy}; each capacity bucket has safe-integer counts. journal_bytes is the admission ledger, not an exact serialized-checkpoint length; no payloads, identifiers, entropy or operation keys.',
  advance: 'host.advanceSubmission(submission_id, content?) returns native readback; content={reply_content:{subject,body}} or {action_content:{subject}} when required; default derives accepted payload.',
  projection: 'host.projectInbound(effect,message) returns {effect_id,message_id,thread_id,digest,duplicate}; replay never writes again, even after move/delete.',
  recovery: 'Private active-state checkpoint; service atomically persists exportHistory with checkpoint and receipt before acceptHistory. Histories are cold segments, not agent read-state history. restoreDurable is pristine-only. Authentication is mandatory before restore; legacy v0.3 import remains explicit. No history deletion, upload retirement or identity reuse is authorized.',
  sessions: 'openSession(realBinding) reuses the active exact binding; close revokes it. Restored active bindings resume same native upload connection/handles after Host reauthorization. Old service session tokens must be epoch-fenced.',
  cancellation: 'Pre-dispatch cancellation rejects. Once admitted, local operation runs to settlement and is recorded; caller timeout is not rollback.',
  limits: { journal_events: 4096, journal_bytes: 67108864, inbound_effects: 512,
    lifetime_native_connections: 64, lifetime_uploads: 64, inbound_attachment_bytes: 65536 },
  meetings: 'Cross-person meeting tools deliberately withheld; personal calendar remains available.',
});
