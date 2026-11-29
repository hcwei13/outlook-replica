import { Buffer } from 'node:buffer';
import { copyNativeBytes } from './data.mjs';

const encoder = new TextEncoder();
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const worstCaseId = '\u0000'.repeat(256);

export function jsonBytes(value) {
  return encoder.encode(JSON.stringify(value));
}

export function jsonResponse(status, payload) {
  return { status, headers: [{ name: 'Content-Type', value: 'application/json' }], body: jsonBytes(payload) };
}

export function emptyResponse(status) {
  return { status, headers: [], body: new Uint8Array() };
}

// Only backend-prepared success data enters here, before any state publication.
// The duplicated envelope and LF are part of the normative frame accounting.
export function preflightSuccess(response) {
  const bytes = copyNativeBytes(response.body, { maxBytes: 131072 });
  const envelope = { kind: 'http', status: response.status, headers: response.headers,
    body: { encoding: 'utf8', data: utf8.decode(bytes) } };
  const result = { content: [{ type: 'text', text: JSON.stringify(envelope) }],
    structuredContent: envelope, isError: false };
  const frame = JSON.stringify({ jsonrpc: '2.0', id: worstCaseId, result });
  if (Buffer.byteLength(frame) + 1 > 262144) throw new TypeError('Success frame exceeds limit.');
  return response;
}
