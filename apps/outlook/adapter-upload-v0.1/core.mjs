import { Buffer, isUtf8 } from "node:buffer";
import { isArrayBuffer, isProxy, isSharedArrayBuffer, isUint8Array } from "node:util/types";

const CREATE = "mail.attachment.upload.create";
const CHUNK = "mail.attachment.upload.chunk";
const CANCEL = "mail.attachment.upload.cancel";
const MIN_FILE_BYTES = 4194304;
const MAX_FILE_BYTES = 8388608;
const MAX_CHUNK_BYTES = 131072;
const MAX_BASE64_CHARS = 174764;
const MAX_JSON_BYTES = 16384;
const MAX_FRAME_BYTES = 131072;
const MAX_PAYLOAD_BYTES = 4194304;
const ENVIRONMENT_MESSAGE = "The local environment cannot complete this operation.";

// Capture native storage accessors; never consult a caller's shadow properties.
const typedArrayPrototype = Object.getPrototypeOf(Uint8Array.prototype);
const nativeBuffer = Object.getOwnPropertyDescriptor(typedArrayPrototype, "buffer").get;
const nativeByteOffset = Object.getOwnPropertyDescriptor(typedArrayPrototype, "byteOffset").get;
const nativeByteLength = Object.getOwnPropertyDescriptor(typedArrayPrototype, "byteLength").get;
const nativeLength = Object.getOwnPropertyDescriptor(typedArrayPrototype, "length").get;
const nativeSet = typedArrayPrototype.set;

function success(value) {
  return { ok: true, value };
}

function failure(code) {
  return { ok: false, code };
}

function isOperation(value) {
  return value === CREATE || value === CHUNK || value === CANCEL;
}

// Snapshot only own enumerable data descriptors, without reading input properties.
// Shape arrays and descriptor records below are codec-owned, not caller iterables.
function record(value, required, optional = [], ordered = false) {
  if (value === null || typeof value !== "object" || isProxy(value)) return null;
  const prototype = Object.getPrototypeOf(value);
  if (prototype !== Object.prototype && prototype !== null) return null;
  const keys = Reflect.ownKeys(value);
  if (keys.length < required.length || keys.length > required.length + optional.length) return null;
  const copy = Object.create(null);
  for (let index = 0; index < keys.length; index += 1) {
    const key = keys[index];
    if (typeof key !== "string" || (!required.includes(key) && !optional.includes(key))) return null;
    if (ordered && key !== required[index]) return null;
    const descriptor = Object.getOwnPropertyDescriptor(value, key);
    if (!descriptor || !descriptor.enumerable || !Object.hasOwn(descriptor, "value")) return null;
    if (descriptor.value === undefined) return null;
    copy[key] = descriptor.value;
  }
  for (const key of required) {
    if (!Object.hasOwn(copy, key)) return null;
  }
  return copy;
}

function exactKeys(value, required) {
  if (Reflect.ownKeys(value).length !== required.length) return false;
  return required.every((key) => Object.hasOwn(value, key));
}

function denseArray(value, count) {
  if (value === null || typeof value !== "object" || isProxy(value)) return null;
  if (!Array.isArray(value) || Object.getPrototypeOf(value) !== Array.prototype) return null;
  const keys = Reflect.ownKeys(value);
  if (keys.length !== count + 1 || keys[count] !== "length") return null;
  const length = Object.getOwnPropertyDescriptor(value, "length");
  if (!length || !Object.hasOwn(length, "value") || length.enumerable || length.value !== count) return null;
  const copy = [];
  for (let index = 0; index < count; index += 1) {
    if (keys[index] !== String(index)) return null;
    const descriptor = Object.getOwnPropertyDescriptor(value, keys[index]);
    if (!descriptor || !descriptor.enumerable || !Object.hasOwn(descriptor, "value")) return null;
    if (descriptor.value === undefined) return null;
    copy.push(descriptor.value);
  }
  return copy;
}

// Bytes deliberately have no ordinary-record prototype/key restriction.
// A fresh intrinsic view both avoids caller hooks and rejects detached empty views.
function byteView(value) {
  if (isProxy(value) || !isUint8Array(value)) return null;
  try {
    const buffer = nativeBuffer.call(value);
    const offset = nativeByteOffset.call(value);
    const byteLength = nativeByteLength.call(value);
    const length = nativeLength.call(value);
    if (isSharedArrayBuffer(buffer) || !isArrayBuffer(buffer) || length !== byteLength) return null;
    const view = new Uint8Array(buffer, offset, length);
    return { view, length };
  } catch {
    return null;
  }
}

function ownedBytes(view, length) {
  const copy = new Uint8Array(length);
  nativeSet.call(copy, view);
  return copy;
}

function utf8Bytes(text) {
  const encoded = Buffer.from(text, "utf8");
  return ownedBytes(encoded, encoded.length);
}

function boundedString(value, maximum, allowEmpty, controlFree) {
  if (typeof value !== "string" || value.length > maximum || (!allowEmpty && value.length === 0)) return false;
  let scalars = 0;
  let bytes = 0;
  for (let index = 0; index < value.length; index += 1) {
    const unit = value.charCodeAt(index);
    if (controlFree && (unit <= 0x1f || unit === 0x7f)) return false;
    scalars += 1;
    if (unit >= 0xd800 && unit <= 0xdbff) {
      if (index + 1 >= value.length) return false;
      const low = value.charCodeAt(index + 1);
      if (low < 0xdc00 || low > 0xdfff) return false;
      index += 1;
      bytes += 4;
    } else if (unit >= 0xdc00 && unit <= 0xdfff) {
      return false;
    } else {
      bytes += unit <= 0x7f ? 1 : unit <= 0x7ff ? 2 : 3;
    }
    if (scalars > maximum || bytes > maximum) return false;
  }
  return true;
}

function isName(value) {
  return boundedString(value, 1024, false, true);
}

function isId(value) {
  return isName(value) && value !== "." && value !== "..";
}

function isUInt(value) {
  return Number.isSafeInteger(value) && value >= 0 && !Object.is(value, -0);
}

function isFileSize(value) {
  return isUInt(value) && value >= MIN_FILE_BYTES && value <= MAX_FILE_BYTES;
}

function isMedia(value) {
  return typeof value === "string" && value.length <= 127 &&
    /^[!#$%&'*+.^_\x60|~0-9A-Za-z-]+\/[!#$%&'*+.^_\x60|~0-9A-Za-z-]+(?![\s\S])/.test(value);
}

function isHandle(value) {
  return typeof value === "string" && /^uh_[0-9a-f]{64}(?![\s\S])/.test(value);
}

function isCapUrl(value) {
  return typeof value === "string" && value.length <= 512 &&
    /^https:\/\/upload\.officetown\.invalid\/u\/inst_[0-9a-f]{64}\/[0-9a-f]{64}(?![\s\S])/.test(value);
}

// Calendar validation is pure arithmetic: no clock read or date normalization.
function isUtc(value) {
  if (typeof value !== "string" || value.length !== 24 ||
      !/^[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}\.[0-9]{3}Z(?![\s\S])/.test(value)) return false;
  const year = Number(value.slice(0, 4));
  const month = Number(value.slice(5, 7));
  const day = Number(value.slice(8, 10));
  const hour = Number(value.slice(11, 13));
  const minute = Number(value.slice(14, 16));
  const second = Number(value.slice(17, 19));
  if (year < 1970 || month < 1 || month > 12 || hour > 23 || minute > 59 || second > 59) return false;
  const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  const days = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  return day >= 1 && day <= days[month - 1];
}

function encodeId(value) {
  return encodeURIComponent(value).replace(/[!'()*]/g, (character) =>
    "%" + character.charCodeAt(0).toString(16).toUpperCase());
}

function publicLocation(value) {
  if (typeof value !== "string" || value.length > 8192 || /[^\x00-\x7f]/.test(value)) return null;
  const match = /^https:\/\/outlook-synthetic\.officetown\.invalid\/v1\.0\/me\/messages\/([^/]+)\/attachments\/([^/]+)(?![\s\S])/.exec(value);
  if (!match) return null;
  try {
    const parentId = decodeURIComponent(match[1]);
    const attachmentId = decodeURIComponent(match[2]);
    if (!isId(parentId) || !isId(attachmentId)) return null;
    if (encodeId(parentId) !== match[1] || encodeId(attachmentId) !== match[2]) return null;
    return { parentId, attachmentId };
  } catch {
    return null;
  }
}

function decodeBase64(value) {
  if (typeof value !== "string" || value.length < 4 ||
      value.length > MAX_BASE64_CHARS || value.length % 4 !== 0) return null;
  const padding = value.endsWith("==") ? 2 : value.endsWith("=") ? 1 : 0;
  const decodedLength = value.length / 4 * 3 - padding;
  if (decodedLength < 1 || decodedLength > MAX_CHUNK_BYTES) return null;
  // A bounded linear alphabet scan avoids a large repeated-regexp stack.
  for (let index = 0; index < value.length - padding; index += 1) {
    const unit = value.charCodeAt(index);
    if (!((unit >= 65 && unit <= 90) || (unit >= 97 && unit <= 122) ||
          (unit >= 48 && unit <= 57) || unit === 43 || unit === 47)) return null;
  }
  const bytes = Buffer.from(value, "base64");
  if (bytes.length !== decodedLength || bytes.toString("base64") !== value) return null;
  return bytes;
}

function createArguments(value) {
  const args = record(value, ["message_id", "attachment_item"]);
  if (!args || !isId(args.message_id)) return null;
  const item = record(args.attachment_item, ["attachmentType", "name", "size"],
    ["contentType", "isInline", "contentId"]);
  if (!item || item.attachmentType !== "file" || !isName(item.name) || !isFileSize(item.size)) return null;
  const contentType = Object.hasOwn(item, "contentType") ? item.contentType : "application/octet-stream";
  const isInline = Object.hasOwn(item, "isInline") ? item.isInline : false;
  const contentId = Object.hasOwn(item, "contentId") ? item.contentId : null;
  if (!isMedia(contentType) || typeof isInline !== "boolean" || (contentId !== null && !isName(contentId))) return null;
  const bodyText = JSON.stringify({
    AttachmentItem: {
      attachmentType: "file",
      name: item.name,
      size: item.size,
      contentType,
      isInline,
      contentId
    }
  });
  if (Buffer.byteLength(bodyText, "utf8") > MAX_JSON_BYTES) return null;
  return { messageId: args.message_id, bodyText };
}

function chunkArguments(value) {
  const args = record(value, ["session_handle", "start", "end", "total", "content_base64"]);
  if (!args || !isHandle(args.session_handle) || !isUInt(args.start) ||
      !isUInt(args.end) || !isFileSize(args.total)) return null;
  if (args.start > args.end || args.end >= args.total) return null;
  const bytes = decodeBase64(args.content_base64);
  if (!bytes || args.end - args.start + 1 !== bytes.length) return null;
  return { start: args.start, end: args.end, total: args.total, bytes };
}

function cancelArguments(value) {
  const args = record(value, ["session_handle"]);
  return args && isHandle(args.session_handle) ? args : null;
}

function capabilityRoute(value) {
  const route = record(value, ["cap_url"]);
  return route && isCapUrl(route.cap_url) ? route : null;
}

// Priority: operation, complete static arguments, route, construction.
// A valid route/handle/total is data only; the future Host must bind its authority.
export function encodeUploadRequest(operationId, args, route) {
  if (!isOperation(operationId)) return failure("INVALID_OPERATION");
  let errorCode = "INVALID_ARGUMENTS";
  try {
    const normalized = operationId === CREATE ? createArguments(args) :
      operationId === CHUNK ? chunkArguments(args) : cancelArguments(args);
    if (!normalized) return failure("INVALID_ARGUMENTS");
    errorCode = "INVALID_CONTEXT";
    const destination = operationId === CREATE ? (route === null ? true : null) : capabilityRoute(route);
    if (!destination) return failure("INVALID_CONTEXT");
    errorCode = "INVALID_ARGUMENTS";
    if (operationId === CREATE) {
      return success({
        operationId,
        method: "POST",
        target: "/v1.0/me/messages/" + encodeId(normalized.messageId) + "/attachments/createUploadSession",
        headers: [{ name: "content-type", value: "application/json" }],
        body: utf8Bytes(normalized.bodyText)
      });
    }
    if (operationId === CHUNK) {
      return success({
        operationId,
        method: "PUT",
        target: destination.cap_url,
        headers: [
          { name: "content-type", value: "application/octet-stream" },
          { name: "content-length", value: String(normalized.bytes.length) },
          { name: "content-range", value: "bytes " + normalized.start + "-" + normalized.end + "/" + normalized.total }
        ],
        body: ownedBytes(normalized.bytes, normalized.bytes.length)
      });
    }
    return success({
      operationId,
      method: "DELETE",
      target: destination.cap_url,
      headers: [],
      body: new Uint8Array(0)
    });
  } catch {
    return failure(errorCode);
  }
}

function responseContext(operationId, value) {
  if (operationId === CANCEL) return value === null ? true : null;
  if (operationId === CREATE) {
    const context = record(value, ["cap_url", "session_handle"]);
    return context && isCapUrl(context.cap_url) && isHandle(context.session_handle) ? context : null;
  }
  const context = record(value, ["total", "completion_parent_id"]);
  return context && isFileSize(context.total) && isId(context.completion_parent_id) ? context : null;
}

function responseHeaders(value, kind) {
  const count = kind === "completed" ? 2 : kind === "canceled" ? 0 : 1;
  const headers = denseArray(value, count);
  if (!headers) return null;
  const copies = [];
  for (let index = 0; index < count; index += 1) {
    const header = record(headers[index], ["name", "value"], [], true);
    if (!header || typeof header.name !== "string" || typeof header.value !== "string") return null;
    copies.push(header);
  }
  if (kind === "canceled") return {};
  if (kind !== "completed") {
    return copies[0].name === "content-type" && copies[0].value === "application/json" ? {} : null;
  }
  if (copies[0].name !== "location" || copies[1].name !== "content-length" || copies[1].value !== "0") return null;
  const location = publicLocation(copies[0].value);
  return location ? { location: copies[0].value, parentId: location.parentId, attachmentId: location.attachmentId } : null;
}

function responseKind(operationId, status) {
  if (operationId === CREATE && status === 201) return "created";
  if (operationId === CHUNK && status === 200) return "progress";
  if (operationId === CHUNK && status === 201) return "completed";
  if (operationId === CANCEL && status === 204) return "canceled";
  return null;
}

function jsonResponse(kind, bytes, context) {
  if (!isUtf8(bytes)) return null;
  const text = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString("utf8");
  if (text.charCodeAt(0) === 0xfeff) return null;
  const parsed = JSON.parse(text);
  if (kind === "created") {
    const body = record(parsed, ["uploadUrl", "expirationDateTime", "nextExpectedRanges"], [], true);
    if (!body || !isCapUrl(body.uploadUrl) || !isUtc(body.expirationDateTime)) return null;
    const ranges = denseArray(body.nextExpectedRanges, 1);
    if (!ranges || ranges[0] !== "0" || body.uploadUrl !== context.cap_url) return null;
    const canonical = { uploadUrl: body.uploadUrl, expirationDateTime: body.expirationDateTime, nextExpectedRanges: ["0"] };
    if (JSON.stringify(canonical) !== text) return null;
    return {
      kind: "created",
      http_status: 201,
      session_handle: context.session_handle,
      expiration_date_time: body.expirationDateTime,
      next_offset: 0
    };
  }
  const body = record(parsed, ["expirationDateTime", "nextExpectedRanges"], [], true);
  if (!body || !isUtc(body.expirationDateTime)) return null;
  const ranges = denseArray(body.nextExpectedRanges, 1);
  if (!ranges || typeof ranges[0] !== "string" || !/^[1-9][0-9]*(?![\s\S])/.test(ranges[0])) return null;
  const nextOffset = Number(ranges[0]);
  if (!isUInt(nextOffset) || nextOffset <= 0 || nextOffset >= context.total || String(nextOffset) !== ranges[0]) return null;
  const canonical = { expirationDateTime: body.expirationDateTime, nextExpectedRanges: [ranges[0]] };
  if (JSON.stringify(canonical) !== text) return null;
  return {
    kind: "progress",
    http_status: 200,
    expiration_date_time: body.expirationDateTime,
    next_offset: nextOffset
  };
}

// Cap precedence is intentional: malformed envelope/header/brand wins over size;
// a valid terminal envelope above the cap is RESPONSE_LIMIT before zero semantics.
export function decodeUploadResponse(operationId, response, context) {
  if (!isOperation(operationId)) return failure("INVALID_OPERATION");
  let errorCode = "INVALID_CONTEXT";
  try {
    const normalizedContext = responseContext(operationId, context);
    if (!normalizedContext) return failure("INVALID_CONTEXT");
    errorCode = "INVALID_RESPONSE";
    const envelope = record(response, ["status", "headers", "body"], [], true);
    if (!envelope) return failure("INVALID_RESPONSE");
    const kind = responseKind(operationId, envelope.status);
    if (!kind) return failure("INVALID_RESPONSE");
    const headers = responseHeaders(envelope.headers, kind);
    if (!headers) return failure("INVALID_RESPONSE");
    const bytes = byteView(envelope.body);
    if (!bytes) return failure("INVALID_RESPONSE");
    if (bytes.length > MAX_JSON_BYTES) return failure("RESPONSE_LIMIT");
    if (kind === "completed" || kind === "canceled") {
      if (bytes.length !== 0) return failure("INVALID_RESPONSE");
      if (kind === "canceled") {
        return success({ kind: "canceled", http_status: 204, response_body_bytes: 0 });
      }
      if (headers.parentId !== normalizedContext.completion_parent_id) return failure("INVALID_RESPONSE");
      return success({
        kind: "completed",
        http_status: 201,
        attachment_id: headers.attachmentId,
        location: headers.location,
        response_body_bytes: 0
      });
    }
    const outcome = jsonResponse(kind, ownedBytes(bytes.view, bytes.length), normalizedContext);
    return outcome ? success(outcome) : failure("INVALID_RESPONSE");
  } catch {
    return failure(errorCode);
  }
}

function canonicalOutcome(value) {
  const outcome = record(value, ["kind"], [
    "http_status", "session_handle", "expiration_date_time", "next_offset",
    "attachment_id", "location", "response_body_bytes", "effect", "message"
  ]);
  if (!outcome) return null;
  switch (outcome.kind) {
    case "created":
      if (!exactKeys(outcome, ["kind", "http_status", "session_handle", "expiration_date_time", "next_offset"]) ||
          outcome.http_status !== 201 || !isHandle(outcome.session_handle) ||
          !isUtc(outcome.expiration_date_time) || !isUInt(outcome.next_offset) || outcome.next_offset !== 0) return null;
      return {
        kind: "created",
        http_status: 201,
        session_handle: outcome.session_handle,
        expiration_date_time: outcome.expiration_date_time,
        next_offset: 0
      };
    case "progress":
      if (!exactKeys(outcome, ["kind", "http_status", "expiration_date_time", "next_offset"]) ||
          outcome.http_status !== 200 || !isUtc(outcome.expiration_date_time) ||
          !isUInt(outcome.next_offset) || outcome.next_offset <= 0 || outcome.next_offset >= MAX_FILE_BYTES) return null;
      return {
        kind: "progress",
        http_status: 200,
        expiration_date_time: outcome.expiration_date_time,
        next_offset: outcome.next_offset
      };
    case "completed": {
      if (!exactKeys(outcome, ["kind", "http_status", "attachment_id", "location", "response_body_bytes"]) ||
          outcome.http_status !== 201 || !isId(outcome.attachment_id) ||
          !isUInt(outcome.response_body_bytes) || outcome.response_body_bytes !== 0) return null;
      const location = publicLocation(outcome.location);
      if (!location || location.attachmentId !== outcome.attachment_id) return null;
      return {
        kind: "completed",
        http_status: 201,
        attachment_id: outcome.attachment_id,
        location: outcome.location,
        response_body_bytes: 0
      };
    }
    case "canceled":
      if (!exactKeys(outcome, ["kind", "http_status", "response_body_bytes"]) ||
          outcome.http_status !== 204 || !isUInt(outcome.response_body_bytes) || outcome.response_body_bytes !== 0) return null;
      return { kind: "canceled", http_status: 204, response_body_bytes: 0 };
    case "environment_incomplete":
      if (!exactKeys(outcome, ["kind", "effect", "message"]) ||
          (outcome.effect !== "none" && outcome.effect !== "unknown") ||
          outcome.message !== ENVIRONMENT_MESSAGE) return null;
      return { kind: "environment_incomplete", effect: outcome.effect, message: ENVIRONMENT_MESSAGE };
    default:
      return null;
  }
}

// Frames are unpublished owned bytes; effect:none is not a state/authority proof.
export function encodeUploadFrame(callId, outcome) {
  let errorCode = "INVALID_CALL_ID";
  try {
    if (!Number.isSafeInteger(callId) && !boundedString(callId, 256, true, false)) return failure("INVALID_CALL_ID");
    const canonicalId = typeof callId === "number" && Object.is(callId, -0) ? 0 : callId;
    errorCode = "INVALID_OUTCOME";
    const canonical = canonicalOutcome(outcome);
    if (!canonical) return failure("INVALID_OUTCOME");
    const innerText = JSON.stringify(canonical);
    if (Buffer.byteLength(innerText, "utf8") > MAX_JSON_BYTES) return failure("RESPONSE_LIMIT");
    const payload = JSON.stringify({
      jsonrpc: "2.0",
      id: canonicalId,
      result: {
        content: [{ type: "text", text: innerText }],
        isError: canonical.kind === "environment_incomplete"
      }
    });
    const payloadBytes = Buffer.byteLength(payload, "utf8");
    if (payloadBytes > MAX_PAYLOAD_BYTES || payloadBytes + 1 > MAX_FRAME_BYTES) return failure("RESPONSE_LIMIT");
    return success(utf8Bytes(payload + "\n"));
  } catch {
    return failure(errorCode);
  }
}
