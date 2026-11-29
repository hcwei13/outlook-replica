import { createHash } from 'node:crypto';

export const VERSION = 'officetown-outlook-ipc/1';
export const LIMITS = Object.freeze({
  requestBytes: 6 * 1024 * 1024,
  responseBytes: 12 * 1024 * 1024,
  checkpointBytes: 128 * 1024 * 1024,
  connections: 16,
  queuedRequests: 32,
  operationsPerMailbox: 10000,
  idleMilliseconds: 30000,
});

export class ServiceError extends Error {
  constructor(code, message = code) {
    super(message);
    this.code = code;
  }
}

export function requireCondition(condition, code = 'INVALID_REQUEST') {
  if (!condition) throw new ServiceError(code);
}

export function record(value) {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
    && Object.getPrototypeOf(value) === Object.prototype;
}

export function fields(value, required, optional = []) {
  return record(value) && required.every(key => Object.hasOwn(value, key))
    && Object.keys(value).every(key => required.includes(key) || optional.includes(key));
}

export function identifier(value) {
  return typeof value === 'string' && value.length > 0 && value.length <= 256
    && value.isWellFormed() && !/[\x00-\x1f\x7f]/u.test(value);
}

export function canonical(value) {
  if (Array.isArray(value)) return '[' + value.map(canonical).join(',') + ']';
  if (record(value)) return '{' + Object.keys(value).sort()
    .map(key => JSON.stringify(key) + ':' + canonical(value[key])).join(',') + '}';
  return JSON.stringify(value);
}

export function digest(value) {
  return createHash('sha256').update(canonical(value)).digest('hex');
}

export function validateBinding(binding, principal) {
  requireCondition(fields(binding, ['principal_id', 'task_id', 'attempt_id'])
    && Object.values(binding).every(identifier), 'INVALID_BINDING');
  requireCondition(binding.principal_id === principal, 'PRINCIPAL_MISMATCH');
}

export function validateRequest(request) {
  requireCondition(fields(request, ['id', 'method', 'params']) && identifier(request.id)
    && identifier(request.method) && record(request.params));
  return request;
}
