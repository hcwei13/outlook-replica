import { createHash } from 'node:crypto';
import { types } from 'node:util';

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

// Copy before the first await. Configuration is plain JSON, never executable
// getters, proxy traps, toJSON hooks, or references retained from the caller.
export function privateConfiguration(input) {
  const ancestors = new Set();
  let budget = LIMITS.checkpointBytes;
  function copy(value, depth = 0) {
    requireCondition(depth <= 64 && budget >= 0, 'INVALID_CONFIGURATION');
    if (value === null || typeof value === 'boolean') {
      budget -= 5;
      requireCondition(budget >= 0, 'INVALID_CONFIGURATION');
      return value;
    }
    if (typeof value === 'string') {
      requireCondition(value.isWellFormed(), 'INVALID_CONFIGURATION');
      budget -= Buffer.byteLength(JSON.stringify(value));
      requireCondition(budget >= 0, 'INVALID_CONFIGURATION');
      return value;
    }
    if (typeof value === 'number') {
      requireCondition(Number.isFinite(value) && !Object.is(value, -0), 'INVALID_CONFIGURATION');
      budget -= 32;
      requireCondition(budget >= 0, 'INVALID_CONFIGURATION');
      return value;
    }
    requireCondition(typeof value === 'object' && !types.isProxy(value)
      && !ancestors.has(value), 'INVALID_CONFIGURATION');
    const array = Array.isArray(value);
    requireCondition(array ? Object.getPrototypeOf(value) === Array.prototype : record(value), 'INVALID_CONFIGURATION');
    const descriptors = Object.getOwnPropertyDescriptors(value);
    const keys = Reflect.ownKeys(descriptors);
    requireCondition(keys.every(key => typeof key === 'string')
      && keys.length <= (array ? 32769 : 512), 'INVALID_CONFIGURATION');
    if (array) requireCondition(keys.length === value.length + 1 && value.length <= 32768, 'INVALID_CONFIGURATION');
    ancestors.add(value);
    const result = array ? [] : {};
    for (const key of keys) {
      if (array && key === 'length') continue;
      const descriptor = descriptors[key];
      requireCondition(key.isWellFormed() && descriptor.enumerable && Object.hasOwn(descriptor, 'value')
        && key !== 'toJSON' && (!array || /^(0|[1-9][0-9]*)$/.test(key)
          && Number(key) < value.length), 'INVALID_CONFIGURATION');
      budget -= Buffer.byteLength(JSON.stringify(key)) + 2;
      Object.defineProperty(result, key, { value: copy(descriptor.value, depth + 1), enumerable: true });
    }
    ancestors.delete(value);
    return Object.freeze(result);
  }
  return copy(input);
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
