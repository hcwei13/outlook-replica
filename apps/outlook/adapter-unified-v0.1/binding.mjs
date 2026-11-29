import { fields, scalarString } from '../adapter-v0.2/data.mjs';

export const EXECUTION_KEYS = Object.freeze(['principal_id', 'task_id', 'attempt_id']);
export const MAILBOX_KEYS = Object.freeze(['principal_id', 'tenant_id', 'mailbox_id']);

export function executionBinding(value) {
  return fields(value, EXECUTION_KEYS) && EXECUTION_KEYS.every(key =>
    scalarString(value[key], 1, 256) && value[key] !== '.' && value[key] !== '..'
    && !/[\x00-\x1f\x7f]/u.test(value[key]));
}

export function mailboxBinding(value) {
  return fields(value, MAILBOX_KEYS)
    && MAILBOX_KEYS.every(key => scalarString(value[key], 1, 256));
}

export function equalBinding(left, right, keys) {
  return keys.every(key => left[key] === right[key]);
}

export function copyBinding(value, keys) {
  return Object.freeze(Object.fromEntries(keys.map(key => [key, value[key]])));
}
