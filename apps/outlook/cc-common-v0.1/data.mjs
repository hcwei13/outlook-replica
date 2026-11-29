import { types } from 'node:util';
import { dataRecord, denseArray, fields, scalarString as boundedScalarString,
  signalAborted } from '../adapter-v0.2/data.mjs';

export { dataRecord, denseArray, signalAborted };

export function ordinaryRecord(value, { required = [], optional = [] } = {}) {
  return fields(value, required, optional);
}

export function scalarString(value, { min = 0, max = Number.MAX_SAFE_INTEGER } = {}) {
  return boundedScalarString(value, min, max);
}

const typedArray = Object.getPrototypeOf(Uint8Array.prototype);
const byteLength = Object.getOwnPropertyDescriptor(typedArray, 'byteLength').get;
const storage = Object.getOwnPropertyDescriptor(typedArray, 'buffer').get;

// Request data is stricter than trusted transport responses: no subclass,
// shadowed property, symbol, accessor, shared store, detached store or Proxy.
export function copyNativeBytes(body, { maxBytes = Number.MAX_SAFE_INTEGER, allowNull = false } = {}) {
  if (body === null && allowNull) return new Uint8Array();
  if (types.isProxy(body) || !types.isUint8Array(body)
      || Object.getPrototypeOf(body) !== Uint8Array.prototype) throw new TypeError('Invalid bytes.');
  const length = byteLength.call(body);
  if (length > maxBytes || types.isSharedArrayBuffer(storage.call(body))
      || Reflect.ownKeys(body).length !== length) throw new TypeError('Invalid bytes.');
  for (let index = 0; index < length; index += 1) {
    const descriptor = Object.getOwnPropertyDescriptor(body, index);
    if (!descriptor || !descriptor.enumerable || !Object.hasOwn(descriptor, 'value')) {
      throw new TypeError('Invalid bytes.');
    }
  }
  const copy = new Uint8Array(length);
  Uint8Array.prototype.set.call(copy, body);
  return copy;
}

export function validateNativeSignal(signal) {
  signalAborted(signal);
  return signal;
}

export function checkAbort(signal) {
  if (signalAborted(signal)) throw new TypeError('Cancelled.');
}
