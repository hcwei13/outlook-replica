import { types } from 'node:util';

// Ordinary Host data only. Native intrinsics are trusted, not a JS sandbox.
export function dataRecord(value) {
  if (!value || typeof value !== 'object' || types.isProxy(value) || Array.isArray(value)) return false;
  const prototype = Object.getPrototypeOf(value);
  if (prototype !== Object.prototype && prototype !== null) return false;
  return Reflect.ownKeys(value).every(key => {
    const descriptor = Object.getOwnPropertyDescriptor(value, key);
    return typeof key === 'string' && key.isWellFormed() && descriptor.enumerable
      && Object.hasOwn(descriptor, 'value');
  });
}

export function fields(value, required, optional = []) {
  return dataRecord(value) && required.every(key => Object.hasOwn(value, key))
    && Object.keys(value).every(key => required.includes(key) || optional.includes(key));
}

export function denseArray(value, maximum = Number.MAX_SAFE_INTEGER) {
  if (types.isProxy(value) || !Array.isArray(value) || Object.getPrototypeOf(value) !== Array.prototype
      || value.length > maximum || Reflect.ownKeys(value).length !== value.length + 1) return false;
  for (let index = 0; index < value.length; index += 1) {
    const descriptor = Object.getOwnPropertyDescriptor(value, index);
    if (!descriptor || !descriptor.enumerable || !Object.hasOwn(descriptor, 'value')) return false;
  }
  return true;
}

export function scalarString(value, minimum = 0, maximum = Number.MAX_SAFE_INTEGER) {
  if (typeof value !== 'string' || !value.isWellFormed()) return false;
  let count = 0;
  for (const scalar of value) {
    count += 1;
    if (count > maximum) return false;
  }
  return count >= minimum;
}

const typedArray = Object.getPrototypeOf(Uint8Array.prototype);
const byteLength = Object.getOwnPropertyDescriptor(typedArray, 'byteLength').get;
const storage = Object.getOwnPropertyDescriptor(typedArray, 'buffer').get;
const aborted = Object.getOwnPropertyDescriptor(AbortSignal.prototype, 'aborted').get;

// Never invoke a supplied iterator, species, buffer/length shadow or signal method.
export function copyBytes(value, maximum = Number.MAX_SAFE_INTEGER) {
  if (types.isProxy(value) || !types.isUint8Array(value)) throw new TypeError('Invalid byte storage.');
  const length = byteLength.call(value);
  if (length > maximum || types.isSharedArrayBuffer(storage.call(value))) throw new TypeError('Invalid byte storage.');
  const copy = new Uint8Array(length);
  Uint8Array.prototype.set.call(copy, value); // Also rejects detached storage.
  return copy;
}

export function signalAborted(signal) {
  if (signal === undefined) return false;
  if (types.isProxy(signal)) throw new TypeError('Invalid cancellation signal.');
  return aborted.call(signal); // Native brand check, not instanceof or a shadowed getter.
}
