import { ADAPTER as PREDECESSOR } from '../adapter-v0.2/contract.mjs';

export { OPERATIONS, PATTERNS, SETTINGS_OPERATIONS, listTools } from '../adapter-v0.2/contract.mjs';
export const ADAPTER = Object.freeze({ ...PREDECESSOR, version: '0.3.0' });
