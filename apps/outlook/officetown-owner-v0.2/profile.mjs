export * from '../backend-unified-mail-actions-v0.1/profile.mjs';
import { PROFILE as BASE, LIMITS as BASE_LIMITS } from '../backend-unified-mail-actions-v0.1/profile.mjs';

export const PROFILE = Object.freeze({ ...BASE, id: 'outlook.officetown-owner.local', version: '0.2' });
// Raw JSON envelope only. Decoded attachment, metadata, state and journal limits
// stay inherited; callers still pass the ordinary strict semantic validators.
export const LIMITS = Object.freeze({ ...BASE_LIMITS, createRequestBytes: 512 * 1024 });
