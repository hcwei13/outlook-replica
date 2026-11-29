import { CONTACT_FIELDS } from '../contacts-v0.1/profile.mjs';

export { CONTACT_FIELDS };
export const PROFILE = Object.freeze({
  id: 'app-replica.outlook-contact-query', version: '0.2.0-contact-query.1',
  contract: 'CQ2-0.1', synthetic: true,
});

export const COLLECTION = '/v1.0/me/contacts';
export const QUERY_KEYS = Object.freeze(['$select', '$filter', '$orderby', '$top', '$skip']);
export const FILTER_FIELDS = Object.freeze(['displayName', 'companyName']);
export const FILTER_OPERATORS = Object.freeze(['eq', 'startswith']);
export const ORDERS = Object.freeze(['id asc', 'id desc', 'displayName asc', 'displayName desc']);
export const LIMITS = Object.freeze({ targetCharacters: 4096, pageSize: 128, filterScalars: 256 });
