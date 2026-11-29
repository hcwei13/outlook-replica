// F-C1.0: bounded LOCAL folders over the D028/D026 mail and query state.
import { LIMITS as PREDECESSOR_LIMITS, METHODS as PREDECESSOR_METHODS,
  PROFILE as PREDECESSOR_PROFILE } from '../backend-query-v0.1/profile.mjs';

export { ATTACHMENT_FIELDS, CREATE_FIELDS, CREATE_OPTIONAL_FIELDS, FIELDS,
  PATCH_FIELDS, SCOPES } from '../backend-query-v0.1/profile.mjs';

export const SEED_SCHEMA = 'F-C1.0';
export const PROFILE = Object.freeze({ ...PREDECESSOR_PROFILE,
  version: '0.7.2-folders.1', adapterId: 'app-replica.outlook-unified-adapter',
  adapterVersion: '0.1.0', folderIdPrefix: 'ar.synthetic.folder.fc1.',
});
export const FOLDER_FIELDS = Object.freeze([
  'id', 'displayName', 'parentFolderId', 'childFolderCount',
  'totalItemCount', 'unreadItemCount', 'isHidden',
]);
export const METHODS = Object.freeze({ ...PREDECESSOR_METHODS,
  'folders.list_root': 'GET', 'folders.get': 'GET', 'folders.create_root': 'POST',
  'folders.list_children': 'GET', 'folders.create_child': 'POST',
  'folders.rename': 'PATCH', 'folders.move': 'POST', 'folders.delete': 'DELETE',
});
export const LIMITS = Object.freeze({ ...PREDECESSOR_LIMITS,
  folderDepth: 8, folderNameBytes: 255, folderRequestBytes: 65536,
  responseBytes: 131072, wireBytes: 262144, bindingScalars: 256,
});
