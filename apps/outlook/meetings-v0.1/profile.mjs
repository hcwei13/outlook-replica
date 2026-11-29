export const PROFILE = Object.freeze({
  id: 'app-replica.outlook-meetings-state', version: '0.1.0',
  policy: 'MI1-0.1', synthetic: true,
});

export const LIMITS = Object.freeze({
  requestBytes: 65536, jsonDepth: 8, rosterMembers: 5, attendees: 4,
  meetings: 16, activeVersion: 63, cancelledVersion: 64, replySequence: 16,
  stateBytes: 262144, history: 256, historyBytes: 4194304,
  snapshots: 16, snapshotBytes: 4194304, configurationBytes: 524288,
  hostReadbackBytes: 8388608, lastId: 9007199254740990,
});
