export const PROFILE = Object.freeze({
  id: 'app-replica.outlook-mi-mcp-inprocess', version: '0.1.0',
  protocolVersion: '2025-06-18', adapterVersion: '0.1.0',
  qualification: 'synthetic_protocol_unqualified',
});

export const LIMITS = Object.freeze({
  frameBytes: 262144, outputFrameBytes: 262144, jsonDepth: 32, idBytes: 256,
  sessionFrames: 8192, sessionRequestIds: 4096, transportLeases: 4,
  callTimeoutMs: 30000, responseBodyBytes: 131072, responseHeaderCount: 128,
  responseHeaderBytes: 32768, sessions: 5,
});

export const RPC = Object.freeze({
  INVALID_REQUEST: -32600, METHOD_NOT_FOUND: -32601, INVALID_PARAMS: -32602,
  INTERNAL_ERROR: -32603, HOST_FAILURE: -32000, CAPACITY: -32001,
  NOT_INITIALIZED: -32002, DEADLINE_EXCEEDED: -32004, RESPONSE_LIMIT: -32005,
});
