"""MCP stdio proxy, without mailbox construction or Host administration APIs.

One bounded JSON-RPC document per line. Calls execute serially. Cancellation
notifications do not roll back a dispatched HTTP operation. Recover by receipt.
"""

from __future__ import annotations

import hashlib
import json
import uuid
from typing import Any, BinaryIO, TextIO

from .client import MAX_BYTES, ClientError, OutlookClient, decode_json, identifier

PROTOCOLS = ("2024-11-05", "2025-03-26", "2025-06-18")
RECEIPT_TOOL = "officetown_outlook_operation"
MAX_CALLS = 4096
MAX_OUTPUT_BYTES = 16 * 1024 * 1024
HOST_OUTPUT_SCHEMA = {
    "type": "object",
    "properties": {"ok": {"type": "boolean"}, "result": {}, "receipt": {"type": "object"},
                   "operation_id": {"type": "string"}, "error": {"type": "string"},
                   "error_code": {"type": "string"}},
    "required": ["ok"],
}
RECEIPT_SPEC = {
    "name": RECEIPT_TOOL,
    "description": "Read the original Host operation receipt. Acceptance, delivery and reading are separate facts.",
    "inputSchema": {"type": "object", "properties": {"operation_id": {"type": "string"}},
                    "required": ["operation_id"], "additionalProperties": False},
    "outputSchema": HOST_OUTPUT_SCHEMA,
}


def _error(request_id: Any, code: int, message: str) -> dict[str, Any]:
    return {"jsonrpc": "2.0", "id": request_id, "error": {"code": code, "message": message}}


class McpProxy:
    def __init__(self, client: OutlookClient):
        self.client = client
        self.initialized = False
        self.session = uuid.uuid4().hex
        # Bound memory and prevent a reused request ID from silently changing intent.
        self.calls: dict[str, str] = {}

    def handle(self, request: Any) -> dict[str, Any] | None:
        if not isinstance(request, dict) or request.get("jsonrpc") != "2.0":
            return _error(None, -32600, "Invalid JSON-RPC request")
        request_id = request.get("id")
        method = request.get("method")
        if not isinstance(method, str):
            return _error(None, -32600, "Invalid JSON-RPC method")
        if "id" not in request:
            # Notifications (including cancellation) never create mailbox effects.
            return None
        if type(request_id) not in (str, int) or (isinstance(request_id, str) and len(request_id) > 256):
            return _error(None, -32600, "Invalid request ID")
        params = request.get("params", {})
        if not isinstance(params, dict):
            return _error(request_id, -32602, "Parameters must be an object")
        try:
            if method == "initialize":
                if self.initialized:
                    return _error(request_id, -32600, "Already initialized")
                requested = params.get("protocolVersion")
                version = requested if requested in PROTOCOLS else PROTOCOLS[-1]
                self.initialized = True
                result: dict[str, Any] = {
                    "protocolVersion": version, "capabilities": {"tools": {"listChanged": False}},
                    "serverInfo": {"name": "officetown-outlook-http-proxy", "version": "0.1.0"},
                    "instructions": "All tools use the same Host-bound mailbox. Preserve operation IDs; accepted is not delivered. Cancellation is not rollback.",
                }
            elif method == "ping":
                result = {}
            elif not self.initialized:
                return _error(request_id, -32000, "Initialize before using tools")
            elif method == "tools/list":
                if params.get("cursor") is not None:
                    return _error(request_id, -32602, "This bounded catalog does not support cursors")
                envelope = self.client.list_tools()
                if not envelope.get("ok"):
                    return _error(request_id, -32000, "Host tool catalog unavailable or unauthorized")
                catalog = envelope.get("result")
                tools = catalog.get("tools") if isinstance(catalog, dict) else None
                if (not isinstance(tools, list) or len(tools) > 256 or any(
                    not isinstance(tool, dict) or not isinstance(tool.get("name"), str)
                    or not tool["name"].startswith("outlook_") or not isinstance(tool.get("inputSchema"), dict)
                    for tool in tools
                )):
                    return _error(request_id, -32000, "Invalid Host tool catalog")
                # Native input schemas stay exact. The proxy returns a Host
                # envelope, not the native HTTP body's structuredContent; its
                # advertised output schema must describe that actual boundary.
                result = {"tools": [{**tool, "outputSchema": HOST_OUTPUT_SCHEMA} for tool in tools] + [RECEIPT_SPEC]}
            elif method == "tools/call":
                result = self._call(request_id, params)
            else:
                return _error(request_id, -32601, "Method not supported")
            return {"jsonrpc": "2.0", "id": request_id, "result": result}
        except ClientError as error:
            return _error(request_id, -32602, str(error))

    def _call(self, request_id: str | int, params: dict[str, Any]) -> dict[str, Any]:
        name = params.get("name")
        arguments = params.get("arguments", {})
        if not isinstance(arguments, dict):
            raise ClientError("Tool arguments must be a JSON object")
        key = json.dumps(request_id)
        digest = hashlib.sha256(json.dumps(params, sort_keys=True, ensure_ascii=True, allow_nan=False).encode()).hexdigest()
        previous = self.calls.get(key)
        if previous is not None and previous != digest:
            raise ClientError("Request ID was reused for a different intent")
        if previous is None and len(self.calls) >= MAX_CALLS:
            raise ClientError("MCP call budget exhausted; reconnect and preserve original operation IDs")
        self.calls[key] = digest
        if name == RECEIPT_TOOL:
            if set(arguments) != {"operation_id"}:
                raise ClientError("Receipt tool accepts only operation_id")
            envelope = self.client.receipt(arguments["operation_id"])
        else:
            meta = params.get("_meta", {})
            if not isinstance(meta, dict):
                raise ClientError("Tool metadata must be an object")
            operation_id = meta.get("officetown/operation_id")
            if operation_id is None:
                operation_id = "mcp:" + hashlib.sha256(f"{self.session}:{key}".encode()).hexdigest()
            identifier(operation_id, "operation ID")
            envelope = self.client.call(name, arguments, operation_id)
            # Include the ID even for a refusal without a native receipt, so the
            # caller can recover a lost response using the original operation.
            envelope = {**envelope, "operation_id": operation_id}
        return {"content": [{"type": "text", "text": json.dumps(envelope, ensure_ascii=True, allow_nan=False)}],
                "structuredContent": envelope, "isError": not envelope["ok"]}


def serve(client: OutlookClient, source: BinaryIO, sink: TextIO) -> int:
    proxy = McpProxy(client)
    while True:
        raw = source.readline(MAX_BYTES + 1)
        if not raw:
            return 0
        if len(raw) > MAX_BYTES:
            sink.write(json.dumps(_error(None, -32600, "Request exceeds byte limit")) + "\n")
            sink.flush()
            return 2  # Do not parse a remainder as a new request.
        try:
            request = decode_json(raw)
            response = proxy.handle(request)
        except ClientError:
            response = _error(None, -32700, "Invalid JSON document")
        if response is not None:
            encoded = json.dumps(response, ensure_ascii=True, allow_nan=False)
            if len(encoded.encode("utf-8")) > MAX_OUTPUT_BYTES:
                encoded = json.dumps(_error(response.get("id"), -32000, "Response exceeds byte limit; query original receipt"))
            sink.write(encoded + "\n")
            sink.flush()


if __name__ == "__main__":
    from .__main__ import main
    raise SystemExit(main(["mcp"]))
