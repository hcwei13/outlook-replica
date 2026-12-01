"""Usage: uv run python -m officetown.outlook_clients {tools,call,receipt,mcp}."""

from __future__ import annotations

import argparse
import json
import sys

from .client import MAX_BYTES, ClientConfig, ClientError, OutlookClient, decode_json


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Thin Outlook client; Host credentials come from environment only")
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("tools", help="List Host-admitted native tools")
    call = commands.add_parser("call", help="Read arguments as a JSON object from stdin")
    call.add_argument("--name", required=True)
    call.add_argument("--operation-id", required=True, help="Stable operation ID; reuse verbatim when recovering")
    receipt = commands.add_parser("receipt", help="Read original operation state; not a new send")
    receipt.add_argument("operation_id")
    commands.add_parser("mcp", help="Serve a bounded JSON-line MCP stdio proxy")
    args = parser.parse_args(argv)
    try:
        client = OutlookClient(ClientConfig.from_env())
        if args.command == "mcp":
            from .mcp import serve
            return serve(client, sys.stdin.buffer, sys.stdout)
        if args.command == "tools":
            result = client.list_tools()
        elif args.command == "receipt":
            result = client.receipt(args.operation_id)
        else:
            raw = sys.stdin.buffer.read(MAX_BYTES + 1)
            if len(raw) > MAX_BYTES:
                raise ClientError("Arguments exceed transport byte limit")
            result = client.call(args.name, decode_json(raw), args.operation_id)
        print(json.dumps(result, ensure_ascii=True, allow_nan=False))
        return 0 if result["ok"] else 1
    except ClientError as error:
        print(json.dumps({"ok": False, "error_code": "outlook_client_config_or_input", "error": str(error)}),
              file=sys.stderr if args.command == "mcp" else sys.stdout)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
