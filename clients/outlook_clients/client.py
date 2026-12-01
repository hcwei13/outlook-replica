"""Bounded, loopback-only HTTP transport; never connects to Host IPC directly."""

from __future__ import annotations

import http.client
import json
import math
import os
import re
from dataclasses import dataclass, field
from typing import Any, Mapping
from urllib.parse import quote, urlsplit

MAX_BYTES = 4 * 1024 * 1024
ID_PATTERN = re.compile(r"[A-Za-z0-9_][A-Za-z0-9_.:-]{0,255}\Z")


class ClientError(ValueError):
    """A safe local validation failure (no transport exception details)."""


def identifier(value: Any, label: str) -> str:
    if not isinstance(value, str) or not ID_PATTERN.fullmatch(value):
        raise ClientError(f"Invalid {label}; expected a bounded identifier")
    return value


def _unique_object(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for key, value in pairs:
        if key in result:
            raise ClientError("Duplicate JSON object key")
        result[key] = value
    return result


def _finite_float(value: str) -> float:
    number = float(value)
    if not math.isfinite(number):
        raise ClientError("Non-finite JSON number")
    return number


def _reject_constant(_value: str) -> None:
    raise ClientError("Non-finite JSON number")


def decode_json(data: bytes | str) -> Any:
    try:
        return json.loads(data, object_pairs_hook=_unique_object, parse_float=_finite_float,
                          parse_constant=_reject_constant)
    except (ValueError, UnicodeError, RecursionError):
        raise ClientError("Invalid bounded JSON document") from None


@dataclass(frozen=True)
class ClientConfig:
    bridge_url: str
    npc_id: str
    capability: str = field(repr=False)
    timeout: float = 30.0

    def __post_init__(self) -> None:
        try:
            parsed = urlsplit(self.bridge_url)
            port = parsed.port if parsed.port is not None else 80
            valid = (bool(re.fullmatch(r"http://(?:127\.0\.0\.1|\[::1\])(?::[0-9]{1,5})?/?", self.bridge_url))
                     and parsed.scheme == "http" and parsed.hostname in {"127.0.0.1", "::1"}
                     and not parsed.username and not parsed.password and not parsed.query
                     and not parsed.fragment and parsed.path in {"", "/"}
                     and 1 <= port <= 65535 and "\\" not in self.bridge_url)
        except ValueError:
            valid = False
        if not valid:
            raise ClientError("Require an explicit literal-loopback HTTP bridge origin")
        identifier(self.npc_id, "NPC ID")
        if not isinstance(self.capability, str) or not re.fullmatch(r"[\x21-\x7e]{1,2048}", self.capability):
            raise ClientError("Require a Host-provided Outlook capability")
        if not 0 < self.timeout <= 60:
            raise ClientError("Timeout must be greater than zero and at most 60 seconds")

    @classmethod
    def from_env(cls, env: Mapping[str, str] | None = None) -> ClientConfig:
        source = os.environ if env is None else env
        names = ("OFFICETOWN_OUTLOOK_BRIDGE_URL", "OFFICETOWN_OUTLOOK_NPC_ID", "OFFICETOWN_OUTLOOK_CAPABILITY")
        if any(not source.get(name) for name in names):
            raise ClientError("Outlook is disabled without explicit bridge, NPC and Host capability configuration")
        return cls(*(source[name] for name in names))


class OutlookClient:
    def __init__(self, config: ClientConfig):
        self.config = config

    def list_tools(self) -> dict[str, Any]:
        return self._request("GET", "tools")

    def call(self, name: str, arguments: dict[str, Any], operation_id: str) -> dict[str, Any]:
        if not isinstance(name, str) or not re.fullmatch(r"outlook_[A-Za-z0-9_]{1,120}", name):
            raise ClientError("Expected a native Outlook tool name")
        if not isinstance(arguments, dict):
            raise ClientError("Tool arguments must be a JSON object")
        identifier(operation_id, "operation ID")
        return self._request("POST", "call", {"name": name, "arguments": arguments, "operation_id": operation_id})

    def receipt(self, operation_id: str) -> dict[str, Any]:
        identifier(operation_id, "operation ID")
        return self._request("GET", f"operations/{quote(operation_id, safe='')}")

    def _request(self, method: str, suffix: str, body: dict[str, Any] | None = None) -> dict[str, Any]:
        encoded = None
        if body is not None:
            try:
                encoded = json.dumps(body, separators=(",", ":"), allow_nan=False).encode("utf-8")
            except (TypeError, ValueError, UnicodeError, RecursionError):
                raise ClientError("Request must contain finite JSON values") from None
            if len(encoded) > MAX_BYTES:
                raise ClientError("Request exceeds transport byte limit")
        parsed = urlsplit(self.config.bridge_url)
        connection = http.client.HTTPConnection(parsed.hostname, parsed.port or 80, timeout=self.config.timeout)
        path = f"/npc/{quote(self.config.npc_id, safe='')}/outlook/{suffix}"
        try:
            connection.request(method, path, body=encoded, headers={
                "Content-Type": "application/json", "Accept": "application/json",
                "X-Officetown-Outlook-Capability": self.config.capability,
            })
            response = connection.getresponse()
            # http.client never follows redirects and never consults proxy env.
            if 300 <= response.status < 400:
                return self._failure("outlook_redirect_refused", body)
            data = response.read(MAX_BYTES + 1)
            if len(data) > MAX_BYTES:
                return self._failure("outlook_response_too_large", body)
            envelope = decode_json(data)
            if not isinstance(envelope, dict) or type(envelope.get("ok")) is not bool:
                return self._failure("outlook_invalid_envelope", body)
            if not 200 <= response.status < 300 and envelope["ok"]:
                return self._failure("outlook_invalid_envelope", body)
            return envelope
        except (OSError, http.client.HTTPException, ClientError):
            return self._failure("outlook_transport_unknown" if body else "outlook_transport_unavailable", body)
        finally:
            connection.close()

    @staticmethod
    def _failure(code: str, body: dict[str, Any] | None) -> dict[str, Any]:
        envelope: dict[str, Any] = {"ok": False, "error_code": code,
            "error": "Outlook response unavailable; no automatic retry was made."}
        if body:
            envelope["receipt"] = {"operation_id": body["operation_id"], "phase": "unknown"}
        return envelope
