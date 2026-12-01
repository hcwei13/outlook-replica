# Phase 5 — Multi-Principal Host Runtime & Long-Horizon Endurance

A single-user in-process core (`backend-v0.N`) is **not** ready for a 60-agent, multi-month simulation. Integrating a replica cleanly into an agent platform (such as OfficeTown) requires a four-layer host architecture and battle-tested endurance engineering.

## 1. Four-Layer Multi-Principal Architecture

```text
┌─────────────────────────────────────────────────────────────────────────┐
│ Layer 4: Agent Surfaces (Fail-Closed, Zero Credentials)                 │
│  ├─ NPC native runtime tools (scoped by role & tool_profile)            │
│  ├─ Host-private MCP sidecar + Unix-socket relay (zero secrets in .mcp) │
│  └─ Optional CLI / Host-authenticated local HTTP                        │
└───────────────────────────────────▲─────────────────────────────────────┘
                                    │ per-wake capability + operation_id
┌───────────────────────────────────┴─────────────────────────────────────┐
│ Layer 3: Host Coordinator & Deployment Supervisor (Python / Host Lang)  │
│  ├─ Immutable Principal / Task / Attempt binding (model cannot switch!) │
│  ├─ Current-policy ACL check & cross-principal delivery / shared state  │
│  ├─ Durable wake/stage journals (WAL SQLite / O(Δ) JSONL cursors)       │
│  ├─ Admission gate, drain, restart supervisor (TERM→KILL→group witness) │
│  └─ Host-only ops: capacity, failed-rule repair, managed storage cutover│
└───────────────────────────────────▲─────────────────────────────────────┘
                                    │ short AF_UNIX socket + epoch fencing
┌───────────────────────────────────┴─────────────────────────────────────┐
│ Layer 2: Multi-Principal Owner Daemon (Node / Python Service)           │
│  ├─ Exclusive flock deployment lease (owner.lock) + random owner_epoch  │
│  ├─ Per-mailbox serialized FIFO dispatch queue + bounded queued limit   │
│  ├─ HMAC-signed checkpoints + segmented active / history / receipt store│
│  └─ Fenced persistence (PERSISTENCE_UNKNOWN locks mailbox until restart)│
└───────────────────────────────────▲─────────────────────────────────────┘
                                    │
┌───────────────────────────────────┴─────────────────────────────────────┐
│ Layer 1: Pure Per-Principal State Owner (owner-v0.N)                    │
│  └─ Composed domain cores (mail, folders, contacts, calendar, settings) │
└─────────────────────────────────────────────────────────────────────────┘
```

### Non-Negotiable Isolation & Identity Rules
- **Three distinct authority tokens**:
  1. Session control token (`x-officetown-session-control` / env-only, never in prompts/logs/CLI args)
  2. Actor bridge capability
  3. Per-app Principal capability & `tool_profile` (e.g., `mail` 11 / `local_app` 40 / `local_app_v2` 42 / `local_app_v3` 53)
- **Credential-free SUT MCP access**: When external agent harnesses (e.g. Claude Code / Codex / Pi SUT) need access to the app replica, mount a Host-private MCP sidecar behind a Unix-domain socket relay (`mcp_socket_relay`). Put **only the socket path** in `.mcp.json` — zero bearer tokens, API keys, or principal-switching arguments!
- **Explicit opt-in & immutable profile anchor**: Keep new app replicas default-off (`--outlook-config` / `--app-suite-config`). Pin `world_id`, `tenant_id`, `mailboxes`, `tool_profile`, `storage_backend`, and delivery mode into an immutable deployment anchor so an existing world can never silently widen permissions or change profiles by flipping a CLI flag.

## 2. Idempotency, Crash Semantics & Recovery (`not_started` vs `unknown`)

Every mutating operation must carry a deterministic `operation_id` bound to `(principal, task, attempt, method, canonical_args)`:

1. **Idempotent replay**: Re-sending the exact same `(operation_id, request_digest)` returns the cached result/error without re-executing. Re-sending the same `operation_id` with a *different* `request_digest` hard-rejects with `OPERATION_CONFLICT`.
2. **Critical pre-dispatch distinction (`SessionPreDispatchUnavailable`)**:
   - If a pre-dispatch health/readiness probe fails **before** the request ever entered the owner service (`request_started=False`), classify the operation as `not_started` — safe to re-attempt cleanly.
   - If transport drops, times out, or returns `PERSISTENCE_UNKNOWN` **after** dispatch started, classify as `unknown` and fence the owner/operation.
   - **Never** automatically retry an `unknown` operation under a brand-new `operation_id`, and **never** manually edit a journal row from `unknown` to `closed`. Recover strictly via the original coordinator with the same identity, `operation_id`, and arguments.
3. **Bounded `operation_id` length**: Ensure generated IDs stay under wire schema limits (e.g., `<= 256` chars — Outlook/Wave 1 hit HTTP 422 when compound `COMMS_TOOLS` operation IDs exceeded 256 bytes).

## 3. Battle-Tested Endurance Checklist (60+ Agents, Multi-Month Runs)

Every one of these six issues actually broke real 60-NPC multi-week/multi-month OfficeTown simulations until fixed at the root cause. Build them into your replica from Day 1:

### A. Never Leak `AsyncLocalStorage` Per Wake/Request
- **Failure mode observed**: Creating `new AsyncLocalStorage()` inside each per-wake transport instance caused V8's `AsyncLocalStorage._propagate` / `promiseInitHook` + GC to consume **77% CPU**, balloon RSS to **2.55 GB**, and stall `/health` to **18,009 ms** after ~10k wakes.
- **Required fix**: Use **one module-level `AsyncLocalStorage` singleton** per transport class (e.g., `sharedOutlookScopes`, `sharedAppSuiteScopes`) storing `{ owner: this, ... }` and guard reads with `scope?.owner === this`. Result: `/health` stays at **~1 ms** and RSS flat at **~250–300 MB** over 50,000+ wakes.

### B. Make `list_tools` and Read-Only Tools Pure Fast Paths
- **Failure mode observed**: `list_tools` opened a native owner session and wrote a checkpoint on every wake; on wake #65 it exhausted `lifetime_native_connections = 64` (`INVALID_CONFIGURATION`)! Similarly, routing read-only app calls through the serialized write-stage lock starved concurrent wakes.
- **Required fix**:
  - `list_tools` returns the immutable native catalog filtered by profile **without** calling `openSession()`, incrementing connection counters, or persisting checkpoints, and caches it keyed by `(mailbox_id, owner_epoch)`.
  - For non-upload native calls, reuse a principal-scoped session binding (`principal-mail:<principal_id>`) while keeping exact `(task_id, attempt_id)` binding for stateful upload sessions.
  - Give `READ_ONLY_APP_TOOLS` a lock-free / read-only fast path that skips durable write-stage journals.

### C. Use $O(\Delta)$ Incremental Cursors on All Append-Only Journals
- **Failure mode observed**: Scanning `wake_journal.jsonl` / `stage_journal.jsonl` from byte 0 on every wake (`unresolved_operations()`) became $O(N^2)$ and slowed down linearly over multi-day runs.
- **Required fix**: Maintain an in-memory incremental byte-offset cursor with `os.open(..., O_RDONLY | O_NOFOLLOW)` and `(st_dev, st_ino, st_size)` verification; reset only if inode changes or file shrinks. Also make `HOST_WAKE_JOURNAL_MAX_BYTES` (e.g. 64 MiB–1 GiB) and `HOME_OPERATION_LIMIT` (up to 1,000,000) configurable for multi-month horizons.

### D. Reopen Storage Cleanly Across Supervisor Restarts
- **Failure mode observed**: After `stop()` closed SQLite connections, a supervisor restart called `open_admission()` / `_save()` on a closed connection; tight 2s `/health` timeouts + single-threaded UDS servers triggered restart cascades under load.
- **Required fix**:
  - Add `_ensure_stage_conn_locked()` to lazily reopen WAL-mode SQLite on restart.
  - Serve Unix-domain socket daemons with a bounded `ThreadPoolExecutor(max_workers=16)` and `listen(128)`.
  - Set `/health` and UDS client timeouts realistically (e.g., `15s`; pre-dispatch probe `30s`) and **always log the exact restart reason**.
  - Suppress noisy `/health` access logs so logs remain readable over weeks.
  - Keep `TMPDIR` short under `/tmp` so UDS paths stay safely below Linux's 108-byte `AF_UNIX` cap.

### E. Segmented Storage & Managed Cutover (Not Monolithic Rewrites)
- Split durable storage into three pieces (`segmented_v1`):
  1. Compact **active state snapshot** (fast restore & bounded checkpoint size),
  2. Compressed **authenticated history segments** (never drop audit trail),
  3. **Indexed idempotency receipts** (fast lookup without linear scans).
- When upgrading legacy monolithic storage, implement a **managed online cutover** (short write-pause, not false "zero downtime"):
  `requested → drained → imported → authority_switched → complete`
  - Hold deployment exclusive lease across drain → stop old owner → authenticated import → retire old source → signed journal authority switch → start & health-check successor.
  - Never allow deleting anchor/retirement markers to resurrect an old writer.

### F. Host-Only Controlled Repair for Deterministically Failed Effects
- Multi-step effects (e.g., inbound delivery → native calendar projection → native mail → inbox rules → readback → actor delivery → outbox ACK) are **not** cross-store atomic transactions.
- Expose a **Host-only Python/API repair method** guarded by live policy + CAS `expected_version` + durable `repair_id`:
  - Only allow repairing **deterministically `failed`** plans (never `unknown`/`pending` — recover those under the original `operation_id` first!).
  - Preserve completed prefixes, original errors, and audit IDs; never skip actions or re-run completed steps; only ACK the outbox after the full projection barrier succeeds.

### G. Process Ownership & Clean Shutdown
- Launch owned daemons in their own process group/session (`setsid`); shut down with `SIGTERM → grace → SIGKILL` and wait for group exit witness before releasing the deployment lease.
- Never claim ownership is released if a stop/drain timed out; refuse replacement leases until exit is witnessed.
