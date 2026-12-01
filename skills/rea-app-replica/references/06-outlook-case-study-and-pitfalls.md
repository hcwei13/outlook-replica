# Outlook Case Study (D001–D068) & Battle-Tested Pitfalls

A concrete reference map showing how the **OfficeTown Outlook (`microsoft-outlook-m365`)** campaign applied this workflow—including every major surprise and how it was resolved without compromising honesty or rigor.

## 1. Campaign Timeline at a Glance

| Phase / Decisions | What Happened | Concrete Artifacts & Numbers | Key Lesson |
| --- | --- | --- | --- |
| **D001–D012**<br>Toolchain & Isolation | Installed `rea-agents@6.8.0` on isolated Node `24.22.1`, Playwright Chromium `145`, `uv` Python `3.12`, optional native providers (Ghidra/jadx/Kuna/Cutter/Unblob/JEB CE/IDA Free). | Loopback `check-rea` PASS (`229` tools / `6` prompts); Chromium 8-check PASS via short-`TMPDIR` wrapper; uv-adapted Docker smoke PASS. | Full Chromium SIGTRAPs under long `TMPDIR`; `rea-agents` export hard-codes `apt` Python; install only providers needed by target surface. |
| **D013–D014**<br>Spec & Source Pinning | Scoped `microsoft-outlook-m365` → Microsoft Graph v1.0 + shared pinned MCP adapter; pinned 25+9 official Microsoft Graph docs at commit `a6930312…`. | `APP_SPEC.md`, `OPERATIONS.json`, `SOURCES.json`, `DETAIL_SOURCES.json`, `CONTRACT_DETAILS.md`, `REA_PLAN.json`. | Keep official doc conflicts & unknowns visible; never claim a doc commit equals live cloud build. |
| **D015–D017**<br>Adapter → Minimal Core → MCP Stdio | Built `adapter` (10 mail mappings + catalog), `backend v0.1` (4 partial ops + Host CAS/history), `mcp v0.1` (restricted stdio `2025-06-18`). | `535` unit tests + `13` official MCP SDK interop + `29` chunked codec tests (reported separately); immutable `PIN.json`s. | Separate wrapper PIN from backend PIN and protocol PIN; preserve raw `202`/`204` zero-byte bodies. |
| **D018–D026**<br>Bounded Mail & Settings Slices | Incrementally added immutable successors: `v0.2` create/move (`976` tests), `v0.3` send `202` (`1,591`), `settings v0.1` (`2,920`), `v0.4` send_draft/reply/2-stage delete (`4,349`), `v0.5` small `fileAttachment` (`6,854`), `v0.6` Bcc (`8,251`), `v0.7` same-request JSON attachments (`9,906`). | 19 frozen roots / 157 files; 17 distinct partial ops; 4-stage reviews, `BINDING`, `CHECK`, `SEAL` per batch; `fidelity=0` kept honest throughout. | Small vertical slices with pre-batch snapshots + revoked-Proxy hostile tests catch subtle defects early (CR01). |
| **D027–D044**<br>Parallel Domain Slices + Live OWA REA | Built MIME, Query/Filter/Search, Folders, Contacts, Calendar recurrence (daily/weekly/monthly/yearly/exceptions/DST), Meetings, Upload Sessions. Simultaneously ran **2 real OWA live REA captures**. | OWA live captures: `ev_10f90…` (15/63 steps), `ev_be7a0…` (81/81 steps, `8,192` tx limit hit, `96 MiB` coverage cap); single-origin POST `/service.svc` subsets yielded `writes.served=0, withheld=1 (no-state-target)`. Raw 40 files / 165.6 MB sanitized, hashed & cleaned up (`RAW-CLEANUP-002.json`). | **Huge real-world insight**: OWA UI uses private `POST /service.svc` RPC, NOT Graph v1.0! UI step completion ≠ server persistence (`GetItem` returned unchanged text). Never fake fidelity when live capture hits protocol limits. |
| **D048–D068**<br>Unified Merge & Multi-Principal Host Runtime | Merged domains into `unified-v0.4` → `officetown-owner-v0.4` + `officetown-service-v0.6` (`segmented_v1` + `native_calendar_v1` + Host controlled rule repair + online storage cutover) + Python `coordinator` + TS `npc-runtime` + CLI/MCP/HTTP clients (`11`/`40`/`42`/`53` profiles). | Final local gates: `937` Python + `170` native tests (Update068); `complete/reference/fidelity=0` still tracked separately. | Keep `owner`, `service`, `coordinator`, and `client surfaces` cleanly separated; default-off opt-in config with immutable anchor. |
| **2026-11-24 – 11-30**<br>60-Agent Multi-Month Live Simulations | Mounted all 60 principals on Outlook `local_app_v3` + Wave 1 App Suite (`slack`, `google_sheets`, `salesforce`, `zendesk`) + credential-free SUT MCP relay. | Completed 100% 2-month (61d / `1,464`h, `32,855` wakes, `0` crashes) and ran half-year sim past 53% (`49,882` wakes, `30,433` closed Outlook ops, `0` unresolved `unknown` ops). | Live multi-day soak exposed 4 systemic endurance bugs invisible to unit tests (below). |

---

## 2. Top 10 Hard-Won Pitfalls (Avoid These in Your Next REA Project)

1. **Pitfall: Assuming a Web UI speaks its Public REST API**
   - *What happened*: OWA spoke `POST /service.svc` with `x-owa-urlpostdata` instead of Graph v1.0.
   - *Fix*: Passively observe network traffic first (`inspect_web_page` / `observe_web_session`). Keep public REST HAR capture and web UI capture on separate tracks.

2. **Pitfall: Trusting UI `status: "completed"` Without Server-ID Readback**
   - *What happened*: 81/81 OWA scenario steps completed cleanly, yet server `GetItem` still returned the unedited draft body and no `UpdateItem` ever fired.
   - *Fix*: Always verify server-side persistence by matching returned object IDs in `GetItem`/list readbacks—never equate UI step success with business mutation.

3. **Pitfall: Hitting REA's 8,192 Transaction Limit / 96 MiB Projection Limit**
   - *What happened*: Busy webmail background polling blew through 8,192 network transactions before the cleanup step even ran, and raw coverage died on the 96 MiB projection cap (`resource_constraint`).
   - *Fix*: Keep live capture sessions lean and targeted (~60–160 requests); avoid noisy background tabs; record `resource_constraint` separately from business pass/fail.

4. **Pitfall: Per-Wake `new AsyncLocalStorage()` Leak in Node Runtime**
   - *What happened*: Live V8 CPU profiling on 60-NPC sim showed **77% CPU** in `AsyncLocalStorage._propagate` / `promiseInitHook` / GC, **2.55 GB RSS**, and **18s `/health`** latency.
   - *Fix*: One module-level `AsyncLocalStorage` singleton per transport class with `scope?.owner === this`. Dropped `/health` to **~1 ms** and RSS to **~250–300 MB**.

5. **Pitfall: `list_tools` Exhausting Connection Caps on Wake #65**
   - *What happened*: `list_tools` opened a native session and persisted a checkpoint; wake #65 hit `lifetime_native_connections = 64` (`INVALID_CONFIGURATION`).
   - *Fix*: Make `list_tools` pure read-only with epoch-keyed caching; reuse principal-scoped sessions for non-upload native calls.

6. **Pitfall: $O(N^2)$ Full-File Rescans of Append-Only JSONL Journals**
   - *What happened*: `unresolved_operations()` re-read the entire wake/stage JSONL from byte 0 on every wake, degrading over multi-day runs.
   - *Fix*: Track incremental `(byte_offset, inode)` cursor with `O_NOFOLLOW`; configure journal size ceilings (`OFFICETOWN_HOST_WAKE_JOURNAL_MAX_BYTES`) and operation ceilings (`OFFICETOWN_HOME_OPERATION_LIMIT`) via env vars.

7. **Pitfall: Misclassifying Pre-Dispatch Probe Timeouts as `unknown`**
   - *What happened*: When a health/readiness probe timed out before a request was even sent, recording `unknown` permanently fenced healthy actors.
   - *Fix*: Raise a distinct `SessionPreDispatchUnavailable(request_started=False)` exception and record `not_started` (safe to re-attempt), reserving `unknown` strictly for post-dispatch ambiguity.

8. **Pitfall: SQLite Handle Closed Across Supervisor Restarts & UDS Bottlenecks**
   - *What happened*: Restarting an owner/app service left `StageStore` holding a closed SQLite connection; single-threaded UDS + 2s health timeout caused restart loops.
   - *Fix*: `_ensure_stage_conn_locked()` auto-reopens WAL SQLite; use `ThreadPoolExecutor(16)` + `listen(128)` on UDS servers; 15s health/client timeouts; log restart reason.

9. **Pitfall: Hostile JS Inputs (`Proxy.revocable`, Prototype Pollution, UTF-8 vs UTF-16)**
   - *What happened*: `Array.isArray(revokedProxy)` threw a raw `TypeError` instead of a typed validation error; JSON-escaped MCP frames exceeded transport limits even when raw backend payloads fit.
   - *Fix*: Check `util.types.isProxy()` before `Array.isArray()`; test null-prototype / hostile-getter inputs; enforce both UTF-8 byte limits and outer transport frame limits explicitly.

10. **Pitfall: Circular SHA-256 PINs & Dishonest Metric Inflation**
    - *What happened*: Early drafts risked self-hashing `PIN.json` or mixing 9,906 cumulative regression tests with capability counts.
    - *Fix*: Always freeze pre-PIN test receipts → write `PIN.json` referencing pre-PIN receipts → run `BINDING` + external `SEAL.json`. Always report `tool_count`, `synthetic_tests`, `real_captures`, `fidelity_qualified_operations`, and `task_admission` in separate columns.
