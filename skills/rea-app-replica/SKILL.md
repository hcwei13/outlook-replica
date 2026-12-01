---
name: rea-app-replica
description: End-to-end engineering tutorial and reusable workflow for building high-fidelity, audit-grade commercial application replicas (API, MCP, stateful local backends, and multi-principal host runtimes) using Reverse-Engineer-Anything (REA) plus explicit source-pinned specification and bounded incremental engineering. Distilled from the Outlook M365/Graph v1.0 & OWA replica campaign (D001–D068) in OfficeTown. Use when starting a new commercial app replica project (Slack, Jira, Salesforce, Notion, Linear, GitHub, Google Workspace, etc.), designing an AppSpec + fidelity contract, running live REA capture/coverage/export/compare, executing bounded hand-authored source supplements with 4-stage reviews and SHA-256 PINs, or integrating a multi-principal stateful app into an agent runtime without conflating local synthetic passes with live fidelity.
license: MIT
compatibility: Works in Pi, Codex, Claude Code, Cursor, OpenCode, and Gemini CLI. Live capture/analysis steps use rea-agents (e.g. 6.8.0+) with Node >=22.23.4 / 24.22.1+ and uv-managed Python.
metadata:
  version: "1.0.0"
  distilled_from: "OfficeTown Outlook REA & App-Replica Campaign (D001–D068, 2026-10-26 to 2026-11-26)"
---

# REA App Replica — Reusable Workflow & Tutorial

Build high-fidelity, auditable commercial application replicas by combining **official Reverse-Engineer-Anything (`rea-agents`) capture/analysis** with **source-pinned specification, shared-adapter design, bounded incremental implementation, independent pre-implementation oracles, 4-stage review gates, and honest qualification accounting**.

This skill distills the full playbook—and hard-won pitfalls—from the **Outlook (`microsoft-outlook-m365` / Graph v1.0 + OWA)** replica campaign (`D001`–`D068`), generalized so you can apply it directly to any new commercial application (Jira, Salesforce, Linear, Notion, Google Workspace, Zendesk, GitHub, Slack, ERP/CRM systems, etc.).

---

## Core Architectural Law: Separate What Cannot Be Mixed

Never blur these four boundaries. Every failed or dishonest replica project collapses at least two of them:

1. **Surface Separation (API ≠ Web Private RPC ≠ MCP Wrapper ≠ GUI)**
   - Qualification unit is always `(product, version, surface, operation_set, role/tenant)` — never just the brand name ("Outlook" or "Salesforce").
   - A web UI's private network API (e.g., OWA's `POST /service.svc` RPC with `x-owa-urlpostdata`) is **not** its public REST API (Microsoft Graph v1.0). Never pretend a web UI capture proves public REST fidelity, or vice versa.
   - API/MCP pass never proves GUI fidelity.
2. **Evidence Provenance Separation (4 Distinct Sources)**
   - Keep **Real App reference**, **REA-generated environment from real capture**, **Explicit hand-authored source-supplemented local replica**, and **Third-party benchmark mock** (e.g. AutomationBench) in separate ledger columns.
   - Never retroactively rebrand a hand-authored local replica as "REA auto-reconstructed", and never count synthetic unit tests as real-app fidelity or `REA Evidence IDs`.
3. **Shared-Adapter Rule for Fair Comparison**
   - When exposing an app to agents via MCP/CLI, **pin ONE exact adapter version** (`adapter/PIN.json`) and run both the real app backend and the simulated backend behind that same adapter. Compare both adapter output AND underlying product state—never compare two different wrapper layers.
4. **Control Plane vs. Agent Surface Isolation**
   - Host-private capabilities (`data/reset`, `data/add`, `data/get`, snapshot/CAS restore, ACL grant injection, submission advancement, failed-rule repair, storage migration, capacity diagnostics) **must never enter the agent tool catalog or allow model parameters to switch Principal/Tenant**.

---

## Quick Decision Tree: Pick Your Route

```text
Starting a new REA app-replica project?
├─ 1. Toolchain & isolated setup (first time on this machine)
│     └─ Read: references/01-toolchain-and-isolation.md
│
├─ 2. Scoping & AppSpec + Fidelity Contract (ALWAYS FIRST)
│     └─ Read: references/02-spec-and-fidelity-contract.md
│     └─ Copy template: templates/APP_SPEC.template.md
│
├─ 3. Do you have an authorized disposable live instance / real HAR?
│     ├─ YES → Live REA Capture → Coverage → Export → Independent Probes
│     │        Read: references/03-live-rea-capture-and-compare.md
│     │        Use templates: templates/capture-manifest.template.json
│     │                       templates/comparison-manifest.template.json
│     │
│     └─ NO (or live capture hit protocol/withheld gaps, e.g. POST RPC / side-effects)
│           → Explicit Source-Pinned Incremental Replica (REA v49 source supplement)
│           → Read: references/04-incremental-replica-engineering.md
│
├─ 4. Ready to mount into a multi-principal agent host / long-horizon sim?
│     └─ Read: references/05-host-runtime-and-endurance.md
│
└─ 5. Want concrete battle-tested lessons & failure catalog from Outlook?
      └─ Read: references/06-outlook-case-study-and-pitfalls.md
```

---

## End-to-End 7-Phase Playbook

Follow these seven phases in order. You may run Phase 3 (Live REA) and Phase 4 (Bounded Source-Supplemented Engineering) on separate tracks as long as their qualification ledgers stay strictly separate.

### Phase 0 — Environment & Isolated Toolchain Setup

- **Pin isolated runtimes** inside the project (never mutate system Node/Python or global `~/.codex` / `~/.claude` configs):
  - Dedicated Node satisfying `rea-agents` engine (`^22.23.4 || ^24.22.1 || >=26.12.1`, e.g., local `node-v24.22.1`), installed with `npm ci --ignore-scripts --no-audit --no-fund`.
  - Python strictly via `uv` (`uv sync --frozen`), never `pip` or `apt`.
  - **Chromium short-`TMPDIR` wrapper**: Full Chromium SIGTRAPs under deep/long `TMPDIR` paths (Linux 108-byte `AF_UNIX` socket limit). Launch Chromium through a small adapter that allocates a short `0700` temp directory under `/tmp`, passes explicit `browser.executable_path`, preserves CDP file descriptors, and records per-launch cleanup receipts.
- **Verify with a local loopback smoke (`check-rea`)** before touching any real product: confirm tool catalog, browser click + DOM readback, synthetic HAR build, state-backed reads, host load/reset, and clean subprocess exit.
- **Install only needed providers**: Web/API/JS replicas do **not** require Ghidra, IDA, JEB, Hopper, Android devices, or macOS hosts.
- Details & exact commands: `references/01-toolchain-and-isolation.md`.

### Phase 1 — AppSpec, Official Source Pinning & Fidelity Contract

Before writing code or recording traffic:

1. **Choose exact product & surface**: e.g., `microsoft-outlook-m365` → `Microsoft Graph v1.0` (separate from OWA web GUI). Split multi-app suites into individual product units.
2. **Pin upstream official docs / OpenAPI specs by commit + SHA-256** (`SOURCES.json` + `ACQUISITION.json`):
   - Record repo URL, exact commit SHA, download URLs, byte sizes, SHA-256, and upstream licenses (`CC-BY-4.0` / `MIT`).
   - Distinguish `reviewed` vs. `saved_not_reviewed` vs. `unclosed_transitive_includes`. Never claim a saved doc commit equals a live cloud build.
3. **Author `APP_SPEC.md` + `OPERATIONS.json` + `CONTRACT_DETAILS.md`**:
   - For every operation, document: HTTP method/path, input schema & encoding (`JSON` vs. `MIME`/binary), required/default/missing/null rules, minimal delegated permissions, exact success status/headers/body (preserve `202` empty-body and `204` zero-byte semantics!), error shapes, state transitions (including ID changes on move/delete), concurrency/CAS/etag, async acceptance vs. completion, and allowed normalizations.
   - Explicitly list **official doc conflicts** and **`unknown`s** — never silently invent answers to hide ambiguity.
4. **Adopt the 9-Dimension Fidelity Contract**:
   - Call Interface, Query/Objects, Normal Feedback, Error Feedback, State Changes, Permissions, Business Relations, Time/Concurrency, Files/GUI.
   - Verdicts are strictly `pass | fail | unknown | not_applicable`. Missing observations or infrastructure failures are never counted as `pass` or model failure (`environment_incomplete` at Host layer).
- Details & checklists: `references/02-spec-and-fidelity-contract.md`.

### Phase 2 — Authorization Scope Binding (Live Track Prerequisite)

Never touch a real account or external service until an explicit, non-secret binding manifest is approved (start from `templates/capture-manifest.template.json` with `status: "UNBOUND"`):

- Confirm **disposable or seeded test tenant/account** (never production data).
- Specify **environment variable names only** for credentials (`credentialEnvNames`); never ask for passwords, tokens, cookies, or MFA codes in chat. If interactive login/MFA is required, the account owner completes it normally—never bypass auth or scrape session tokens across origins.
- Declare **allowed actions**, **synthetic object namespace**, **`forbidExternalEffects: true`** (no external email/webhooks/purchases), **exact cleanup targets** (only IDs created in this run—never wipe an inbox to "reset"), **retention & redaction plan**, and **time window**.

### Phase 3 — Official Live REA Workflow (Capture → Coverage → Export → Independent Probes)

When an authorized live surface is bound:

1. **Map first, passively**: Inspect page locators and network calls (`inspect_web_page` / passive observation) before scripting writes. Verify whether the UI actually speaks the target API or a private RPC!
2. **Capture a complete single-session write-learning lifecycle** (`capture_browser_scenario` or authorized HAR capture):
   - **Pre-reads**: Before *any* write, read every relevant collection **twice** (exposes volatile fields like timestamps/request IDs) + read at least one item per collection.
   - **Two distinct scratch objects per mutation type** with distinct free-text payloads.
   - **Strict readback cadence**: `write_1 → read_by_id_1 → read_every_affected_list → write_2 → read_by_id_2 → read_every_affected_list`. Never batch multiple writes before reading back.
   - **Clock separation**: Wait `> 1s` (`duration_ms: 1100`) between create and first edit so REA can learn write-timestamp stamps.
   - **Step hygiene**: Put `timeout_ms` on *every* step and `expected_status` (never 3xx) on every `request` step. Remember: REA browser `request.path` is same-origin fixed strings only (no response-ID substitution); for server-assigned IDs, drive the UI or use an authorized API HAR collector.
   - **Verify completion first**: Confirm *all* `normalized_result.steps` have `status: "completed"` before trusting coverage (beware truncated inline outputs).
3. **Inspect Coverage & Respect Retry/Stop Rules**:
   - Call `inspect_analysis_view` with `kind: "environment-coverage"` and explicit `template_rules`.
   - Separate `reads.state` vs `reads.recorded` (replay!) and `writes.served` vs `writes.withheld`.
   - **Bounded retry ladder**:
     - `no-state-target`, `no-observation`, `unconfirmed`, `incomplete-entities`: retry **at most 2×** with fresh scratch names.
     - `unexplained-change`, `no-call`: retry **at most 1×**.
     - `side-effect`, `contradicted`, `body-unusable`: **STOP immediately**, keep withheld with its hint, and switch to explicit source-supplemented implementation (Phase 4). Never distort product semantics to appease the learner.
   - **Never stitch separate sessions** into one fake training HAR.
4. **Sanitize, Provenance-Hash, and Clean Up Raw Captures**:
   - Warnings (`credential-named-members`) do not mean redaction succeeded; values read from the page only redact *subsequent* records, values `<8` chars are never redacted, and reading a page token shrinks body allocation ceilings (~47 KiB).
   - Derive a whitelisted `SANITIZED-EVIDENCE-SUMMARY.json` + `PROVENANCE.json` + independent validation check, then delete registered raw files with per-file hash receipts (`RAW-CLEANUP.json`) if required by retention policy.
5. **Export / Serve (Mind `uv` Policy!)**:
   - Dry-run `export_environment_bundle` first into a brand-new lab output directory.
   - Note: `rea-agents@6.8.0` exported Dockerfiles hard-code `apt-get install python3`. Under `uv`-only policy, either use direct `rea environment-serve` (no container) or keep the official export untouched and build a separately pinned minimal `uv`-derived adapter bundle.
6. **Independent Holdout Probes & Offline Compare**:
   - Freeze the generation input SHA-256 **first**. Only then have an independent author design new probe calls/texts from a proven-comparable initial state.
   - Run `rea environment-compare` offline (it never drives or resets live apps). Compare across 3 layers: (a) REA env, (b) shared adapter + local replica, (c) workflow & side-effects.
   - Preserve first failures; re-runs after feedback are marked `feedback-informed` (`fresh=false`).
- Full details & pitfalls (including OWA 96 MiB projection cap & POST RPC lessons): `references/03-live-rea-capture-and-compare.md`.

### Phase 4 — Bounded Source-Supplemented Incremental Engineering

When live capture is unauthorized, stopped, or hits REA learner limits (`side-effect`, `POST /service.svc` RPC, async 202 delivery, rich query/recurrence/permissions), build the replica incrementally as an **explicit source supplement** (explicitly supported by REA v49 when source/spec is available) without ever claiming it is REA auto-reconstructed:

1. **Slice vertically into tiny, self-contained contracts**:
   - Example Outlook progression:
     1. `adapter` (HTTP mapping + canonical MCP tool catalog, in-process, zero network)
     2. `backend v0.1` (minimal read + constrained draft update + Host snapshot/CAS/history)
     3. `mcp v0.1` (restricted stdio protocol + SDK interop + codec byte-preservation tests)
     4. Feature slices in immutable versioned directories (`backend-v0.2` draft create/move → `v0.3` constrained send 202 → `settings-v0.1` → `v0.4` send_draft/reply/2-stage delete → `v0.5` small fileAttachment → `v0.6` Bcc → `v0.7` same-request JSON attachments → MIME → Query/Filter/Search → Folders → Contacts → Calendar/Recurrence/DST/Exceptions → Meetings → Upload Sessions → Categories/Rules → Unified Composition).
2. **Pre-Batch Exact-Byte Baseline Snapshot (`BASELINE/MANIFEST.json`)**:
   - Before modifying or adding files, hash every protected predecessor file and snapshot every mutable file. Never mutate frozen predecessor roots—build immutable versioned successors that delegate/compose!
3. **Separate Spec/Oracle Author from Product Implementer**:
   - Freeze pre-implementation contract + independent construction/holdout oracles **before** implementation begins.
   - Explicitly partition every rule into: (a) **Official Spec Premise**, (b) **Explicit Local Bounded Choice** (e.g., byte limits, 1ms logical clock, synthetic IDs), and (c) **Open Unknown / Withheld**.
4. **Mandatory 4-Stage Review Gate (Every Batch)**:
   1. `audit-context-building`: Function-by-function orientation, assumptions (`nothing found`), invariants, line anchors. No bug hunting or fixes yet.
   2. `code-review`: Read-only correctness, edge cases, hostile inputs (e.g., revoked `Proxy`, prototype pollution, Unicode normalization, UTF-8 byte vs. char budgets), security/ACL boundaries.
   3. `code-simplifier` (independent): Behavior-preserving cleanup only, separate from logic fixes. Never delete cleanup/fencing handlers.
   4. `differential-review`: Blast radius, caller inventory, regression check against pre-batch baseline, adversarial modeling on HIGH-risk paths.
5. **Immutable `PIN.json` + Pre-PIN / Post-PIN Verification (Avoid Circular Hashes)**:
   - Run full regression + new suite (`TEST-00N/RESULT.json`) and exact `README` runnable examples (`README-00N/RESULT.json`) **before** writing `PIN.json`.
   - `PIN.json` records ordered `{path, sha256}` of sources, deterministic catalog digest, dependency PINs, and pre-PIN test receipt—never self-referencing its own hash.
   - Run an execution-binding checker (`BINDING-00N`) and write external `CHECK-001.json` + unsigned `SEAL.json` + closeout doc.
   - **Never overwrite or erase failed attempts** (`TEST-001` fail stays alongside `TEST-002` fix) and **never sum overlapping regression counts** as "new capabilities".
- Full templates, directory conventions, and gate checklists: `references/04-incremental-replica-engineering.md`.

### Phase 5 — Multi-Principal Host Service & Agent Runtime Integration

Turning a single-mailbox/single-tenant local core into a production-ready multi-principal simulation service requires a dedicated architecture layer (do not bolt single-user fixtures straight onto an agent loop):

1. **Layered Architecture**:
   - `owner` (per-principal isolated state engine) → `service` (Unix-domain-socket owner daemon with exclusive flock lease, epoch fencing, HMAC-signed checkpoints, segmented active/history/receipt storage) → `coordinator` (Host Python/TS broker enforcing Principal/Task/Attempt binding, ACLs, cross-principal delivery/outbox, durable stage journals) → `client surfaces` (NPC native tools, Host-private MCP sidecar + Unix-socket relay with zero credentials in `.mcp.json`, CLI/HTTP).
2. **Idempotency & Crash Recovery**:
   - Every mutating call carries a deterministic `operation_id` bound to `(principal, task, attempt, method, canonical_args)`.
   - Distinguish `not_started` (pre-dispatch probe failed before request reached owner) from `unknown` (request may have mutated owner state). Never auto-retry `unknown` under a new `operation_id`, and never silently mark `unknown` as `closed`.
3. **Endurance Hardening (Critical for 60+ Agents / Multi-Month Runs)**:
   - **Read-only fast paths**: `list_tools` and pure read tools must never consume connection/session slots, open write sessions, or persist checkpoints.
   - **No per-wake `AsyncLocalStorage` leaks**: Use ONE module-level `AsyncLocalStorage` singleton per transport class guarded by `scope?.owner === this`, never `new AsyncLocalStorage()` per wake/request.
   - **$O(\Delta)$ incremental cursors** on append-only JSONL wake/stage journals (byte offset + inode check + `O_NOFOLLOW`), never $O(N^2)$ full-file rescans.
   - **Explicit capacity budgets & observability**: Expose a Host-only `capacity` RPC, keep wake/stage journal limits configurable, use WAL SQLite with reopen-on-restart guards, and keep `AF_UNIX` socket paths short (`< 108` bytes).
   - **Managed cutover & controlled repair**: Support fenced storage migration (`requested → drained → imported → authority_switched → complete`) and Host-only CAS-checked repair for deterministically failed rules/effects without re-running completed prefixes.
- Full architecture & endurance checklist: `references/05-host-runtime-and-endurance.md`.

### Phase 6 — Honest Qualification Accounting & Closeout

Every milestone report, `STATUS.json`, and `README.md` must report **distinct denominators** without conflation:

| Metric | What it measures | What it MUST NOT be claimed as |
| --- | --- | --- |
| `documented_operations` | Official spec entries indexed | Implemented or verified behavior |
| `tool_count` / `profile` | Exposed tool surface (e.g., 11 / 40 / 42 / 53) | Completion percentage of full product |
| `synthetic_tests_passed` | Local bounded contract assertions | Real-app fidelity or code coverage |
| `real_captures` / `rea_evidence_ids` | Verified real-target REA Evidence IDs | Qualified business fidelity |
| `fidelity_qualified_operations` | Operations passing independent live paired probes across all 9 contract dimensions | Local unit-test pass count |
| `task_admission` | Whether downstream eval/training may claim real-app equivalence | Local simulation usability |

---

## Anti-Patterns Checklist (Stop Immediately If You See These)

- [ ] **"We captured the web app, so we replicated its REST API"** → Verify origin/protocol; web apps often use private RPCs (like OWA `/service.svc`).
- [ ] **"We have 9,906 green tests, so fidelity is 100%"** → Keep `synthetic_tests` and `fidelity_qualified_operations` in separate fields.
- [ ] **"REA coverage returned `withheld: side-effect`, let's simplify the app or fake a 404"** → Stop automatic learning, record limitation, and switch to explicit source supplement.
- [ ] **"The model can pass `user_id` or `mailbox_id` to act as someone else"** → Hard security failure; identity is Host-bound from broker/session context.
- [ ] **"Let's edit the frozen v0.1 directory directly to add features"** → Never mutate frozen predecessors; create immutable `v0.N` successors with explicit pre-batch baselines and PINs.
- [ ] **"Let's patch `rea-agents`'s `node_modules` Dockerfile generator"** → Never patch installed upstream packages; preserve original export and isolate derivations.
- [ ] **"Let's delete the failed `TEST-001` run now that `TEST-002` passed"** → Preserve every failure record and mark feedback-informed re-runs `fresh=false`.
- [ ] **"`list_tools` opens a native session / allocates a new `AsyncLocalStorage` per wake"** → Guaranteed multi-day crash (connection-cap exhaustion & 77% CPU GC spiral).

---

## Bundled References & Templates

Read these as needed during each phase (all paths relative to this skill directory):

- `references/01-toolchain-and-isolation.md` — Pinned Node/uv/REA setup, Chromium short-`TMPDIR` adapter, `check-rea` smoke, uv vs. Docker export boundary.
- `references/02-spec-and-fidelity-contract.md` — Source pinning (`SOURCES.json`), 9-dimension fidelity contract, normalization rules, `environment_incomplete` handling.
- `references/03-live-rea-capture-and-compare.md` — Live browser/HAR capture cadence, coverage retry ladder, OWA pitfalls (96 MiB cap, POST RPC, 8192 limit), redaction/cleanup receipts, independent holdout probes & `environment-compare`.
- `references/04-incremental-replica-engineering.md` — Immutable versioned slicing, pre-batch baselines, independent pre-implementation oracles, 4-stage review protocol, non-circular `PIN.json` / `BINDING` / `SEAL`.
- `references/05-host-runtime-and-endurance.md` — Multi-principal `owner → service → coordinator → relay` architecture, idempotency (`not_started` vs `unknown`), endurance fixes (ALS singleton, read-only fast paths, incremental cursors, segmented storage & cutover).
- `references/06-outlook-case-study-and-pitfalls.md` — Concrete D001–D068 timeline, exact numbers, real bugs hit in 60-NPC multi-month simulations, and how each was solved.
- `templates/APP_SPEC.template.md` — Ready-to-copy single-app specification template.
- `templates/capture-manifest.template.json` — Ready-to-copy UNBOUND live capture planning manifest.
- `templates/comparison-manifest.template.json` — Ready-to-copy UNBOUND 4-variant comparison manifest.
- `templates/PIN.template.json` — Ready-to-copy non-circular component `PIN.json` template.
