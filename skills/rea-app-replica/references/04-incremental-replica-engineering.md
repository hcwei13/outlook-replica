# Phase 4 — Bounded Source-Supplemented Incremental Engineering

When live capture is unauthorized, paused, or blocked by REA learner boundaries (`side-effect`, `POST`-only RPC, async `202` delivery, binary/MIME payloads, rich query/recurrence/ACL semantics), REA v49 explicitly permits **source-supplemented hand-authored engineering** using normal development tools—provided it is **always labeled as an explicit local source supplement** and never misattributed as REA auto-reconstruction or real-app fidelity.

This is the exact engineering methodology that scaled the Outlook replica cleanly from 0 operations to a 53-tool, multi-domain, 60-principal stateful engine across dozens of audited batches.

## 1. Immutable Versioned Architecture (Never Mutate Frozen Predecessors)

Organize your replica under `app-replica/apps/<app_name>/` as **small, immutable, versioned directories** that compose or delegate to frozen predecessors:

```text
app-replica/apps/<app_name>/
├── APP_SPEC.md                # Living spec (current + explicit historical sections)
├── OPERATIONS.json            # Machine-readable operation index & coverage flags
├── CONTRACT_DETAILS.md        # Nested schemas, doc conflicts, explicit local choices, unknowns
├── SOURCES.json               # Pinned official docs commit + SHA-256 + licenses
├── REA_PLAN.json              # Declarative REA capture/probe plan (never executable)
├── adapter/                   # v0.1: HTTP mapping + canonical MCP catalog + PIN.json
├── adapter-v0.2/              # v0.2: delegates to v0.1, adds new tools by identity
├── backend/                   # v0.1: minimal stateful read + constrained update + Host CAS
├── backend-v0.2/              # v0.2: create/move slice
├── backend-v0.3/              # v0.3: constrained async 202 send + Host advancement
├── settings-v0.1/             # Independent state domain (separate revision/grants/history)
├── mcp/                       # v0.1: restricted stdio MCP protocol + SDK interop tests
├── mcp-v0.2/                  # Composes mail + settings via explicit Host mapping
├── unified-v0.N/              # Explicit branch merge once independent slices mature
├── officetown-owner-v0.N/     # Multi-domain per-principal durable owner
└── officetown-service-v0.N/   # Multi-principal UDS daemon, flock lease, segmented storage
```

### Key Decomposition Rules
1. **Separate independent domains early**: e.g. Mail vs. Settings vs. Contacts vs. Calendar/Recurrence vs. Meetings vs. Upload Sessions. Give each domain independent state, revision counters, history, and synthetic grants so a bug or capacity exhaustion in one domain cannot corrupt another.
2. **Build the thin shared adapter FIRST**: Define exact HTTP method/path/headers/body encoding and the canonical MCP tool catalog in-process with zero network. Keep raw HTTP status, header ordering/duplicates, and zero-byte bodies intact (`202`/`204` ≠ `200`).
3. **Add one narrow, bounded vertical slice per batch**:
   - Example progression from Outlook:
     - Batch 1: `adapter v0.1` (10 mail mappings + catalog)
     - Batch 2: `backend v0.1` (list, folder_list, get, 5-field draft update + Host snapshot/CAS)
     - Batch 3: `mcp v0.1` (restricted stdio protocol + official MCP SDK interop + chunked codec replay)
     - Batch 4: `backend v0.2` (6-field create_draft + text/HTML body + draft move with ID change)
     - Batch 5: `backend v0.3` (constrained JSON send → `202` empty body + Host-only submission disposal)
     - Batch 6: `settings v0.1` (whole GET + 7-field PATCH, independent state/grants)
     - Batch 7: `backend v0.4` (send_draft, reply, 2-stage delete → Deleted Items → Host-only Recoverable Items)
     - Batch 8–10: `v0.5` small base64 `fileAttachment` → `v0.6` Bcc → `v0.7` same-request JSON attachments
     - Parallel independent tracks: MIME, Query/Filter/OrderBy/Search, Folders, Contacts (`$select`/`$filter`/`$orderby`/PATCH), Calendar (daily/weekly/monthly/yearly recurrence, single exceptions, DST/timezone), Meetings, Upload Sessions, Categories/Rules → Explicit Unified Merge.

## 2. Explicit 3-Bucket Contract Hygiene

Every slice contract (`CONTRACT.md`) MUST explicitly separate every rule into three buckets so future live comparison knows exactly what to test:

1. **Official Spec Premise** — Directly backed by a pinned file + line/section in `SOURCES.json` (e.g., `POST /me/messages/{id}/send` returns `202` empty body and requires `Mail.Send`).
2. **Explicit Local Bounded Choice** — Deliberate local engineering constraints (e.g., 64 KiB max decoded attachment, 128 KiB request size, 1ms monotonic logical clock, synthetic IDs, `saveToSentItems: false` local delete policy, 64 retained submissions cap, opaque filename label never touching host paths).
3. **Open Unknown / Withheld** — Behavior not proven by docs or live observation (e.g., real Exchange delivery, recipient Bcc privacy, undocumented error `innerError` casing, retention timers, full OData grammar).

## 3. Pre-Batch Exact-Byte Baseline & Independent Oracles

Before writing a single line of product code in a new batch:

1. **Create a fresh run directory**: `runs/.../<app>-<slice>-YYYYMMDD-<rand>/`.
2. **Freeze `BASELINE/MANIFEST.json`**: Hash every protected predecessor file (verify unchanged after the batch!) and copy exact pre-batch bytes of any mutable docs into `pre-batch/`.
3. **Separate Oracle Author from Product Implementer** (for high-stakes slices):
   - Author the slice contract + pre-implementation construction/holdout test expectations (`oracle-cases`, `oracle-expected`) and freeze them **before** product implementation starts.
   - If post-implementation review or test failures force revising an oracle or test, keep the failed attempt (`TEST-001`) untouched, record why, and label the revised run `feedback-informed` / `fresh=false`.
4. **Explicit Host/Test Hygiene**:
   - Every synthetic fixture binds explicit execution identity (`principal_id`, `task_id`, `attempt_id`) and grants—never conflated with production OAuth/ACL.
   - Test hostile JS/Python inputs early! (Outlook's CR01 caught a **revoked `Proxy`** breaking typed error contracts because `Array.isArray(proxy)` threw before `types.isProxy(proxy)` was checked.)
   - Distinguish **UTF-8 byte limits** from **UTF-16 character counts** and **JSON-escaped MCP frame size** (`backend-valid` payload may still exceed the outer MCP transport frame limit).

## 4. Mandatory 4-Stage Review Sequence (Per Batch)

Run these four stages in strict order for every code batch, saving each artifact to disk:

| Stage | Skill / Role | Required Output | Hard Constraint |
| --- | --- | --- | --- |
| 1. **Context** | `audit-context-building` | `DOSSIER.md` + per-function notes with line anchors, invariants, assumptions (`nothing found`), open questions | **Do NOT** report bugs or propose fixes here. |
| 2. **Review** | `code-review` | `REVIEW.md` — runtime bugs, hostile inputs, atomicity/CAS, security/ACL, capacity/byte bounds, missing tests | Read-only review; fix logic defects only after demonstrating failure. |
| 3. **Simplify** | `code-simplifier` (independent) | `SIMPLIFICATION.md` — behavior-preserving clarity/dedup pass (0 edits is a valid outcome!) | Strictly separate from logic fixes; never delete fencing, cleanup, or validation guards. |
| 4. **Differential** | `differential-review` | `DIFFERENTIAL_REVIEW.md` — exact diff vs `BASELINE`, caller/blast-radius count, regression check, adversarial modeling on HIGH-risk paths | Always report honest coverage limits (e.g. lexical callers ≠ full AST/dataflow proof). |

## 5. Non-Circular `PIN.json`, Execution Binding & Closeout Seal

Avoid circular SHA-256 dependencies between `PIN.json` and test receipts by following this exact order:

```text
1. Complete code + 4-stage review → all product/test/README bytes finalized
2. Run pre-PIN test suite → save TEST-00N/RESULT.json (exact input file hashes, node/python version, exit=0, 0 fail/skip/todo)
3. Run exact README JS/Python examples → save README-00N/RESULT.json (tracked separately, never added to test count!)
4. Write PIN.json referencing:
     - ordered sources [{path, sha256}] (excluding PIN.json itself)
     - deterministic source digest = sha256(UTF-8 JSON.stringify(sources), no trailing newline)
     - deterministic catalog digest = sha256(UTF-8 JSON.stringify(listTools()), no trailing newline)
     - direct dependency PIN paths/digests (never mutual circular PIN hashes!)
     - pre-PIN TEST-00N and README-00N records
     - explicit qualification: "synthetic_partial_unqualified", reference_capture_count: 0, task_admission: false
5. Run BINDING-00N checker verifying: saved execution inputs == current product bytes == frozen predecessor bytes
6. Write external CLOSEOUT.md + CHECK-001.json + unsigned SEAL.json (never written back into PIN.json!)
```

### Non-Negotiable Accounting Rules
- **Never erase failed attempts**: Keep `TEST-001` (fail) alongside `TEST-002` (pass).
- **Never sum overlapping regressions as new features**: If `v0.7` runs `8,251` frozen regressions + `1,538` backend + `117` MCP = `9,906`, report the breakdown; do not claim "9,906 new capabilities".
- **Separate auxiliary suites**: Official MCP SDK interop tests, codec chunking tests, and README example checks are reported in separate columns, not merged into unit-test totals.
- **Label unsigned seals honestly**: Local SHA-256 `SEAL.json` proves internal byte consistency only—not cryptographic third-party attestation or OS network sandboxing.
