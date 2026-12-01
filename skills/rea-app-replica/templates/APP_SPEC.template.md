# <App Name> — Application Replica Specification (`APP_SPEC`)

> Template only — NOT an executable configuration or qualification verdict.
> Leave unverified fields as `TBD` or `unknown`; never default to `PASS`.
> Maintain ONE spec per `(product, version, surface)` tuple; split suites into individual apps first.

## 1. Identity & Scope

- **AppSpec ID / Version / Owner**: `<app>-<surface>/v0.1-draft` / `<owner>`
- **Product & Official Source**: `<Product Name>` (`<official docs repo + pinned commit SHA + SOURCES.json>`)
- **Product Suite Parent (if any)**: `<e.g., ext-google-workspace / standalone>`
- **Target API / App Version, Reference Instance, Date**: `<e.g., REST v3>` / `reference_instance: null` / `deployment_build: unknown`
- **Agent-Facing Surface**: `[ ] Native REST API` / `[ ] Shared Version-Pinned MCP Adapter` / `[ ] Web/Desktop GUI` (separate contracts; never mix scores)
- **Shared Adapter PIN / Catalog Digest**: `<adapter/PIN.json or TBD>`
- **Included Operations & Input Domains**: `<explicit list>`
- **Explicitly Excluded Operations & Domains**: `<explicit list, e.g., GUI, billing, external webhooks, admin tenant mutations>`
- **Current Qualification State**:
  - `documented_operations`: `0`
  - `partial_backend_operations`: `0`
  - `complete_operations`: `0`
  - `real_captures`: `0` (`rea_evidence_ids: []`)
  - `fidelity_qualified_operations`: `0`
  - `task_admission`: `false`

## 2. Reference Environment & Authorization Boundary

- **Non-Secret Account / Tenant / Role Identifier**: `null` (must confirm disposable or seeded before live writes)
- **Credential Mechanism**: Environment variable names only (`credentialEnvNames: []`); never record passwords/tokens/cookies in chat or git.
- **Allowed Read / Write / Delete / Side-Effect Scope**: `forbidExternalEffects: true`
- **Initial State, Reset & Exact Object Cleanup Method**: `unknown` (delete only objects proven created in this run; never wipe an account)
- **Time Window, Cost Budget, Concurrency, Retries & Stop Conditions**: `TBD`
- **Upstream Licenses & Redistribution Limits**: `<e.g., Docs CC-BY-4.0, Examples MIT; raw captures 0700 private & non-redistributable>`

## 3. Business Objects & Per-Operation Contract

Repeat for every operation in `OPERATIONS.json`:

### Operation `<domain.action>` (e.g. `issue.create`)

- **Business Purpose & Official Source Anchor**: `<SOURCES.json file + section>`
- **Method / Path (or Tool / UI Action) & Encoding**: `<e.g., POST /rest/api/3/issue, application/json>`
- **Input Schema**: required fields, defaults, missing vs `null` vs `""`, valid ranges & UTF-8 byte limits
- **Preconditions, Identity, Minimal Permissions & Related Entities**: `<delegated scopes; Host-bound principal>`
- **Normal Feedback**: exact HTTP status (`200`/`201`/`202`/`204`), response schema, zero-byte empty body rules, visible headers (`ETag`, `Retry-After`, `Location`)
- **Failure Branches & Retryability**: exact status codes, machine-readable `error.code`, retryable vs non-retryable
- **State Changes, Readback & Non-Interference**: entity mutations, ID stability/changes, linked views/counts, protection of unrelated objects
- **Idempotency, CAS / Concurrency & Partial Results**: `operation_id`, `ETag`/`changeKey`, conflict behavior
- **Time, Async Lifecycle & Observation Window**: timezone/DST, async `202` acceptance vs real completion
- **Allowed Normalizations (Declared Pre-Probe)**: field path, justification, relational invariant preserved
- **Three-Bucket Classification**:
  1. *Official Spec Premise*: `<...>`
  2. *Explicit Local Bounded Choice*: `<...>`
  3. *Open Unknown / Withheld*: `<...>`

## 4. REA Capture, Source Supplement & Host Runtime

- **REA Package & Runtime Pin**: `<e.g., rea-agents@6.8.0 on local Node 24.22.1>`
- **Live Capture Evidence IDs, Coverage & Withheld Reasons**: `[]` (separate `reads.state` vs `reads.recorded`, `writes.served` vs `writes.withheld`)
- **Explicit Source-Supplemented Local Implementation**: `<versioned directories & PIN.json paths; never labeled as REA auto-reconstructed>`
- **Host Control Plane vs Agent Surface Separation**: Host-only reset/snapshot/CAS/ACL/capacity/repair APIs excluded from agent tools; zero credentials in SUT `.mcp.json`
- **Endurance & Capacity Budgets**: request/response/checkpoint/journal caps, read-only fast paths, incremental cursors

## 5. Independent Verification & Qualification

- **Build vs Dev Probes vs Frozen Holdout Probes**: `<frozen generation input SHA-256 + separate probe plan>`
- **Comparable Initial State, Role, Reset & Sequence Evidence**: `<comparison manifest ref>`
- **Per-Obligation Verdict (`PASS / FAIL / UNKNOWN / WITHHELD / NOT_APPLICABLE / EXCLUDED`)**: `<ledger table>`
- **Environment Failure (`environment_incomplete`) vs Model Failure Attribution**: `<Host logging policy>`
- **Permitted Downstream Uses & Prohibited Claims**: `<e.g., local synthetic simulation only; no real-app fidelity claim until live probes pass>`
