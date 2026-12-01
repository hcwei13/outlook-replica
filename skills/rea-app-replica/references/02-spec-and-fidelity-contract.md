# Phase 1 — AppSpec, Source Pinning & 9-Dimension Fidelity Contract

Every replica project starts with a written contract and pinned upstream specifications—never by hacking together ad-hoc JSON stubs and hoping they match the real product.

## 1. Define the Exact Qualification Unit

Never qualify by brand name alone (e.g., "Outlook" or "Slack"). Every specification and verification record binds the tuple:

```text
(product_id, api_or_app_version, surface, adapter_digest, role_and_tenant,
 initial_state_and_clock, operation_set, input_domain, allowed_normalizations, eval_set_version)
```

- **Split product suites first**: Microsoft 365 → Outlook (`microsoft-outlook-m365`); Google Workspace → Google Sheets (`google-sheets`).
- **Separate surfaces cleanly**:
  - Public REST / Graph API (e.g., `https://graph.microsoft.com/v1.0`)
  - Web UI private RPC (e.g., OWA `POST /service.svc`)
  - Shared agent-facing MCP/CLI adapter (pinned version wrapping real & simulated backends identically)
  - Desktop/Web GUI (must have its own visual/interaction contract; API pass ≠ GUI pass)

## 2. Pin Official Documentation & Schemas (`SOURCES.json`)

When referencing official docs, OpenAPI specs, or public SDKs, **download and freeze exact snapshots** before authoring contracts:

1. Record in `SOURCES.json`:
   - Upstream repository URL and **exact commit SHA** (plus commit date & tree hash)
   - Exact raw URL, saved local path, byte length, and **SHA-256** of every file
   - Upstream licenses (`LICENSE`, `LICENSE-CODE`) — keep raw upstream docs read-only; attribute your own interpretations (`APP_SPEC.md`, `CONTRACT_DETAILS.md`) separately
   - Explicit `review_state` per file: `reviewed_for_contract` vs. `saved_not_reviewed`
   - Explicit `acquisition_record` (`ACQUISITION.json`) preserving any 404s, fetch errors, or output truncations
2. **Never overclaim from documentation**:
   - A pinned doc commit is **not** a live cloud deployment build (`deployment_build: null`).
   - Reading 25 doc pages does **not** close transitive nested types, markdown includes, or undocumented cloud quirks.
   - Preserve **official documentation conflicts** (e.g., `innerError` vs `innererror` casing, JSON `replyTo` vs MIME `sender` recipient rules, conflicting query/header statements) verbatim in `CONTRACT_DETAILS.md` until resolved by authorized live observation.

## 3. The 9-Dimension Real-vs-Simulated Fidelity Contract

A replica operation can only claim fidelity for its declared scope when paired real-vs-simulated checks align across all nine dimensions:

| # | Dimension | What Must Match | Typical Forbidden Shortcuts |
| --- | --- | --- | --- |
| 1 | **Call Interface** | Name, HTTP method/path, param placement, field types, required/default, missing vs `null` vs `""`, encoding (`JSON` vs `MIME`/base64), API version | Replacing native endpoints with a generic "dump arbitrary JSON" tool |
| 2 | **Queries & Objects** | Native object IDs & relations, query grammar (OData/SQL/search), pagination/opaque `nextLink` cursor, sort order, `$select` projection, filter semantics | Returning the entire list in one page; using display names as IDs; only handling happy-path queries |
| 3 | **Normal Feedback** | Exact HTTP status (`200`/`201`/`202`/`204`), response schema & field types, zero-byte empty body, visible headers (`Preference-Applied`, `Content-Length: 0`, `Retry-After`) | Turning `204` empty body into `200 {"success": true}`; stringifying booleans/numbers |
| 4 | **Error Feedback** | Error classes, machine-readable `error.code`, HTTP/MCP mapping, retryability, preserving raw message shape | Returning one generic error string for every failure; faking vendor 403/404 when the simulator simply lacks a feature |
| 5 | **State Changes** | Create/update/delete/action effects, version/`changeKey`/CAS, atomic rejection on invalid payload, idempotency, read-after-write consistency, ID changes on move/delete | Returning `200/202` without mutating state; repeating irreversible effects on replay; falsely assuming IDs stay immutable across moves |
| 6 | **Permissions & Identity** | User/role/department/tenant scope, field/object/shared ACLs, separation of duties (e.g. `Mail.ReadWrite` ≠ `Mail.Send`; `Mail.Send` ≠ readback grant), grant revocation | Single god-mode admin; letting the model pass `principal_id`/`user_id` to impersonate another user |
| 7 | **Business Relations** | Linked entities (`hasAttachments` excludes inline-only, folder counts, conversation IDs, approval/balance/cascade effects) & **non-interference with unrelated objects** | Updating only the main record while ignoring linked views, folders, or dependent entities |
| 8 | **Time & Concurrency** | Timezones/DST/ambiguity, precision, deadlines/SLA/expiry, async `202` acceptance vs completion, eventual consistency, concurrent edit conflicts | Instant synchronous completion when the real product is async `202`; matching date syntax while violating business causality |
| 9 | **Files & GUI** | Real editable bytes/encoding/attachment decoding, file-to-record linkage, rendering/UI state feedback | Stubbing real deliverables with empty files or screenshots; treating API pass as GUI pass |

### Shared-Adapter Comparison Rule
When exposing the product via MCP or CLI:
- Freeze ONE exact adapter (`adapter/PIN.json`) and test **both** the real backend and simulated backend through that exact adapter (including any host compatibility schema projection that the agent actually sees!).
- Always inspect **both** the adapter-returned feedback AND underlying product state/side-effects—never compare only two wrapper text strings.

## 4. Allowed Normalizations (Declare Before Comparing!)

By default, **zero differences are ignored**. Any allowed normalization must be declared *before* running probes with field path, justification, and relational invariant:

- **Generated IDs**: May be mapped bijectively between real and simulated instances **only if** type, format, scope, uniqueness, and cross-object/cross-call references (e.g., parent folder, attachment owner, ID change on move) all match.
- **Timestamps & Request IDs**: Non-deterministic values may be normalized syntactically **only while** validating ordering, causality (`updated >= created`), timezone semantics, TTL/expiry, and relative windows.
- **JSON key order**: Usually non-semantic; **array order**, pagination boundaries, and user-visible sort order ARE semantic unless the product contract states unordered.
- **Numeric tolerances**: Must come from product specification, never widened post-hoc to make a failing check pass.
- **ETags / `changeKey` / `revision` / sync tokens**: Never blindly strip them—they participate in optimistic concurrency/CAS!
- **Credentials**: Auth tokens differ in bytes across environments, but role/scope/rejection semantics must align.

> Note: REA's built-in ID/clock/generated-value normalizers are **helpers**, not automatic acceptance verdicts. Always preserve raw diffs alongside normalized diffs and justifications.

## 5. Handling Unimplemented or Unobserved Behavior (`environment_incomplete`)

1. Declare supported operations and exact input domains in `APP_SPEC.md` and `OPERATIONS.json`. Task admission must never require undeclared operations.
2. When an admitted agent task hits an unmodeled feature or unknown branch at runtime:
   - Record a Host-layer `environment_incomplete` reason and preserve the full trajectory.
   - **Never** return a "close enough" cached replay pretending success, and **never** fabricate a fake vendor `403`/`404`/business error.
   - **Never** silently score this environment gap as `0` model reward in training/eval.
   - File a backlog item to capture/implement the missing behavior or narrow task admission in a new version—without erasing historical failure records.

## 6. Verdict Taxonomy & Honest Accounting

Every required contract obligation evaluates to exactly one of:
- `PASS` — Verified by reproducible evidence within stated scope, version, and boundaries.
- `FAIL` — Observed contract violation; preserve original failure forever.
- `UNKNOWN` — Missing observation or insufficient evidence (never defaults to `PASS`).
- `UNSUPPORTED` / `WITHHELD` — Confirmed unsupported or intentionally withheld due to boundary/coverage limits.
- `NOT_APPLICABLE` — Requires explicit contract justification.
- `EXCLUDED` — Explicitly excluded by operator authorization (e.g., GUI or real account).

**No weighted averaging**: 100 passing `GET` checks never offset 1 unauthorized write or broken state transition.
