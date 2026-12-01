# Phase 2 & 3 — Live REA Capture, Coverage, Export & Independent Comparison

Use this track whenever you have an **authorized, disposable/seeded live instance** (or an authorized real HAR capture) and want to run the official Reverse-Engineer-Anything (`rea-agents`) workflow.

## 1. Pre-Capture Authorization Binding (Mandatory Gate)

Start from `templates/capture-manifest.template.json` (`status: "UNBOUND"`). Do **not** execute any live write or capture until every null governance field is explicitly bound:

1. **Instance & Surface**: Exact tenant/account ID, confirmation that the instance is **disposable or seeded** (REA never starts, seeds, or resets target apps), and explicit choice of surface (e.g., REST API HAR vs. browser UI).
2. **Credentials**: Record **environment variable names only** (`credentialEnvNames`), declared as scenario `secrets: [{secret_id, environment_variable}]` inside the environment that launched the REA MCP server.
   - **Never** ask for passwords, cookies, bearer tokens, or MFA codes in chat.
   - If MFA/interactive login is required, the account owner signs in normally; never bypass auth or steal tokens from a browser session across origins.
   - Remember: values read from a page via `cookie`/`local_storage` are only redacted in *subsequent* records (not the login response that issued them), values `< 8` characters are never redacted, and reading a page token reduces body retention ceilings (~47 KiB unless `capture.limits` is raised).
3. **Allowed Actions & Cleanup**: Explicitly bound allowed operations, synthetic object naming prefix, `forbidExternalEffects: true` (no external email/webhooks/billing), and exact object cleanup rules (delete **only** objects proven created in this run—never wipe an inbox/account to "reset").

## 2. Verify the Actual Network Surface First (Critical Outlook Lesson!)

Before authoring a write-learning scenario, passively inspect the target page (`list_browser_targets` → `inspect_web_page` / `observe_web_session`) to confirm **what protocol the web UI actually speaks**:

- **Outlook OWA lesson**: Outlook on the Web (`outlook.live.com` / OWA) does **not** call Microsoft Graph v1.0 REST endpoints—it speaks `POST /service.svc` RPC with action headers and parameters packed inside `x-owa-urlpostdata`!
- Because REA's automatic state/write learner groups by HTTP method + origin + REST path template and learns state from `GET` reads, a `POST`-only RPC surface yielded `reads.state=0, reads.recorded=1, writes.served=0, writes.withheld=1 (no-state-target)` even after deriving clean single-origin subsets.
- **Takeaway**: Never assume a web app's UI uses its public REST API. If your target contract is the public REST API (e.g., Graph v1.0, Jira REST v3, Salesforce REST), collect authorized real REST HARs (e.g. via public-client OAuth2 Authorization Code + PKCE S256) rather than trying to force a private web RPC capture into a REST contract.

## 3. Recording a Write-Learnable Session (`capture_browser_scenario`)

Record the **entire lifecycle in ONE single session** (REA does not merge separate sessions into a provable single initial state). Aim for ~60–160 requests as a starting point (not a coverage proof) and watch transaction/projection limits.

### Strict Step Cadence

1. **Sign in via UI** (if browser mode): `fill` username, `fill` password via `{source: "secret", secret_id}`, submit, `wait_for` a single unambiguous post-login element.
2. **Pre-reads (before ANY write)**:
   - Read **every relevant collection TWICE** (exposes volatile/server-generated fields such as timestamps or request IDs).
   - Read **at least one single item** from each collection.
3. **Two distinct scratch objects per mutation type**:
   - Use 2 distinct scratch objects with distinct free-text values (`"Synthetic trial one: blue notebook"` vs `"Synthetic trial two: green calendar"`).
   - **Strict readback after EVERY write before the next write**:
     ```text
     create(obj1) → read_by_id(obj1) → read_all_affected_lists()
     → create(obj2) → read_by_id(obj2) → read_all_affected_lists()
     → wait_for_timeout(1100ms)   # > 1 second so REA learns write-timestamp clocks!
     → edit(obj1) → read_by_id(obj1) → read_all_affected_lists()
     → edit(obj2) → read_by_id(obj2) → read_all_affected_lists()
     → delete(obj1) → read_by_id(obj1) → read_all_affected_lists()
     → delete(obj2) → read_by_id(obj2) → read_all_affected_lists()
     ```
   - Never batch `create(1), create(2)` before reading back.
4. **Hard Technical Constraints of REA `request` Steps**:
   - `timeout_ms` on **every** step (an untimed locator hang freezes the scenario and client).
   - `expected_status` on **every** `request` step (never `3xx`; request steps do not follow redirects—use the canonical post-redirect path).
   - `path` is a **fixed string on `start_url`'s origin**; REA cannot substitute a dynamic server-assigned ID returned by an earlier step into a later `request.path`.
   - For **server-assigned IDs**: either script the real UI flow (create → open detail → edit → delete) or use an authorized API HAR collector that records the real causal sequence. If neither is scriptable, leave that write unserved and report the limitation—never guess IDs or leave uncleaned objects.
5. **Check Real Persistence, Not Just Step Completion!**
   - Always verify *every* `normalized_result.steps` item has `status: "completed"` (beware truncated inline outputs—search saved files for `"status":"failed"`).
   - **Outlook OWA lesson**: Recording 2 finished `81/81` UI steps with HTTP 200 `CreateItem`, yet subsequent `GetItem` by the same server ID still returned the *original* body text (`0` updated readbacks, `0` `UpdateItem` calls), and hitting the `8,192` transaction limit dropped `10,220` network events before cleanup! **UI step completion ≠ business persistence.**
6. **Watch Memory & Event Limits**:
   - Raise `capture.limits` (`max_network_body_allocation_bytes`, `max_total_event_allocation_bytes`) when APIs return `> 47 KiB` bodies or after reading page tokens.
   - Keep browser noise low; rich SPAs easily exceed REA's `8,192` transaction limit or `96 MiB` projection limit (`resource_constraint`, `retryable=false`), which makes raw coverage fail for resource reasons rather than business reasons.
   - For HAR/SAZ/qlog decoding, `REA_CAPTURE_DECODER_OLD_GENERATION_MIB` (default 192 MiB) must be set when REA starts (`NODE_OPTIONS` does not raise it).

## 4. Coverage Inspection & Bounded Retry Ladder

Invoke `inspect_analysis_view` on the retained `evidence_id`:
```json
{
  "source": { "kind": "retained-evidence", "evidence_id": "ev_..." },
  "view": {
    "kind": "environment-coverage",
    "template_rules": ["after-uid-literal", "opaque-token", "sibling-variance", "prefix-variance"]
  }
}
```

Inspect **operation-by-operation**:
- `reads.state` (truly state-backed) vs `reads.recorded` (replay fallback — may ignore inputs or return first recorded entry!).
- `writes.served` vs `writes.withheld` (with `reason` and `hint`).
- Note: Even `state.served: true` does **not** guarantee every read is state-backed or every target write is served.

### Strict Retry / Stop Policy

| Withheld Reason | Action | Max Extra Retries |
| --- | --- | ---: |
| `no-state-target` | Re-record reading the collection/item modified by the write | 2 |
| `no-observation` | Re-record reading the entity by ID after write (and before update/delete) | 2 |
| `unconfirmed` | Re-record reading both entity and all affected lists after write | 2 |
| `incomplete-entities` | Re-record reading the entity through every view that lists it | 2 |
| `unexplained-change` | Re-record once with a second distinct write call | 1 |
| `no-call` | Re-record once with a succeeding write | 1 |
| `side-effect` | **STOP immediately** — app mutates multiple entities; withhold & document | 0 |
| `contradicted` | **STOP immediately** — later read disagrees with modeled effect | 0 |
| `body-unusable` | **STOP immediately** — non-JSON / binary / MIME body | 0 |

- Use **fresh scratch names** on every retry and verify prior cleanup first.
- Never alter the real product's semantics (e.g. faking a 404 for soft-delete/Deleted Items) just to satisfy the learner.
- If a write hits `side-effect`, `contradicted`, `body-unusable`, or `POST`-RPC `no-state-target`, transition cleanly to **Phase 4 (Explicit Source Supplement)** and document the exact REA gap.

## 5. Redaction, Provenance & Raw Cleanup

Raw captures contain live response bodies, local paths (e.g. browser executable path), custom headers, query params, and possibly tokens/PII. **REA warnings do not mean redaction is complete.**

Before sharing any summary or closing a live capture run:
1. Keep raw evidence in a `0700` private directory (`0600` files).
2. Generate a whitelisted `SANITIZED-EVIDENCE-SUMMARY-001.json` (counts, predicates, failure classes, original `evidence_id`s, hashes — zero raw payloads/PII) + `SANITIZED-EVIDENCE-PROVENANCE-001.json` (exact raw paths, byte counts, SHA-256).
3. Run an **independent schema/whitelist/privacy-pattern validator** (`SANITIZED-INDEPENDENT-VALIDATION-001.json`) that never touches raw payloads.
4. Verify source hashes (`SOURCE-HASH-VERIFICATION-001.json`) and, if retention policy requires deleting raw captures, delete **only the exact registered file paths** (zero wildcards/recursion) and write a per-file deletion receipt (`RAW-CLEANUP.json`). Note honestly that sanitized summaries are lossy and cannot be re-imported as REA Evidence.

## 6. Export / Serve & Independent Holdout Comparison

1. **Freeze generation input first**: Record the SHA-256 of the training Evidence/HAR and `dry_run: true` output before exporting to a new lab-owned directory (`export_environment_bundle` or `rea environment-build`).
   - Remember: `export` / `smoke` success proves only that the bundle starts and answers basic GETs—not business fidelity.
   - Remember: Same server instance shares live state; never share one instance across independent rollouts, and never expose `/agentenv` (`data/reset`, `data/add`, `data/get`) to agents.
   - Mind the 32 MiB state budget and catalog budgets—full company history + binary attachments will not fit inside a default REA state file.
2. **Author independent live probes AFTER freezing generation inputs** (`templates/comparison-manifest.template.json`):
   - Use **new calls and new text** not present in the training capture; never replay the training capture as "validation".
   - Establish provably comparable initial state, role/permissions, reset method, and time window on both real and simulated apps; if not comparable, classify as `INCONCLUSIVE`, never `PASS`.
   - Import every probe HAR via official REA import to obtain real probe Evidence JSON (arbitrary hand-crafted JSON is never valid REA Evidence).
3. **Run offline `rea environment-compare` across 3 separate layers**:
   - **Layer A**: Official REA generated environment (raw response, state vs replay, unsupported, missing observations).
   - **Layer B**: Shared version-pinned adapter + hand-authored local replica (per-operation mapping; unmapped = unverified).
   - **Layer C**: Workflow & side-effects (cross-view relations, cleanup, permissions, time/concurrency).
4. **Preserve first failures**: If you fix bugs after seeing probe failures, increment the version, run fresh independent probes, keep the original failure record intact, and mark feedback-informed re-checks `fresh=false`.
