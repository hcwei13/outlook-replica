# Outlook Native Behavior Replica & Reusable REA Workflow Skill

A self-contained, offline, audited synthetic Outlook (`microsoft-outlook-m365` / Microsoft Graph v1.0 reference) behavior replica paired with the reusable **`rea-app-replica`** Agent Skill tutorial for building other commercial application replicas with [Reverse-Engineer-Anything (REA)](https://github.com/morluto/rea).

> **Attribution & Scope Notice:** Microsoft and contributors authored the referenced Graph documentation; upstream documents and REA source code are **not** bundled here. This project is not Microsoft software or endorsed by Microsoft. No real external email, tenant sign-in, GUI parity, or Microsoft fidelity certification is claimed.

---

## Repository Contents

```text
.
├── README.md
├── NATIVE-TESTS.txt                         # 15 selected native test files (zero npm deps)
├── apps/
│   └── outlook/
│       ├── APP_SPEC.md                      # Public behavior contract projection
│       ├── OPERATIONS.json                  # Historical operation-level rules
│       ├── REA_PLAN.json                    # Declarative REA verification plan
│       ├── SOURCES.json                     # Pinned Microsoft Graph doc provenance (commit + SHA-256)
│       ├── officetown-service-v0.6/         # Multi-principal UDS daemon, flock lease, segmented storage, online cutover
│       ├── officetown-owner-v0.4/           # Per-principal stateful mailbox owner (mail, folders, attachments, calendar, contacts, settings)
│       └── <pinned versioned deps>/         # Immutable versioned domain cores & regression fixtures
├── clients/
│   └── outlook_clients/                     # Zero-dependency Python loopback HTTP client + MCP stdio proxy
└── skills/
    └── rea-app-replica/                     # Reusable Agent Skill tutorial (Pi / Codex / Claude Code / Cursor / Gemini CLI)
        ├── SKILL.md                         # 7-phase playbook, 4 architectural laws, decision tree, anti-patterns
        ├── references/                      # 6 deep guides (toolchain, fidelity contract, live REA, incremental slicing, endurance, Outlook pitfalls)
        └── templates/                       # Copy-ready APP_SPEC, UNBOUND capture/comparison manifests, and non-circular PIN.json
```

### What Is Included

- **Native Outlook v0.6 Service (`apps/outlook/officetown-service-v0.6/` + `officetown-owner-v0.4/`)**:
  - Per-mailbox stateful owners modeling bounded mail, folders, small base64 attachments, MIME, contacts, calendar recurrence/exceptions/DST, settings, and upload sessions.
  - Private Unix-domain-socket daemon with exclusive writer lease (`flock`), random `owner_epoch` fencing, HMAC-signed checkpoints, segmented durable storage (`active` snapshot + authenticated compressed `history` + indexed idempotency `receipts`), and Host-managed online storage cutover (`requested → drained → imported → authority_switched → complete`).
  - Read-only `list_tools` fast path (avoids exhausting the 64 lifetime native-connection cap during multi-day runs).
- **Standalone Python Client & MCP Stdio Proxy (`clients/outlook_clients/`)**:
  - Standard-library-only loopback HTTP transport + bounded JSON-RPC stdio MCP proxy (`2024-11-05` / `2025-03-26` / `2025-06-18`) with zero Host administration APIs or hardcoded secrets.
- **Reusable REA App-Replica Skill (`skills/rea-app-replica/`)**:
  - Distills the full Outlook replica engineering lifecycle (`D001`–`D068` + 60-agent multi-month soak lessons) into a portable Agent Skill ready for Slack, Jira, Salesforce, Linear, Notion, Google Workspace, or other commercial apps.

### Explicitly Not Included

- Internal host orchestrators, NPC models/workloads, real Microsoft accounts, OAuth tokens/keys, raw browser/HAR captures, SQLite databases, historical run archives, or upstream REA/AutomationBench clones.

---

## Quick Start 1 — Verify the Outlook Replica (Zero Accounts, Zero `npm install`)

Requires Linux with Node `22.23.1+` (uses Node's built-in `node:test` and `node:sqlite`). Always run tests with scratch directories **outside** the checkout:

```bash
# Quick owner feature/wire test subset
node --test apps/outlook/officetown-owner-v0.3/{features,owner,wire}.test.mjs
```

Run the full 15-file native suite (`NATIVE-TESTS.txt`) in an isolated scratch directory:

```bash
umask 077
scratch=$(mktemp -d "${TMPDIR:-/tmp}/outlook-native-tests-XXXXXXXX")
mkdir -p "$scratch/tmp" "$scratch/service" "$scratch/lease"
export TMPDIR="$scratch/tmp" \
  OUTLOOK_SERVICE_EVIDENCE_DIRECTORY="$scratch/service" \
  OUTLOOK_LEASE_EVIDENCE_DIRECTORY="$scratch/lease"
mapfile -t selection < NATIVE-TESTS.txt
node --test "${selection[@]}"
rm -rf "$scratch"
```

---

## Quick Start 2 — Install & Use the `rea-app-replica` Skill in Another REA Project

Copy or symlink `skills/rea-app-replica` into your user-level or project-level Agent Skills directory:

```bash
# Option A: Install globally for all your projects (Pi / Codex / Agent Skills standard)
mkdir -p ~/.agents/skills
cp -r skills/rea-app-replica ~/.agents/skills/rea-app-replica

# Option B: Vendor directly into a specific REA project repo
mkdir -p /path/to/your-app-replica/.agents/skills
cp -r skills/rea-app-replica /path/to/your-app-replica/.agents/skills/rea-app-replica
```

Then invoke `/skill:rea-app-replica` (in Pi after `/reload`) or reference `skills/rea-app-replica/SKILL.md` in Codex / Claude Code / Cursor when kicking off a new replica:

1. **Phase 0** (`references/01-toolchain-and-isolation.md`) — Pin local Node/uv/REA + short-`TMPDIR` Chromium adapter + loopback smoke.
2. **Phase 1** (`references/02-spec-and-fidelity-contract.md` + `templates/APP_SPEC.template.md`) — Pin official docs by commit + SHA-256 and write the 9-dimension fidelity contract.
3. **Phase 2–3** (`references/03-live-rea-capture-and-compare.md` + `templates/*-manifest.template.json`) — Bind disposable scope, verify actual network surface (REST vs private RPC), run single-session write-learning capture, inspect coverage with retry/stop rules, sanitize & compare with independent holdout probes.
4. **Phase 4** (`references/04-incremental-replica-engineering.md` + `templates/PIN.template.json`) — Build explicit source-supplemented immutable versioned slices with pre-batch baselines, independent pre-implementation oracles, 4-stage reviews (`audit-context-building` → `code-review` → `code-simplifier` → `differential-review`), and non-circular `PIN.json`.
5. **Phase 5** (`references/05-host-runtime-and-endurance.md`) — Mount into a multi-principal runtime (`owner → service → coordinator → credential-free relay`) with multi-month endurance hardening (`AsyncLocalStorage` singletons, read-only fast paths, $O(\Delta)$ journal cursors, WAL SQLite restart safety).
6. **Case Study** (`references/06-outlook-case-study-and-pitfalls.md`) — Outlook `D001`–`D068` timeline and top 10 hard-won pitfalls.
