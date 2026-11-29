# Outlook native behavior replica (synthetic, offline)

A small reviewable slice of a local Outlook behavior model. Start with [the public contract](apps/outlook/APP_SPEC.md), [operation reference](apps/outlook/OPERATIONS.json), [reference-validation plan](apps/outlook/REA_PLAN.json) and [document provenance](apps/outlook/SOURCES.json). These are edited public projections, not the full internal planning documents. Microsoft and contributors authored the referenced Graph documentation; those documents and upstream REA code are **not** bundled. This project is not Microsoft software or endorsed by Microsoft. No license to upstream marks, assets, data or services is implied.

## What is actually here

- `apps/outlook/officetown-service-v0.6/`: Node entry, private Unix-socket transport, segmented durable storage and host-managed cutover/migration. `officetown-owner-v0.4/` and the selected local dependencies implement the mailbox behavior. Some older versioned modules are real dependencies or regression fixtures, not additional product releases.
- `NATIVE-TESTS.txt`: the 15 selected native test files. All 153 selected JS source/test files are physical, byte-identical copies from the reviewed working snapshot. Test-fixture identities and messages are synthetic.
- **Not included:** the OfficeTown Python Host/coordinator, NPC models and workloads, Microsoft accounts, raw captures, databases, historical diagnostic archives, REA/AutomationBench clones, and the proposed v0.7 managed-MIME patch. A native submission is not proof of delivery or of a recipient reading it. This is not Graph or Outlook equivalence or a complete end-user application.

## Verify without accounts or services

On Linux use a local Node 22.23.1-compatible installation (Node's experimental SQLite implementation was used). No npm install or Microsoft credentials are required for these tests. Run in an isolated private checkout; subprocess/Unix-socket/lease tests must use scratch **outside** the source directory. The old full regression is not a new qualification of this distribution.

```sh
node --test apps/outlook/officetown-owner-v0.3/{features,owner,wire}.test.mjs
```

For the complete historical native selection under Bash, provision private evidence paths first; do not aim at an existing service or mailbox:

```bash
umask 077
scratch=$(mktemp -d "${TMPDIR:-/tmp}/outlook-native-tests-XXXXXXXX")
mkdir -p "$scratch/tmp" "$scratch/service" "$scratch/lease"
export TMPDIR="$scratch/tmp" OUTLOOK_SERVICE_EVIDENCE_DIRECTORY="$scratch/service" OUTLOOK_LEASE_EVIDENCE_DIRECTORY="$scratch/lease"
mapfile -t selection < NATIVE-TESTS.txt
node --test "${selection[@]}"
```

No automatically started server, tenant, secret, checked-in world, or deployment endpoint is provided.
