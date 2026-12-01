# Phase 0 — Toolchain & Isolated Environment Setup

Keep every REA dependency **project-local, pinned, and isolated** from your host OS, global Node/Python installations, and personal agent configurations.

## 1. Runtime & Dependency Isolation Rules

1. **Dedicated Node runtime for REA**
   - `rea-agents@6.8.0` requires Node `^22.23.4 || ^24.22.1 || >=26.12.1`.
   - Do **not** upgrade the host project's existing Node runtime (e.g., `v22.23.1`) just to run REA. Unpack a dedicated Node tarball (e.g., `node-v24.22.1-linux-x64`) into `<project>/.runtime/` and record its archive SHA-256 in `tools/INSTALLATION.json`.
   - Install `rea-agents` from an explicit lockfile with lifecycle scripts disabled:
     ```bash
     npm ci --ignore-scripts --no-audit --no-fund
     ```
   - Never run `npx -y rea-agents@latest` or global `rea setup` in a pinned lab unless explicitly authorized to mutate global config.
   - If you also keep an upstream git checkout (`upstream/rea/`) for reading docs/source, remember: **the installed npm package and the source checkout are not proven byte-identical** just because they share a version string. Record both hashes separately.

2. **Python strictly via `uv`**
   - Install isolated Python runtimes and virtual environments via `uv` (`uv python install`, `uv sync --frozen`) with copy mode inside `<project>/.runtime/` or `<project>/tools/*/.venv`.
   - Never use `pip`, `conda`, or `apt-get install python3` to modify the host environment.
   - Verify after creation that the venv interpreter's `realpath` stays inside your project root (not symlinked to a sibling worktree).

3. **Launcher scripts (`bin/rea`, `bin/rea-chromium`, `bin/check-rea`)**
   - `bin/rea` should source `tools/environment.sh` to bind local Node/caches and clear inherited `NODE_OPTIONS`/`NODE_PATH`/`PYTHONPATH` overrides, then `exec` the pinned `rea.mjs`.
   - **Critical nesting rule**: Sub-adapters invoked *by* REA (such as `bin/rea-chromium`, `bin/rea-cutter`, `bin/rea-sigrok`) must **NOT** re-source the top-level `tools/environment.sh` — doing so clobbers per-operation `TMPDIR`, `XDG_*`, and resource limits set by REA itself! Only unset `NODE_OPTIONS`/`NODE_PATH` and exec the adapter.

## 2. Full Chromium Short-`TMPDIR` Adapter (Essential on Linux)

### Why it matters
Full Chromium (`playwright-core` revision 1208 / Chromium 145) frequently crashes with `SIGTRAP` when launched under deep project `TMPDIR` paths (Linux `AF_UNIX` socket path length limit is 108 bytes).

### Required pattern
1. Install browsers into a project-local `PLAYWRIGHT_BROWSERS_PATH` using the locked `playwright-core` CLI (never `npx`).
2. Wrap Chromium with a tiny Node launcher (`bin/rea-chromium` -> `tools/chromium-launcher.mjs`) that:
   - Allocates a short, private `0700` directory under `/tmp/` (e.g., `/tmp/rea-chr-XXXXXX`),
   - Preserves CDP file descriptors (`fd 3` / `fd 4`) and process group,
   - Writes an identity receipt (`dev`, `ino`, `uid`, `pid`) under `.runtime/chromium-launches/`,
   - Cleans up only after verifying exact `(dev, ino, uid)` on normal exit (never wildcard-delete `/tmp/rea-*`!).
3. Always pass explicit `executable_path` in REA browser scenarios (setting env vars alone is insufficient for REA's launch schema):

```json
{
  "browser": {
    "mode": "launch",
    "executable_path": "/abs/path/to/app-replica/bin/rea-chromium",
    "headless": true
  }
}
```

## 3. Install Only What Your Target Surface Needs

Do not waste time or risk host pollution installing unnecessary native/mobile reverse-engineering providers:

| Target App Surface | Needed Components | Skip Unless Required |
| --- | --- | --- |
| SaaS Web App / REST API / MCP | `rea-agents`, pinned Node, `playwright-core` + Chromium (`bin/rea-chromium`), optional `mitmproxy`/`tshark` for HAR/PCAP | Ghidra, IDA, JEB, Hopper, Frida, ADB, macOS UI, Android SDK |
| Electron / Packaged JS Desktop | Above + `analyze_javascript_application`, `inspect_electron_fuses` | Ghidra/IDA (unless native `.node` addons matter) |
| Native Desktop / Mobile Binary | Targeted disassembler (Ghidra / JEB CE / IDA Free static bwrap namespace / Cutter / jadx / Unblob / Frida) | Unused platforms (e.g. Hopper on Ubuntu 20.04 or macOS-only tools on Linux) |

Note on **IDA Free on older Linux (e.g., Ubuntu 20.04)**: Stock native MCP plugins may require newer glibc; if needed, build the plugin from pinned upstream source with local `uv`-managed CMake/Python, run IDA + Xvfb + REA inside a network-isolated `bwrap` namespace with `env -i` and `0700` home copy, and never leak license files into public artifacts.

## 4. Mandatory Loopback Verification (`check-rea`) Before Real Targets

Before touching any commercial product, run a zero-credential, zero-model, loopback-only smoke test (`bin/check-rea`) that writes into a fresh run directory (`runs/.../install-smoke-XXXXXX/`):

1. `bin/rea --version` and `bin/rea mcp doctor --json` pass.
2. Verify tool catalog count & prompt list (e.g., `229 tools / 6 prompts` on `rea-agents@6.8.0`).
3. Launch `bin/rea-chromium` against a fresh local loopback page; verify click + DOM readback.
4. Run synthetic GET-only HAR → `environment-build` → verify state-backed reads, Host `data/add` changing subsequent readback, `data/reset` restoring initial state.
5. Confirm every owned browser and environment server exits cleanly with zero orphan processes.

**Honesty boundary**: Passing `check-rea` proves only that the local toolchain boots and handles synthetic GET fixtures. It proves zero product fidelity, zero write-learning capability, and zero security sandboxing against untrusted web pages.

## 5. `rea-agents` Docker Export vs. `uv`-Only Policy

In `rea-agents@6.8.0`, `export_environment_bundle` hard-codes an `apt-get install python3` layer inside the generated `Dockerfile` (`dist/cli-runtime/environmentExport-*.js`) solely so AgentEnv's sandbox readiness probe can invoke `python3`. Neither `--template-rule` nor `--package-tarball` overrides that Dockerfile template.

Two clean, policy-compliant options:
1. **Recommended when AgentEnv container is not needed**: Serve the manifest + Evidence directly via `bin/rea environment-serve manifest.json --evidence capture.json` (no container, no `apt`).
2. **When an exported container IS explicitly required**:
   - Keep the official REA export completely untouched and pinned by SHA-256.
   - Never patch `node_modules/rea-agents/`.
   - Create a separately attributed project-derived copy whose sole modification supplies `python3` via `uv` while preserving manifest/Evidence bytes, non-root `node` user, `env.toml`, and startup command. Verify container isolation (no external network, no host mounts, bounded CPU/RAM/PIDs/tmpfs, clean removal).
