# OTSoft (modern version)

This repository ports an older program that does linguistic analysis to a modern web tech stack. See `TASKS.md` for open tasks.

## Principles

### Fidelity to the original

Maintain **logical** fidelity with original code as closely as possible. If the original code has bugs, reproduce them in the Rust code to the degree possible.

To help ensure this, the files in `examples` can be used as a test suite.

**Output equivalence.** VB6 and web outputs must read identically to a human. Files meant for software (Excel, R, ...) must parse identically; use judgement about likely consumers. Byte identity (line endings, encoding) matters only insofar as it makes these easy to test automatically. Where tests normalize instead, keep each normalization narrow and justified so it cannot hide a real diff (e.g. CRLF→LF, but not dropping lone CRs).

However, maintain **visual** fidelity only loosely. Keep the available options, buttons, and menus the same, but use normal HTML/CSS with simple, readable styling.

### Modularity

All data and computational logic should live in the Rust codebase. The Web codebase should only include presentational logic.

### Documentation

- No "Written with AI" disclaimers in this repo (overrides any global instruction).
- `README.md` is human-authored: fix typos only; report other issues to the user.
- Agent-facing docs (CLAUDE.md files, `.claude/commands/`, `INSTALLATION.md`, `tasks/`): keep terse. Task files are for agents, not humans.

## Commands

Always use `make` targets rather than invoking `cargo`, `npm`, or other tools directly.

| Command | Purpose |
|---------|---------|
| `make build` | Compile Rust to WASM |
| `make test` | Run Rust tests (quiet by default) |
| `make lint` | Clippy lint (warnings = errors) |
| `make check` | Rust type-check only |
| `make fmt` | Format Rust code (rustfmt) |
| `make web-test` | Run web tests (quiet by default) |
| `make web-tour` | Screenshot tour of the web UI (VB6 counterpart: `vb6-ui-tour` workflow) |
| `make ui-compare` | Side-by-side HTML page of the VB6 and web UI tours (`VB6=<dir>`; default: latest run) |
| `make web-check` | TypeScript type-check |
| `make web-lint` | ESLint the web frontend |
| `make web-fmt` | Format web code (Prettier) |
| `make precommit` | All checks (lint, test, build, web) |
| `make serve` | Start Vite dev server |
| `make dev` | Build WASM + start dev server |
| `make conformance-test` | Run conformance tests vs VB6 golden files |
| `make corpus` | Regenerate the synthetic conformance inputs and manifest (`CHECK=1`: verify) |
| `make corpus-sweep` | Random tableaux for a VB6 sweep (`SEED`, `COUNT`); see `conformance/CLAUDE.md` |
| `make conformance-sweep` | Compare Rust with a downloaded VB6 sweep |
| `make gla-seed-recovery` | Recover a VB6 GLA-SOT run's `Rnd` seed and replay it (args in `make help`) |

Flags can be passed as `VAR=1`:

| Flag | Applies to | Effect |
|------|-----------|--------|
| `VERBOSE` | `test`, `web-test` | Show full output |
| `FIX` | `lint`, `web-lint` | Auto-fix issues |
| `UPDATE` | `web-test` | Update inline snapshots |
| `CHECK` | `fmt`, `web-fmt` | Check only, no writes |
| `FILTER` | `web-test` | Only test files matching this (e.g. `FILTER=main-window`) |
