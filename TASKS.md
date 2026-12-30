# OTSoft: Open Tasks

Policy (Dec 2026): reproduce VB6 bugs that don't crash; turn crashing paths into errors (see tasks/done/error-handling.md). Options VB6 can't reach but that fit the program's goals stay, with VB6 defaults; only test them in unit tests. Respect `depends_on` in each task's frontmatter.

## Foundation

- [Run WASM computation in a Web Worker](tasks/web-worker.md)

## Fidelity bugs

### Cross-cutting
- [Port input layout and Windows-1252 encoding rules](tasks/parser-layout-encoding.md)

### Classical OT
- [A priori rankings: VB6 rejects Tiny a priori file for LFCD only](tasks/classical-apriori-fixes.md)
- [FRed / mini-tableaux / HowIRanked output fidelity](tasks/fred-output-fidelity.md)
- [Factorial typology output fidelity (Anttila goldens waiting)](tasks/ft-fidelity.md)

### Stochastic / MaxEnt
- [Stochastic OT: accuracy discrepancy with VB6 (root cause found)](tasks/stochastic-ot-accuracy.md)
- [GLA/NHG follow-ups: web gaps, duplicate initial-value options](tasks/gla-web-gaps.md)
- [MaxEnt: Single-precision emulation and remaining divergences](tasks/maxent-fidelity.md)

## Testing and data

Goldens are collected on GitHub Actions (`conformance/automation/README.md`). Suggested order: ft-fidelity (goldens waiting), conformance-runner-coverage, seeded-rng, then synthetic-corpus + golden-files.

- [Compare side files and dialogs in the conformance runner](tasks/conformance-runner-coverage.md)
- [Emulate VB6 `Rnd` and replay VB6 runs exactly](tasks/seeded-rng.md)
- [Synthetic conformance corpus](tasks/synthetic-corpus.md)
- [Collect remaining VB6 golden files](tasks/golden-files.md)
- [Oracle and property tests](tasks/oracle-tests.md)
- [Statistical conformance (fallback)](tasks/statistical-conformance.md)
- [Questions and data requests for Bruce](tasks/bruce-requests.md)
- [Verify the laptop collection route](tasks/laptop-route-check.md)

## Dependencies and docs

- [Upgrade Rust toolchain and dependencies](tasks/deps-rust.md)

## Features

- [HTML shading customization](tasks/html-shading-options.md)
- [Excel file parsing (.xlsx)](tasks/excel-parsing.md)
- [Praat export](tasks/praat-export.md)
- [R export](tasks/r-export.md)
