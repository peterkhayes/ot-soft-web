# OTSoft: Open Tasks

Policy (Dec 2026): reproduce VB6 bugs that don't crash; turn crashing paths into errors (see error-handling). Options VB6 can't reach but that fit the program's goals stay, with VB6 defaults; only test them in unit tests. Respect `depends_on` in each task's frontmatter.

## Foundation

- [Run tests in CI](tasks/ci-tests.md)
- [Error-handling strategy (Rust/WASM ↔ JS)](tasks/error-handling.md)
- [Make the conformance harness strict](tasks/harness-strict.md)
- [Options unreachable in VB6: keep, default to VB6, drop impossible goldens](tasks/vb6-extra-options.md)
- [Repository hygiene (Cargo.lock, .gitignore, archive done tasks)](tasks/repo-hygiene.md)

## Fidelity bugs

### Cross-cutting
- [Collapse duplicated learning loops; fix online MaxEnt sign bug (live)](tasks/dedupe-learning-loops.md)
- [Parse frequencies/violations with VB6 `Val` semantics (fractional frequencies → 0 today)](tasks/parser-values.md)
- [Port VB6 winner/rival model + CheckSubsetRelations (fixes anttila_rcd_defaults)](tasks/winner-rival-model.md)
- [Use VB6 exchange sort at every VB6 sort site](tasks/vb6-exchange-sort.md)
- [Port input layout and Windows-1252 encoding rules](tasks/parser-layout-encoding.md)

### Classical OT
- [RCD/BCD failure output, strata, diagnostic tableaux](tasks/classical-failure-path.md)
- [Necessity / mass deletion; reproduce Main.frm:5974 bug](tasks/classical-necessity.md)
- [A priori rankings in RCD, LFCD, FRed](tasks/classical-apriori-fixes.md)
- [FRed / mini-tableaux / HowIRanked output fidelity](tasks/fred-output-fidelity.md)
- [Factorial typology output fidelity](tasks/ft-fidelity.md)
- [Sorted input file fidelity](tasks/sorted-input-fidelity.md)

### Stochastic / MaxEnt
- [Stochastic OT: accuracy discrepancy with VB6 (root cause found)](tasks/stochastic-ot-accuracy.md)
- [GLA: testing-phase statistics](tasks/gla-statistics-fidelity.md)
- [GLA: learning loop, sampling, history files](tasks/gla-learning-fidelity.md)
- [GLA: output layout literal port](tasks/gla-output-literal.md)
- [GLA: initial rankings and Gaussian prior as VB6 does them](tasks/gla-initial-rankings-prior.md)
- [NHG: transcribe GenerateAForm and 3-column schedule](tasks/nhg-noise-literal.md)
- [NHG: output files and initial-weight options](tasks/nhg-output-literal.md)
- [MaxEnt: Single-precision emulation and remaining divergences](tasks/maxent-fidelity.md)

## Testing and data

- [Harden Windows VB6 automation for bulk collection](tasks/automation-hardening.md)
- [Synthetic conformance corpus](tasks/synthetic-corpus.md)
- [Collect remaining VB6 golden files](tasks/golden-files.md)
- [Emulate VB6 `Rnd` and replay VB6 runs exactly](tasks/seeded-rng.md)
- [Oracle and property tests](tasks/oracle-tests.md)
- [Statistical conformance (fallback)](tasks/statistical-conformance.md)
- [Questions and data requests for Bruce](tasks/bruce-requests.md)

## Dependencies and docs

- [Upgrade web toolchain](tasks/deps-web.md)
- [Upgrade Rust toolchain and dependencies](tasks/deps-rust.md)
- [Correct documentation errors](tasks/docs-corrections.md)

## Features

- [HTML shading customization](tasks/html-shading-options.md)
- [Excel file parsing (.xlsx)](tasks/excel-parsing.md)
- [Praat export](tasks/praat-export.md)
- [R export](tasks/r-export.md)
