---
status: done
type: feature
priority: low
depends_on: []
---

# GLA: offer the TabbedOutput.txt download

Rust has `GlaResult::tabbed_output` (VB6 `TabbedOutput.txt`, written in `GLATestGrammar`; unit-tested in `rust/src/output/gla.rs`), but the GLA panel has no download for it. NHG already offers "Download Tabbed Output".

Found in the web-worker audit: it is exported to WASM yet never called.

## Acceptance Criteria

- [x] Check VB6 writes it for both Stochastic OT and MaxEnt GLA runs
- [x] GLA job result carries `tabbedOutput`; panel offers "Download Tabbed Output" (as NHG does)
- [x] Flow test asserts the filename

## Outcome

VB6 writes it after every completed `RunGLA` in both frameworks: opened in `PrintGLAResults` (`boersma.frm:3610`, called at `:1259-1265`), headings and rows in `GLATestGrammar` (`:3270`, `:3362-3376`; MaxEnt enters via `GoTo PrintStart`, `:3138-3141`). `MultipleRuns` also writes one per run; the web offers no per-run files there, only `CollateRuns.txt`.
