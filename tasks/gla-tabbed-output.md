---
status: open
type: feature
priority: low
depends_on: []
---

# GLA: offer the TabbedOutput.txt download

Rust has `GlaResult::tabbed_output` (VB6 `TabbedOutput.txt`, written in `GLATestGrammar`; unit-tested in `rust/src/output/gla.rs`), but the GLA panel has no download for it. NHG already offers "Download Tabbed Output".

Found in the web-worker audit: it is exported to WASM yet never called.

## Acceptance Criteria

- [ ] Check VB6 writes it for both Stochastic OT and MaxEnt GLA runs
- [ ] GLA job result carries `tabbedOutput`; panel offers "Download Tabbed Output" (as NHG does)
- [ ] Flow test asserts the filename
