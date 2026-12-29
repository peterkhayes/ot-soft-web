---
status: done
type: bug
priority: high
depends_on: []
---

# Collapse duplicated learning loops; fix online MaxEnt sign bug

## Description

GLA, MaxEnt and NHG each contain **two copies** of their learning loop: a batch runner (`run_*`, used by tests/conformance) and a chunked runner (used by the web UI for progress). They have drifted.

**Live bug:** the online MaxEnt update in `GlaRunner` (`rust/src/gla.rs:1627`) computes `plast * (gen_v - obs_v)`. The batch path (`gla.rs:922`) and VB6 (`boersma.frm:2739/2749/2762`) use `obs_v - gen_v`. The earlier sign fix (see `gla-conformance.md`) only reached one copy. `test_gla_runner_maxent_completes` only checks that the run completes. Every GLA-MaxEnt result from the deployed web app is wrong.

**Related UX bug:** `NhgPanel.tsx:125` and `GlaPanel.tsx:179` call `format_*_output` for downloads, which **trains a new grammar**. The downloaded file doesn't match the results on screen.

## Approach

- For each of `gla.rs`, `maxent.rs`, `nhg.rs`: one step function; the batch runner = the chunked runner run to completion.
- Fix the sign once.
- Format downloads from the stored result of the displayed run.
- Add a cross-check test: online MaxEnt with small final plasticity approaches the batch MaxEnt optimum (would have caught this bug).

## Acceptance Criteria

- [x] One learning loop per algorithm
- [x] Online MaxEnt sign matches VB6
- [x] Downloads reflect the displayed run (GLA, NHG)
- [x] Online-vs-batch MaxEnt test
