---
status: superseded
type: testing
priority: medium
depends_on: [gla-binary-source-mismatch]
---

# Emulate VB6 `Rnd` and replay VB6 runs exactly

Closed (2026-12-30): the spike achieved its goal (GLA-SOT replays). The remaining steps (NHG, GLA-MaxEnt, conformance dispatch) are optional: statistical equivalence is acceptable. Reopen if exact replay is wanted once [gla-binary-source-mismatch](../gla-binary-source-mismatch.md) is settled.

> **Spike result (Dec 2026).** Steps 1, 4 and 5 are done for GLA-SOT.
> - `vb6/rnd.rs` (`VbRnd`) is bit-exact; `learning/rng.rs` draws from it (seeded from the clock, like `Randomize`).
> - `make gla-seed-recovery` found the smoke run's state, `0x65EE00`, the only one of all 2^24 states that picks VB6's first 40 exemplars. Its low byte is 0, as the `Randomize` model predicts. Test: `vb6_rnd_state_replays_vb6_exemplar_sequence`.
> - Full replay diverges at trial 2 because the shipped `OTSoft2.7.exe` does not match `source/vb6`. See [gla-binary-source-mismatch](../gla-binary-source-mismatch.md). Patching Rust to follow the binary's update rule replayed all 2,000 trials exactly (forms and 4-decimal values), so exact replay is feasible for GLA-SOT.
> - User position: statistical equivalence is acceptable for sampling details; exact replay is a nice-to-have. Remaining steps (NHG, GLA-MaxEnt, conformance dispatch) are optional.

(Replaces the earlier xorshift plan. A Rust-only PRNG gives regression determinism but can never match VB6; emulating VB6's generator gives both.)

## Background

- VB6 `Rnd` is a 24-bit LCG: `x = (x·1140671485 + 12820163) mod 2^24`, returning the Single `x / 2^24`.
- GLA (`boersma.frm:1369`) and NHG call `Randomize` with no argument (clock seed) once per run; no seed is user-settable.
- In a fresh process the state starts at 0x50000, and clock-based `Randomize` only rewrites bits 8–23. That leaves ~65,536 candidate states (≤ 2^24 in general).

## Plan

1. **`VbRnd` in `vb6/rnd.rs` (the Gaussian helper stays in `learning/rng.rs`):** a bit-exact LCG plus a `Randomize(Single)` emulation. Unit-test against known VB6 sequences (published `Rnd` outputs).
2. **Gaussian.** Port `Gaussian()` exactly: polar Box–Muller, fresh v2 with v1 cached, cache persisting across learning and testing.
3. **RNG call order.** Reproduce VB6's call order (see [gla-learning-fidelity](gla-learning-fidelity.md)): noise before exemplar, cumulative-interval sampling, biased shuffle, one noisy grammar per test trial.
4. **Seed recovery tool** (a make target). Given a VB6 FullHistory file (which logs input, generated and heard forms per trial), simulate the first ~20 trials for every candidate state and report the match. Brute force runs in seconds in Rust.
5. **Prototype on one short GLA-SOT run** (collectable now: `smoke_gla_sot_history` in `conformance/automation/smoke_manifest.json` gives FullHistory via `gh workflow run vb6-goldens.yml -f manifest=...`) (e.g. 2,000 cycles, TinyIllustrativeFile). If the whole history replays bit-exactly, add `seed` to the manifest schema and make GLA/NHG goldens exact. If not, fall back to [statistical-conformance](statistical-conformance.md).
6. **Conformance runner.** Add `gla`/`nhg` dispatch to `rust/tests/conformance.rs` (main output, history side files, warnings) and move those cases into `manifest.json`.
7. **Web.** Done: `VbRnd` is seeded from the clock. Never expose the seed in the UI.

## Risks

- GLA-MaxEnt and NHG also need VB6 Single arithmetic to stay in lockstep.
- x87 vs libm last-bit differences in `Log`/`Sqr` could rarely flip a comparison.
- Long runs (1M trials × ~15 draws) approach the 2^24 period, so VB6's noise is measurably imperfect. That is another reason exact emulation beats "equivalent" randomness.

## Acceptance Criteria

- [x] `VbRnd` matches known VB6 sequences
- [x] Seed recovered for a real VB6 run, and the full history replays exactly (or the reason it can't is documented): blocked only by [gla-binary-source-mismatch](../gla-binary-source-mismatch.md)
- For bit-exact NHG/GLA replay: default-schedule plasticity interpolation `(p1·p1·p4)^(1/3)` is computed in f64 then rounded to f32; VB6 rounds intermediates to Single. Custom-schedule trial counts parse as integers, not VB6 `Val` (from nhg-noise-literal).
