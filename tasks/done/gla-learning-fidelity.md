---
status: done
type: bug
priority: medium
depends_on: []
---

# GLA: learning loop, sampling and history files

## Description

Statistically these mostly don't matter, but each one breaks exact RNG replay ([seeded-rng](seeded-rng.md)) and some affect output.

- **Training-data selection.** VB6 uses cumulative frequency intervals (`FrequencyThresholds`, `boersma.frm:1686`); Rust builds a token pool. Port literally (needed for fractional frequencies).
- **Exact-proportions shuffle.** VB6 does a biased "swap each i with random j"; Rust uses Fisher–Yates. Port literally.
- **Order of random draws.** VB6 draws noise before choosing the exemplar (`2373` before `2380`).
- **Testing.** VB6 uses one noisy grammar per trial, shared by all forms; Rust draws fresh noise per form.
- **A priori.**
  - VB6 only calls `AdjustAPrioriRankings_Up` at initialization (`1436`), and applies it in MaxEnt mode too. In-learning enforcement is commented out (`2869`, `2888`).
  - Rust also calls `_Down` (`gla.rs`) and skips MaxEnt.
  - `_Down` lacks VB6's 0.0001 tolerance.
- **History files.**
  - VB6 GLACore (`2386-2413`) writes a History/FullHistory row on *every* trial; Rust writes rows only on mismatches.
  - The "(Initial)" row is hardcoded to 100/0 (`gla.rs`, `init_history_buffers`); VB6 prints the actual initial values.
- **"Run N times" output (CollateRuns).**
  - VB6 `MultipleRuns` (`1137-1156`) loops `RivalIndex = 1 To N` (all candidates).
  - Rust (`output/gla.rs`, `append_collate_run`) skips the first candidate, numbers from 0, and multiplies probabilities by 100.
  - G records use the abbreviation; VB6 uses the full name.
- **Exact-proportions crash.** Done in [error-handling](done/error-handling.md): whole frequencies return `gla_exact_proportions`, fractional ones add a result warning.
- Online MaxEnt sampling `Z = 0` and fall-through (`boersma.frm:2667`, `:2688`) hit `Stop` in VB6; Rust `maxent_sample` silently returns the last candidate. Done: `gla_maxent_zero_normalizer` / `gla_maxent_sampling_fell_through`; `ChunkedRunner::run_chunk` now returns `Result<bool, OtError>`. Table in [error-handling](done/error-handling.md).

## Acceptance Criteria

- [x] Each item ported; RNG draws happen in VB6's order
- [x] `collate_run_opts` uses struct update syntax.

## Notes (done)

- Already done earlier: cumulative-interval selection, biased exact-proportions shuffle.
- Single (f32) emulation in online MaxEnt sampling and the MaxEnt/Magri update; `Rnd()` draws are rounded to Single.
- Not changed: history number formatting (`{:.4}`, no VB6 `Print` spacing) and CollateRuns number formatting (`{:.3}` ranking values) stay with [gla-output-literal](../gla-output-literal.md). `Exp` overflow of a Single (runtime error 6) and testing with zero test trials (0/0, error 11) are not yet errors.
