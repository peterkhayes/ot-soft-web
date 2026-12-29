---
status: open
type: bug
priority: high
depends_on: [dedupe-learning-loops]
---

# GLA: testing-phase statistics (likely root cause of stochastic-ot-accuracy)

## Description

- **Log likelihood (most likely root cause).** VB6 `Module1.bas:608-636` `CalculateLogLikelihood` replaces a predicted probability of 0 for an attested candidate with 0.001 (per Zuraw & Hayes 2017), adding `ln(.001) × frequency`, and prints a "Caution…" line. Rust `gla.rs:1100` and `:1799` skip those terms (`if pred > 0.0`), treating them as probability 1. `nhg.rs:724` already applies the 0.001 rule. Roughly 23 zero-predicted Anttila tokens would explain the reported −845.87 vs −1007.64 gap.
- **Noise.** VB6 `Gaussian()` (`boersma.frm:2919-2955`) always returns 2·N(0,1). `NoiseMark`/`NoiseFaith` (read at 2354-2355) are only passed to the progress display, so custom-schedule noise columns are ignored. Rust `ot_evaluate` (`gla.rs:45`) uses per-stage noise, and testing uses the last stage's noise (`gla.rs:1039`, `1717`).
- **Average error denominator.** VB6 `boersma.frm:3121` sums `NumberOfRivals + 1` per form (candidates + forms); Rust (`gla.rs:1079`, `1785`) divides by candidates only. Note: VB6 form-level counters (`mTotalNumberOfRivals`, `mTotalFrequency`) are never reset, so a second run in one session doubles them. Not reproduced; collect goldens in fresh sessions.
- **Active constraints.** VB6 (`boersma.frm:3445-3462`) marks a constraint active if it is decisive in *any* noisy test evaluation. Rust `compute_active_constraints` (`gla.rs:212`) uses one noise-free evaluation.
- **Matchup table.** VB6 "Input Number (exact)" is `mActualFrequencyShare` (tokens actually sampled); Rust prints the file frequency and omits the 5th SOT column.

## Acceptance Criteria

- [ ] Each item matches VB6
- [ ] Update [stochastic-ot-accuracy](stochastic-ot-accuracy.md) with findings; check whether BPH's VB6 output shows the "Caution" line
