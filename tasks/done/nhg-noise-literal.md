---
status: done
type: bug
priority: medium
depends_on: []
---

# NHG: transcribe GenerateAForm and the schedule branch-for-branch

## Description

Only the default variant (A) matches VB6. Other variants were "fixed".

- **Late noise (G).** VB6 `NoisyHarmonicGrammar.frm:2574-2582` adds a fresh Gaussian per constraint, including zero-violation cells: `H += w·v + g`, so noise variance = number of constraints. The exponential form is `Σ exp(w·v + g)`. Rust `nhg.rs:108-120` adds one Gaussian per candidate, and its exponential form is `Σexp(w·v) + noise`.
- **E/F (per-cell noise added after multiplying).** VB6 `2553` checks `w + Perturbation(c)/v < 0`. In per-cell mode `Perturbation` is never filled (redimmed to zeros every call), so the check reduces to `w < 0`. Rust `nhg.rs` uses the real per-cell noise.
- **C (noise in zero-violation cells).** VB6 `2503-2509` zeroes a zero cell's contribution unless negative weights are allowed, so C behaves like D by default. Rust `nhg.rs` keeps the noise. For nonzero cells in the exponential form, VB6 applies the negative check (`2494`); Rust skips it.
- **Noise scale.** VB6 applies `mNoise` (0.1 for exponential) only in variant A (`2372`); the other variants use an unscaled Gaussian (`2365`, `2424`, `2580`). Rust scales every variant.
- **B′ (exponential, per-cell).** VB6 `2425-2437` clamps the local weight to 0 even in exponential mode; Rust (`nhg.rs`) exempts it.
- **Schedule.** VB6 NHG reads **3 columns** (Trials, PlastMark, PlastFaith; `1680-1692`); Rust `learning/schedule.rs` requires 5, so real VB6 NHG schedule files are rejected. Rust also rounds custom stages up for exact proportions; VB6 only rounds the default schedule.
- **Shuffle.** VB6 uses a naive swap-any-position shuffle; Rust uses Fisher–Yates.
- **Precision.** Weights, harmonies and `BestHarmony` are `Single` in VB6, so exact ties happen more often than in f64. Store weights and harmonies as f32 values.

## Acceptance Criteria

- [x] `generate_form` mirrors VB6 `GenerateAForm` branch by branch, with VB6 line refs in comments
- [x] 3-column NHG schedule files accepted
- [x] Per-variant structural tests added; closed-form statistical tests are tracked in oracle-tests (see [oracle-tests](../oracle-tests.md))
