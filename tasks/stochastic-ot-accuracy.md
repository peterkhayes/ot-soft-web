---
status: open
type: bug
priority: medium
depends_on: []
---

# Stochastic OT: accuracy discrepancy with VB6

## Description

Bruce reported that our Stochastic OT gives different (seemingly better) results than VB6, and that the output display is a "distinct, subset" of VB6's.

## Findings (Dec 2026 review)

Likely causes, most likely first:

1. **Log likelihood.** VB6 replaces a 0 predicted probability for an attested candidate with 0.001 (`Module1.bas:608-636`) and prints a "Caution" line. Rust skips those terms (`gla.rs:1100`, `:1799`), so its log likelihood looks better. Roughly 23 zero-predicted Anttila tokens would explain −845.87 vs −1007.64.
2. **Noise.** VB6 always uses σ = 2 and ignores the custom-schedule noise columns; Rust uses them.
3. **Average error denominator** differs (VB6 counts candidates + forms).
4. **Active constraints** are defined differently.
5. **Output layout** was redesigned rather than ported. This is the "distinct, subset output display".

Fixes: [gla-statistics-fidelity](done/gla-statistics-fidelity.md) (done), [gla-learning-fidelity](done/gla-learning-fidelity.md) and [gla-output-literal](done/gla-output-literal.md).

**Fixed in gla-statistics-fidelity (Dec 2026):**

- Log likelihood now uses VB6's 0.001 rule via the shared `learning/likelihood.rs` (also used by NHG), and prints VB6's "Caution:  there were attested values assigned zero probability..." line after the log likelihood.
- Evaluation noise is a fixed SD of 2 for learning and testing; the schedule's noise columns are parsed but unused.
- Average error denominator is candidates + forms (`mTotalNumberOfRivals`).
- Active constraints are accumulated during the noisy testing evaluations (VB6 `mActive`); with no testing (MaxEnt or 0 test trials) none are active, as in VB6.
- Matchup "Input Number (exact)" is the number of learning tokens actually sampled (`mActualFrequencyShare`); the 5th SOT column (share per input, 4 places) was added.
- Still open: whether Bruce's VB6 output showed the "Caution" line.

**Likely remaining cause (Dec 2026):** the shipped exe's Stochastic OT update also moves constraints that don't distinguish the two candidates, unlike `source/vb6` and Rust ([gla-binary-source-mismatch](gla-binary-source-mismatch.md)). That would make VB6 learn worse, matching Bruce's report.

## Acceptance Criteria

- [x] Items 1-4 above fixed and merged (log likelihood 0.001 rule in `learning/likelihood.rs`; noise, denominator, active constraints per [gla-learning-fidelity](done/gla-learning-fidelity.md) and [gla-statistics-fidelity](done/gla-statistics-fidelity.md)). Item 5 (output layout) is done too: [gla-output-literal](done/gla-output-literal.md)
- [ ] After [gla-binary-source-mismatch](gla-binary-source-mismatch.md) is settled, rerun Bruce's comparison (or a seeded replay per [seeded-rng](done/seeded-rng.md)) and confirm agreement
- [ ] Ask Bruce whether his VB6 output showed the "Caution" line
