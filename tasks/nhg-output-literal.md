---
status: open
type: bug
priority: medium
depends_on: [nhg-noise-literal, vb6-exchange-sort]
---

# NHG: port output files and missing options literally

## Description

`NhgResult::format_output` (`output/nhg.rs`) was redesigned compared with VB6 `PrintNHGResults` / `NHGTestGrammar` / `PrintFinalDetails`:

- Rust adds a "Parameters:" block and a "Constraint Weights (sorted)" section. VB6 explicitly dropped sorting in Dec 2025.
- Weight lines are reordered: VB6 prints the weight first (`FillStringTo(..,10)`).
- Rust adds a `>` marker on candidates.
- Matchup "Input #": VB6 prints `mActualFrequencyShare` (`3031`); Rust prints the file frequency. "Gen. #": VB6 prints the raw count; Rust prints `round(prob × trials)`, which is wrong when a trial had no winner.
- Missing:
  - approximate tableaux
  - "Testing the Grammar: Details" (average error, log likelihood to 3 dp, learning time)
  - "Parameter Values Used" (variant text, noise, negative-weight clip counts, tie counts, initial weights, schedule table)
  - the TabbedOutput and MostRecentWeights files
- History files:
  - VB6 writes every 201 cycles (`DummyCounter` quirk, `2024-2044`); Rust every 200.
  - VB6 formats numbers with `Print #` on Singles; Rust uses `{:.4}`.
  - The full history prints unsigned plasticity (`2185/2201`) in VB6; Rust prints the signed delta.
- Missing option: VB6's four initial-weight modes (default, separate M/F, custom file, previous run). Rust always starts at 0. A custom initial-weights file is also needed for the statistical tests in [oracle-tests](oracle-tests.md).

## Acceptance Criteria

- [ ] Output files match VB6 layout
- [ ] Initial-weight modes ported

- [ ] NHG exact proportions with a fractional frequency: VB6 shows a MsgBox and carries on. Rust only logs it; add `warnings` to `NhgResult` like `GlaResult::warnings()` (see [error-handling](done/error-handling.md)).
