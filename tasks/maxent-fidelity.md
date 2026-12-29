---
status: open
type: bug
priority: medium
depends_on: [parser-values]
---

# MaxEnt: Single-precision emulation and remaining divergences

## Description

Batch MaxEnt is deterministic, so with VB6's arithmetic it should match goldens exactly. That makes it the best target for synthetic conformance data.

- **Precision.**
  - VB6 stores almost everything in MaxEnt as `Single` (f32): weights, observed/expected violations, Z, probabilities, `Delta`. Only `eHarmony` is a Double.
  - VB6 evaluation rules: Single×Long → Double; `Exp`/`Log` return Double; the result is rounded to Single on assignment.
  - f32 `Exp(-H)` underflows to 0 once H > ~103 (reachable with weights capped at 50), which zeroes expected violations.
  - Emulate this: store f32, evaluate each expression in f64, round to f32 at each assignment, keep VB6's loop order. Emulate `SafeExp`'s overflow to 0 (argument > ~88.7).
- **Slowing factor.** VB6 initializes it to 0; Rust (`maxent.rs`) uses 1.0. It is computed once in preliminaries, not every iteration.
- **Edge cases.**
  - Expected violations = 0: VB6 hits `Stop` (~1134); Rust `continue`s.
  - `LogProbabilityOfData` would do `Log(0)` for an attested candidate predicted at 0; Rust silently skips it.
  - Rust guards Z with 1e-300; VB6 divides 0 by 0.

  Expected violations = 0 is done (`maxent_zero_expected_violations`, checked up front). Remaining, per [error-handling](done/error-handling.md):
  - [ ] `LogProbabilityOfData` `Log(0)` for an attested candidate predicted at exactly 0: return an `OtError` (needs the f32 emulation to know when it happens).
  - [ ] Gaussian-prior Newton loop `If IterationIndex > 100000 Then Stop` (`MyMaxEnt.frm:1299`): return an `OtError` instead of looping.
  - [ ] Add a test for each new code to `rust/src/maxent.rs`.
- **History files.**
  - `HistoryOfWeights`: VB6 formats with `Print #` on Singles; Rust uses `{:.4}` (`maxent.rs`).
  - `HistoryOfOutputProbabilities`: VB6 uses `Trim(Str(Single))` (`.5`, `1.234568E-02`); Rust uses f64 `Display` (`maxent.rs`).
  - Both histories default **on** in VB6 `Form_Load`; Rust has them off.
- **Missing option.** "Decimal places" (`txtDecimalPlaces`); Rust hardcodes 3. Blank → `Str()` at 7 significant digits. Useful for strict conformance.
- **Iteration default.** `Form_Load` takes it from the ini value `gNumberOfDataPresentations`, which is shared with GLA/NHG cycles (0 if unset). Pick the default deliberately and document it; the manifest descriptions currently contradict each other ("0 iterations" vs "5 iterations (VB6 default)").
- Resolve `TinyIllustrativeFile_maxent_defaults` output-structure mismatch ([conformance-maxent-output](conformance-maxent-output.md)).

- **Harness opt-outs** (`TinyIllustrativeFile_maxent_defaults` in `conformance/manifest.json`; remove when fixed):
  - [ ] Whitespace: VB6 pads the matchup/tableau columns wide; Rust uses two-space separation.
  - [ ] Floats: VB6 prints Singles at 7 significant digits (`-2.772589`); Rust prints full f64 (`-2.772588722239781`).
  - [ ] Blank lines: Rust emits 2 extra blank lines.


## Acceptance Criteria

- [ ] Weights after 1, 2, 5, 10, 100 and 1000 iterations match VB6 to all printed digits on the synthetic MaxEnt set
- [ ] History file formats match VB6
