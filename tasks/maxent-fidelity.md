---
status: open
type: bug
priority: medium
depends_on: [parser-values]
---

# MaxEnt: Single-precision emulation and remaining divergences

## Description

Batch MaxEnt is deterministic, so with VB6's arithmetic it should match goldens exactly.

Done (Dec 2026):

- Single (f32) emulation in `rust/src/maxent.rs`: f32 storage, f64 expression evaluation, rounding at each assignment, VB6 loop order, `SafeExp` overflow to 0, slowing factor starts at 0, final predicted proportions recomputed with plain `Exp` (QuickiePrintout), `eHarmony` from the last `LogProbabilityOfData`.
- Crash sites as `OtError` (see `done/error-handling.md`): zero expected violations (also mid-run on underflow), `Log(0)`, zero denominators, `Exp` overflow, Newton-loop `Stop` (f32 Newton), no data.
- History files: `Print #` on Singles (`str_single` + trailing space), `Trim(Str())` for probabilities; both default on (VB6 `Form_Load`).
- "Decimal places" (`MaxEntOptions::decimal_places`, `NDecimalPlaces` via `format_fixed`; outside 0..=10 uses `Str`). Note `Val("")` is 0, so a blank VB6 box means 0 decimals, not "full".
- Report rebuilt on `para`/`SectionCounter`/`centered_text_table`; all `normalize` opt-outs removed (strict).
- Iteration default: Rust keeps 5 (VB6's design-time `txtPrecision`; the real `Form_Load` value comes from the ini and is 0 if unset). Conformance cases pass `iterations` explicitly.

## Remaining

- [ ] Only `TinyIllustrativeFile` (0 iterations) has a golden. Collect VB6 goldens with iterations > 0 (Ilokano, Anttila, 100/1000 iterations; the prior is unreachable in VB6) and verify the f32 emulation: where VB6 rounds inside multi-operand `Single` expressions (e.g. `Single * Single` before adding) is a guess (whole expression in f64, round at assignment).
- [ ] Web UI input for decimal places (option exists in Rust/WASM only).
- [ ] VB6 denormal handling in `SafeExp` (Rust keeps f32 denormals).
- [ ] Newton-loop `MsgBox` fallback (runtime error inside `DeltaUsingPrior`) is applied silently; VB6 shows a MsgBox. The prior is not reachable in VB6 anyway (hardcoded off).

## Acceptance Criteria

- [ ] Weights after 1, 2, 5, 10, 100 and 1000 iterations match VB6 to all printed digits on the synthetic MaxEnt set
- [x] History file formats match VB6
