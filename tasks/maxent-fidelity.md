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

- Web "Decimal places" text box (`MaxEntOptions.decimal_places_text`, Rust applies `Val`: blank/non-numeric is 0, non-whole or outside 0..=10 is `Str`), persisted in `otsoft:params:maxent`.
- Newton `On Error` MsgBox is a warning on `MaxEntResult::warnings` (text `Error.  Function value is<Str>.  Delta is<Str>`, `FunctionValue` stale if its own assignment failed; duplicates listed once), shown in MaxEntResults. Delta-update overflow also falls back now.

## Rounding review (Dec 2026, from `MyMaxEnt.frm`)

VB6 types results from operands: Single op Single is Single (including `/`); Single with Long, or anything with Double, is Double; `Exp`/`Log` use Double. Native-compiled VB6 keeps intermediates on the x87 stack and rounds at stores (p-code would round per operation); undocumented, so unverified. Rust evaluates each expression unrounded in f64, rounding at the assignment. Exact (Double intermediates): `Harmony + W*Viol`, `Z + eHarmony`, `eHarmony / Z`, `Observed + Freq*Viol`, `Delta` update `W - Delta`. Uncertain (inner Single*Single or Single/Single): `Buffer + LogProb*Freq`, `Total*Pred*Viol`, `Log(Obs/Exp)/Slowing`, and in `DeltaUsingPrior` `Delta*Slowing` and `(W+Delta)/Sigma`. No clear mistakes found (frequencies are already Single-rounded at parse). Documented in the `maxent.rs` module doc.

## Remaining

- [ ] Only `TinyIllustrativeFile` (0 iterations) has a golden (wanted goldens: `golden-files.md`). After collecting VB6 goldens with iterations > 0 (Ilokano, Anttila, 100/1000 iterations), verify the f32 emulation; the open question is whether VB6 rounds the inner `Single * Single` / `Single / Single` intermediates (see "Rounding review").
- [ ] VB6 denormal handling in `SafeExp` (Rust keeps f32 denormals).

## Acceptance Criteria

- [ ] Weights after 1, 2, 5, 10, 100 and 1000 iterations match VB6 to all printed digits on the synthetic MaxEnt set
- [x] History file formats match VB6
