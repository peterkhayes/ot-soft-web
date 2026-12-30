---
status: done
type: infra
priority: high
depends_on: []
---

# Error-handling strategy (Rust/WASM ↔ JS)

## Background

VB6 OTSoft's algorithm code has almost no `On Error` handling (`On Error` mostly guards file I/O in `Main.frm`). A runtime error or a `Stop` statement in the compiled exe ends the program. Policy (Dec 2026): **reproduce VB6 bugs that don't crash; turn crashing paths into error returns.**

On `wasm32-unknown-unknown` a Rust panic aborts: JS sees a `WebAssembly.RuntimeError`, and the module instance is left in an unknown state (thread-local logger buffer, possibly held `RefCell` borrows). It is not safe to keep calling into it.

Today every export returns `Result<T, String>`, and `console_error_panic_hook` is installed.

## Design

The rule is **"can user input reach it?"**

1. **Reachable from input → `Result<T, OtError>`.** This includes every VB6 crash path, because input reaches them. Examples:
   - exact proportions in GLA (`boersma.frm:2555` writes to an unopened `DebugFile`)
   - 6+ minimal pairs in FRed (array overflow)
   - `Stop` statements in `boersma.frm`, `NoisyHarmonicGrammar.frm`, `FactorialTypology.bas`, `PrintMiniTableaux.bas`
   - `Log(0)` in MaxEnt's `LogProbabilityOfData`

   `OtError` is a typed enum with a stable machine-readable `code` and a human message, exported to JS as a structured error. VB6 `MsgBox`-and-continue cases are warnings in the result, not errors.
2. **Unreachable invariants (Rust bugs) → panic.** Don't put these behind `Result`; that would bury real bugs.
3. **JS backstop.** One wrapper around every WASM call:
   - catches `RuntimeError`
   - shows "Internal error — please report" with the panic message (captured via a custom panic hook into a JS-readable slot)
   - **re-creates the WASM instance**

   Strongly consider running computations in a Web Worker. Recovery then becomes "terminate and respawn the worker", and long GLA/NHG runs leave the main thread (today `useChunkedRunner` chunks on the main thread).

## Implementation (Dec 2026)

- Rust: `rust/src/error.rs` (`OtError`, `code()`, `Display`, `From<OtError> for JsValue` building a JS `Error` with `name === "OtError"` and `code`). Every `Result<_, String>` export and constructor now returns `Result<_, OtError>`.
- Rust: `rust/src/panic.rs` (panic hook keeping `console_error_panic_hook` output and storing the message; exports `last_panic_message()` and the test hook `debug_panic()`).
- Web: `web/src/wasm.ts` is the only module that imports `pkg/ot_soft.js`; see `web/CLAUDE.md`.

### Error codes

| Code | Meaning |
|------|---------|
| `tableau_too_short`, `no_constraints`, `constraint_name_mismatch`, `too_many_violation_columns` (`Main.frm:266`), `input_file_program_error` (`Main.frm:4384`, `:4174`), `no_input_forms` | Tableau file parse errors |
| `apriori_circular` | A priori rankings: circular chain (`APrioriRankings.bas` MsgBox then `End`). Other a priori problems are warnings (`apriori::parse_apriori`) |
| `apriori_rejected` | RCD only: the a priori file can't be used. VB6 stops with program error 72078 (`RecursiveConstraintDemotion.bas:77`); other algorithms go on without it |
| `schedule_bad_column_count`, `schedule_invalid_value`, `schedule_empty` | Custom learning schedule errors |
| `invalid_argument` | Malformed call (unknown algorithm name, wrong vector length) |
| `gla_exact_proportions` | VB6 crash: GLA exact proportions |
| `gla_initial_rankings_missing`, `gla_initial_rankings_truncated`, `gla_prior_sigma_zero` | VB6 MsgBox-and-abandon / crashes: initial-values file missing, `Line Input` past end of file (error 62), Gaussian prior sigma 0 (division by zero, error 11) |
| `gla_maxent_zero_normalizer`, `gla_maxent_sampling_fell_through` | VB6 `Stop`: online MaxEnt sampling (`Z = 0`; fell through the loop) |
| `gla_maxent_exp_overflow`, `gla_no_test_trials` | VB6 runtime errors: `Exp` overflow of a Single (error 6); zero SOT test trials (0/0, error 11) |
| `maxent_zero_expected_violations` | VB6 `Stop`: MaxEnt constraint never violated |
| `maxent_no_data`, `maxent_log_of_zero`, `maxent_log_of_negative` (`MyMaxEnt.frm:889`), `maxent_division_by_zero`, `maxent_overflow`, `maxent_newton_did_not_converge` | VB6 crashes in MaxEnt: no data (`End`), `Log(0)`, zero denominator, `Exp` overflow, Newton `Stop` |

### VB6 crash-site audit

Status: **implemented** (Rust returns the code) / **deferred-to-\<task\>** / **invariant** (unreachable in Rust, stays a panic) / **n/a**.

| VB6 location | Rust location | Code | Status |
|--------------|---------------|------|--------|
| `boersma.frm:2555` exact proportions `Print #DebugFile` to an unopened file (runtime error 52); applies when all frequencies are whole | `gla.rs` `Tableau::validate_gla_options`, called by `GlaInputs::prepare` (every GLA WASM entry point) | `gla_exact_proportions` | implemented |
| `boersma.frm:1505`, `:1515` initial-values file not found (MsgBox, run abandoned); `:1523`, `:1531` `Line Input` past end of file (error 62); `:2742`, `:2752` `/ (mSigma ^ 2)` with sigma 0 (error 11) | `learning/initial_rankings.rs` `initial_values`; `gla.rs` `update_ranking_values` | `gla_initial_rankings_missing`, `gla_initial_rankings_truncated`, `gla_prior_sigma_zero` | implemented |
| `boersma.frm` exact proportions with a fractional frequency: MsgBox, option turned off, run continues | `learning/exemplars.rs` `ExemplarSelector::exact_fallback_warning` | warning (`GlaResult.warnings()`, shown under the log likelihood) | implemented |
| NHG exact proportions with a fractional frequency (same MsgBox) | `nhg.rs` `NhgRunner::from_parts` (selector falls back) | warning (`NhgResult.warnings()`) | implemented |
| `NoisyHarmonicGrammar.frm:1167` non-stochastic choice combination: MsgBox, run continues | `nhg.rs` `NONSTOCHASTIC_WARNING` | warning (`NhgResult.warnings()`) | implemented |
| `NoisyHarmonicGrammar.frm:2616` first tie in Exponential NHG: MsgBox, run continues | `nhg.rs` `NhgStats::tie_warning` | warning (`NhgResult.warnings()`) | implemented |
| `NoisyHarmonicGrammar.frm:1150` Exponential NHG with upper plasticity >= 0.5: MsgBox, run abandoned | `nhg.rs` `validate_nhg_options` (skipped for a custom schedule, whose text box VB6 replaces by "(cust.)") | `nhg_exponential_plasticity_too_high` | implemented |
| `NoisyHarmonicGrammar.frm:1417-1436` customized or previous-run initial weights file missing: MsgBox, run abandoned | `nhg.rs` `initial_weights` (empty text) | `nhg_initial_weights_missing` | implemented |
| `NoisyHarmonicGrammar.frm:1441` `Line Input` past the end of the initial-weights file (error 62) | `nhg.rs` `parse_initial_weights` | `nhg_initial_weights_too_short` | implemented |
| `MyMaxEnt.frm:1134` `If mExpectedViolations(c) = 0 Then Stop` | `maxent.rs` `Tableau::validate_maxent_options` (up-front: no candidate of an attested input violates the constraint; skipped when iterations = 0); replaces the silent `continue` | `maxent_zero_expected_violations` | implemented |
| `MyMaxEnt.frm` `LogProbabilityOfData`: `Log(0)` for an attested candidate predicted at 0 (also zero Z, `Exp` overflow) | `maxent.rs` `Tableau::maxent_log_probability` | `maxent_log_of_zero`, `maxent_division_by_zero`, `maxent_overflow` | implemented |
| `MyMaxEnt.frm:1299` `If IterationIndex > 100000 Then Stop` in the Gaussian-prior Newton loop | `maxent.rs` `delta_using_prior` (f32 Newton) | `maxent_newton_did_not_converge` | implemented |
| `MyMaxEnt.frm` `CalculatePredictedRivalProportions` divides by a zero score sum (all `SafeExp` underflow); `CalculateExpectedViolations` `Stop` when expected underflows to 0 mid-run | `maxent.rs` `maxent_predicted_proportions`, `run_chunk` | `maxent_division_by_zero`, `maxent_zero_expected_violations` | implemented |
| `CalculateObservedProportions`: total frequency 0, MsgBox then `End` | `maxent.rs` `validate_maxent_options` | `maxent_no_data` | implemented |
| `Main.frm:6618-6620` `LookForMinimalPairs`: six or more minimal pairs for the second direction of a contradiction index `MinimalPairEvidence(.., 5, 2)` past slot 5 (subscript out of range). The first direction does not crash (its print guard is `<= 5`); VB6 stores 4 pairs and prints 5 (slot 5 reads form 0) | `classical.rs` `MinimalPairs::check_no_overflow`, called from `RCDResult::check_diagnostics` by every `format_*` export | `minimal_pairs_overflow` | implemented |
| `boersma.frm:2667` `If Z = 0 Then Stop` (Z is a `Single`, so large harmonies underflow it) | `gla.rs` `maxent_single_probabilities`, surfaced by the fallible `ChunkedRunner::run_chunk` | `gla_maxent_zero_normalizer` | implemented |
| `boersma.frm:2688` `Stop` after the sampling loop (online MaxEnt; `Single` accumulated probability never reaches the draw) | `gla.rs` `sample_by_accumulated_probability` | `gla_maxent_sampling_fell_through` | implemented |
| `boersma.frm` `GLATestGrammar` `NumberGenerated / LocalSum` with zero test trials (division by zero, error 11) and `Exp` overflow of a `Single` (error 6) | `gla.rs` `maxent_single_probabilities`; `GlaRunner::from_parts` | `gla_maxent_exp_overflow`, `gla_no_test_trials` | implemented |
| `boersma.frm:3188` `LocalWinner = 0`, `:3461` winner-preferring constraint | `gla.rs` `evaluate_with_order` / `mark_active_constraints` always yield a winner | none | invariant |
| `boersma.frm:2104` `Stop` under `mnuDebug` | not ported (debug menu) | none | n/a |
| `NoisyHarmonicGrammar.frm:2018`, `:2226` NHG with a priori rankings: "not implemented" `Stop` | `nhg.rs` `NhgRunner::from_parts` (a priori text given, at least one trial) | `nhg_apriori_not_implemented` | implemented |
| `Main.frm:3145` `Stop` after the settings-restore MsgBox | UI-level, not ported | none | n/a |
| `Stop` after `GoTo ... ReturnPoint` / `Exit Sub` (boersma 2487, 2526, 2590, 2621, 3391, 3423; NHG 1388, 1455, 1477, 2074, 2139, 2216; FT 202, 308, 327, 471, 1232, 1295; PrintMiniTableaux 248, 324, 432) | none | none | n/a (dead sentinel code, never executed) |

Deliberate behaviour change: the web flow test `GLA: exact proportions` used to expect a successful run; it now expects the `gla_exact_proportions` error, because VB6 crashes on that input.

### Panic recovery

Recovery is **not** a Web Worker (see [web-worker](web-worker.md)). `wasm.ts` catches `WebAssembly.RuntimeError`, reads `last_panic_message()`, loads a second instance of the glue (cache-busted URL import with the `.wasm` passed explicitly), swaps it in behind the exported wrappers, and bumps a generation counter. `App` then shows an "Internal error — please report: <panic>" banner, re-parses the tableau and remounts the panels (their results belonged to the dead instance).

## Steps

- [x] Define `OtError` (+ `code()`), convert `Result<_, String>` exports
- [x] Audit VB6 crash sites and map each to an error code (table above)
- [x] Replace indexing that VB6 would crash on with explicit checks returning `OtError` (the implemented rows; the rest are deferred in their owning tasks)
- [x] JS wrapper + instance re-creation
- [x] Unit test: each implemented crash site returns its code; web test: a forced panic is recovered from (`web/tests/flows/internal-error.test.tsx`)
- [x] Document the rule in `rust/CLAUDE.md`
- [x] GLA exact proportions with fractional frequencies surfaces as a result warning
