---
status: open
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

## Steps

- [ ] Define `OtError` (+ `code()`), convert `Result<_, String>` exports
- [ ] Audit VB6 crash sites (`Stop`, out-of-range array access, division by zero, `Log(0)`, file-handle bugs) and map each to an error code; list them in this file
- [ ] Replace indexing that VB6 would crash on with explicit checks returning `OtError`
- [ ] JS wrapper + instance re-creation (or Worker)
- [ ] Unit test: each mapped crash site returns its code; web test: a forced panic is recovered from
- [ ] Document the rule in `rust/CLAUDE.md`
- GLA exact proportions with fractional frequencies: VB6 shows a MsgBox and turns the option off; Rust turns it off and only logs (parser-values). Surface as a result warning.
