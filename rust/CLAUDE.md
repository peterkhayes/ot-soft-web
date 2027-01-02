# Rust Library

Core data structures, parsing, and algorithms compiled to WebAssembly. No presentation logic belongs here.

## Modules

```
src/
  lib.rs        wasm-bindgen exports only (run_*/format_*), delegating to the modules below
  error.rs      OtError (stable `code()`, Display, JS Error conversion)
  panic.rs      Panic hook + last_panic_message() + debug_panic() test hook
  options.rs    JS-facing option types (Nhg/Gla/MaxEnt/Ft/FredOptions, AxisMode) + schedule/a priori text helpers
  log.rs        Stateful logger (ot_log! macro + thread-local buffer)
  tableau.rs    Data structures and tab-delimited file parsing
  zip.rs        Store-only ZIP writer (ZipBuilder) for the web's FilesFor<name> download
  winners.rs    VB6 winner/rival model (DeduceWinners), CheckSubsetRelations (computation only)
  apriori.rs    A priori rankings (partial orderings fed into RCD/LFCD)
  duplicates.rs Candidates with identical violations: detection, prompt, merging (FT + GLA)
  classical.rs  Shared by RCD/BCD/LFCD: RCDResult, necessity, FRed options, mini-tableau/diagnostic data, VB6 sorted indices
  rcd.rs        Recursive Constraint Demotion
  bcd.rs        Biased Constraint Demotion (faithfulness delay + specificity)
  lfcd.rs       Low Faithfulness Constraint Demotion
  fred.rs       Ranking argumentation (FRED / MIB)
  maxent.rs     Maximum Entropy learning
  nhg.rs        Noisy Harmonic Grammar
  gla.rs        Gradual Learning Algorithm (Stochastic OT + online MaxEnt)
  factorial_typology.rs  Factorial Typology (FastRCD, cross-classification, T-order)
  learning/     Shared by GLA/NHG/MaxEnt/FT runners
    schedule.rs   Multi-stage learning schedule (default or custom)
    exemplars.rs  Training-exemplar selection (VB6 FrequencyThresholds)
    initial_rankings.rs  GLA initial values + per-constraint Gaussian-prior mu/sigma (VB6 InitialRankingValues)
    likelihood.rs Log likelihood with the VB6 0.001 zero-probability rule
    rng.rs        Gaussian RNG (Box-Muller, matches VB6 Gaussian()) over vb6::rnd::VbRnd; `Rng::from_vb_rnd` replays a VB6 run
    runner.rs     ChunkedRunner trait
  output/       All report formatting (each file's doc names the VB6 module it mirrors)
    mod.rs          BROKEN_BAR, ClassicalReportOptions
    text_print.rs   VB6 PrintPara / PrintLevel1Header / PrintTextTable ports (shared text-report primitives)
    vb6_tableaux.rs  Literal PrintTableaux.Main draft-file printer, shared by every report with tableaux; AxisPicker = PickAxes
    classical_text.rs / classical_html.rs   RCD/BCD/LFCD reports (PrintTableaux/PrintMiniTableaux)
    classical_notes.rs   Cautionary note, constraint-set problem, stringency report
    fred.rs, maxent.rs, nhg.rs, gla.rs, factorial_typology.rs   Per-algorithm reports
    duplicate_violations.rs   "Candidates with duplicate violations" section (FT + GLA)
    hasse.rs        Hasse diagram DOT generation
    sorted_input.rs Sorted input file
  vb6/          VB6-emulation helpers (rnd.rs: `Rnd`/`Randomize` 24-bit LCG; num.rs: Val, IsNumeric, CLng, Single formatting incl. str_single (VB6 Str); sort.rs: forward and backward exchange sorts, descending_slot_order, lexicographically_before; text.rs: input byte decoding (UTF-8/Windows-1252, reports `InputEncoding`) and `encode_output`/`encode_html_output` (downloads mirror the input encoding; UTF-8 gets a BOM only if non-ASCII; unencodable chars in 1252 are `OtError::UnencodableCharacter`), Line Input splitting, Trim, Chomp/Residue cells, VacuousLine, char_len for column widths)
examples/
  gen_corpus/  `make corpus`, `make corpus-sweep`: synthetic conformance inputs (see `conformance/CLAUDE.md`)
  gla_seed_recovery.rs  `make gla-seed-recovery`: find a VB6 GLA-SOT run's Rnd state from its FullHistory, replay, report first divergence
```

## Testing

Tests live in each module's `#[cfg(test)]` section. Every new algorithm or public function must have tests that validate correctness against expected outputs — use the example files in `examples/` where possible. Use `make test` to run the full test suite.

## Linting

Run `make lint` to check Clippy linting. All warnings are treated as errors (`-D warnings`). New code must pass lint before committing.

## Where things go

- Computation never formats reports: add report text to `output/`, named after what it prints.
- VB6 runtime quirks (number formatting, sorting, `Rnd`) go in `vb6/`, not inline in an algorithm.
- Errors: if user input can reach a failure (including every VB6 crash or `Stop` path), return `OtError` (`error.rs`); add a variant with a stable `code()`, and list the VB6 site in `tasks/done/error-handling.md`. Unreachable invariants (Rust bugs) stay `unwrap`/`expect`/indexing panics. VB6 MsgBox-and-continue cases are warnings on the result (see `GlaResult::warnings`), not errors.
- Functions with more than 5 parameters take a small context/options struct.
