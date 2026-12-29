# Rust Library

Core data structures, parsing, and algorithms compiled to WebAssembly. No presentation logic belongs here.

## Modules

```
src/
  lib.rs        WASM exports, stateful logger (ot_log! macro + thread-local buffer)
  tableau.rs    Data structures and tab-delimited file parsing
  winners.rs    VB6 winner/rival model (DeduceWinners), CheckSubsetRelations, Cautionary Note, stringency report
  apriori.rs    A priori rankings (partial orderings fed into RCD/LFCD)
  rcd.rs        Recursive Constraint Demotion
  bcd.rs        Biased Constraint Demotion (faithfulness delay + specificity)
  lfcd.rs       Low Faithfulness Constraint Demotion
  fred.rs       Ranking argumentation (FRED / MIB)
  maxent.rs     Maximum Entropy learning
  nhg.rs        Noisy Harmonic Grammar
  gla.rs        Gradual Learning Algorithm (Stochastic OT + online MaxEnt)
  factorial_typology.rs  Factorial Typology (FastRCD, cross-classification, T-order)
  hasse.rs      Hasse diagram DOT generation (FRed Hasse: fred_hasse_dot)
  sorted_input.rs  Sorted input file (reorder constraints/candidates by ranking)
  rng.rs        Shared Gaussian RNG (Box-Muller, matches VB6 Gaussian()) for GLA/NHG
  schedule.rs   Multi-stage learning schedule (default or custom) for GLA/NHG
  likelihood.rs Log likelihood with the VB6 0.001 zero-probability rule (GLA/NHG)
  exemplars.rs  Training-exemplar selection for GLA/NHG (VB6 FrequencyThresholds cumulative intervals)
  vb6/          VB6-emulation helpers (num.rs: Val, IsNumeric, CLng, Single formatting)
```

## Testing

Tests live in each module's `#[cfg(test)]` section. Every new algorithm or public function must have tests that validate correctness against expected outputs — use the example files in `examples/` where possible. Use `make test` to run the full test suite.

## Linting

Run `make lint` to check Clippy linting. All warnings are treated as errors (`-D warnings`). New code must pass lint before committing.
