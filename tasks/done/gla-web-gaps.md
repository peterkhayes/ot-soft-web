---
status: done
type: bug
priority: low
depends_on: []
---

# GLA/NHG follow-ups (from gla-initial-rankings-prior, nhg-output-literal)

- [x] "Use results of previous run" text is not tied to the tableau (VB6 ties it to the input file name). A previous run from a different tableau gives `gla_initial_rankings_truncated` or, if longer, silently wrong values. Clear or key the stored values by tableau.
- [x] A priori rankings UI is shown only in Stochastic OT mode; VB6 (and the Rust port since gla-learning-fidelity) applies them in MaxEnt mode too.
- [x] `MostRecentRankingValues` uses VB6 `Print` formatting (done in gla-output-literal).
- [x] GLA `InitialRankings` and NHG `InitialWeightsMode` (options.rs) are the same four VB6 choices, ported twice in parallel, with near-duplicate file parsers (learning/initial_rankings.rs vs nhg.rs) and web radio groups. Unify into one enum + parser + component if VB6 semantics match.
- [x] NHG training counts increment on every selection; VB6 skips the count in the rare no-interval-match case (from [nhg-output-literal](done/nhg-output-literal.md)).

Notes:
- Previous-run GLA values are stored with the tableau text they came from (like NHG); other tableaux see none.
- `InitialWeightsMode` removed; NHG uses `InitialRankings` and the web uses `InitialValuesChoice`. Semantics differ in files and defaults, so parsers stay separate: GLA reads `ModelParameters.txt` / `MostRecentRankingValues.txt` (optional header, value/Mu/Sigma, starts at 100 or 0); NHG reads `InitialRankings.txt` / `MostRecentWeights.txt` (no header, one weight per line via `s.Residue`, starts at 0).
- NHG counts training only on an interval hit (`ExemplarSelector::select_counted`).
