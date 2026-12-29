---
status: open
type: bug
priority: low
depends_on: []
---

# GLA/NHG follow-ups (from gla-initial-rankings-prior, nhg-output-literal)

- [ ] "Use results of previous run" text is not tied to the tableau (VB6 ties it to the input file name). A previous run from a different tableau gives `gla_initial_rankings_truncated` or, if longer, silently wrong values. Clear or key the stored values by tableau.
- [ ] A priori rankings UI is shown only in Stochastic OT mode; VB6 (and the Rust port since gla-learning-fidelity) applies them in MaxEnt mode too.
- [ ] `MostRecentRankingValues` text writes f64 with Rust `{}`; VB6 `Print` of a Double may differ (exponent form). Move to `vb6/num.rs` when gla-output-literal ports Print formatting.
- [ ] GLA `InitialRankings` and NHG `InitialWeightsMode` (options.rs) are the same four VB6 choices, ported twice in parallel, with near-duplicate file parsers (learning/initial_rankings.rs vs nhg.rs) and web radio groups. Unify into one enum + parser + component if VB6 semantics match.
- [ ] NHG training counts increment on every selection; VB6 skips the count in the rare no-interval-match case (from nhg-output-literal).
