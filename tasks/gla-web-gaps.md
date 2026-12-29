---
status: open
type: bug
priority: low
depends_on: []
---

# GLA web UI gaps (from gla-initial-rankings-prior)

- [ ] "Use results of previous run" text is not tied to the tableau (VB6 ties it to the input file name). A previous run from a different tableau gives `gla_initial_rankings_truncated` or, if longer, silently wrong values. Clear or key the stored values by tableau.
- [ ] A priori rankings UI is shown only in Stochastic OT mode; VB6 (and the Rust port since gla-learning-fidelity) applies them in MaxEnt mode too.
- [ ] `MostRecentRankingValues` text writes f64 with Rust `{}`; VB6 `Print` of a Double may differ (exponent form). Move to `vb6/num.rs` when gla-output-literal ports Print formatting.
