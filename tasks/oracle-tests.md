---
status: open
type: testing
priority: medium
depends_on: []
---

# Oracle and property tests (no VB6 needed)

## Description

These checks have known correct answers, independent of VB6.

- **Stochastic OT, two candidates and one ranked pair.** P = Φ(Δ/(2√2)), so learned Δ ≈ Φ⁻¹(p)·2√2 (e.g. 70/30 → Δ ≈ 1.48).
- **MaxEnt, one constraint and two candidates.** Converged weight = log(p/(1−p))/Δv. GIS log likelihood never decreases between iterations. Iteration 1 from zero weights can be checked by hand.
- **Online vs batch MaxEnt.** Online MaxEnt with tiny final plasticity approaches the batch optimum (would have caught the [dedupe-learning-loops](done/dedupe-learning-loops.md) sign bug).
- **NHG with fixed weights and 0 learning cycles**, 100k+ tests, compared with closed forms per noise variant:
  - variant A: P = Φ(Δw/√2), adjusted for clamping
  - VB6 late noise: Φ(Δ/√(2·nc))

  Use χ²/binomial tests. NHG initial weights come from `NhgOptions::initial_weights_mode` (`Customized` takes `abbreviation<TAB>weight` lines).
- **Factorial typology.** FastRCD agrees with brute-force enumeration of all rankings on small tableaux (≤6 constraints).
- **RCD.** RCD succeeds iff the observed winners form a pattern in the factorial typology.

Use a seeded RNG ([seeded-rng](done/seeded-rng.md)) and keep run counts modest so `make test` stays fast. Gate heavy runs behind `#[ignore]` plus a make flag.

## Acceptance Criteria

- [ ] Each oracle above implemented as a Rust test
