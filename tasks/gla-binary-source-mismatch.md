---
status: open
type: bug
priority: high
depends_on: []
---

# Shipped OTSoft 2.7 GLA-SOT differs from `source/vb6`

Found by replaying a real VB6 run ([seeded-rng](done/seeded-rng.md); `make gla-seed-recovery`, state `0x65EE00`, smoke case `smoke_gla_sot_history`). Both identify as "OTSoft 2.7, 2/1/2026".

## Differences

1. **Stochastic OT update.** In the exe, a constraint whose violations are equal in the generated and heard candidates gets the *previous* constraint's change (stale variable, reset to 0 per call). Source (`boersma.frm:2775-2845`) and Rust leave it unchanged.
   - Trial 2 (`at`: generated `a` [1,0,1,0], heard `?a` [0,0,1,1]): exe changes (+2,+2,+2,−2); source gives (+2,0,0,−2).
   - Rust with this rule replays all 2,000 trials exactly:
     ```rust
     let mut stale = 0.0;
     for each constraint c {
         if gen > obs { stale = plast * promo_scale } else if gen < obs { stale = -plast }
         rv[c] += stale;
     }
     ```
   - Untested: whether the stale value carries faith vs markedness plasticity across constraint types, and its interaction with Magri.
   - Seen again (Dec 2026) in Bruce's shipped exe: input `*A Max`, a `0 1` 90%, b `1 1` 10% ends with *both* constraints at -28.292 though Max never distinguishes them. The fixture `LearnerZeroPrediction` lists Max first to avoid this; put `*A` first again once decided.
2. **FullHistory change columns.** The source prints `RankingValueAdjustment`'s per-constraint change columns before each mismatched trial's row (`:2795-2836`); the exe's FullHistory has none. Rust follows the source (`record_mismatch_deltas`).
3. **A priori rankings.** The exe re-applies the a priori gap by *lowering* constraints after each update; the source (and Rust) only applies it to the initial values. Golden `LearnerForcedErrors_gla_sot`: *A should rise 0.01 per trial but falls with Max, staying exactly 20 below.
4. **Plasticity precision.** The exe's GLA plasticities are `Single`, the source's `mCustomPlastMark` is `Double`. Shows from about the 9th digit (`*TabbedOutput.txt`, CollateRuns): 248 online MaxEnt trials end at 1.10335345077328, source arithmetic gives 1.10335345846597.
5. **Texts.** The exe says "I'm sorry, but for computational reasons it is difficult to track the probability of candidates in Stochastic OT" (commented out at `:1412`), and NHG's zero-probability caution lacks the word "frequency" (`NoisyHarmonicGrammar.frm:3526`).

## Likely explanation

The exe was built from an *older* version than `source/vb6`. The block commented out at `boersma.frm:2845-2890` behaves like the exe in 1-3: `RankingValueChange` is not reset when violations are equal, `AdjustAPrioriRankings_Down` runs after each constraint, and nothing is printed to FullHistory. The live code above it looks like Bruce's later fix. If he confirms, Rust is already right, and SOT cases need goldens from a newer exe.

Probably explains Bruce's report that Rust's Stochastic OT does better than VB6 ([stochastic-ot-accuracy](stochastic-ot-accuracy.md)).

## Decide

Which to follow: the exe (our goldens) or the source? The stale update is a real learning bug: it moves non-distinguishing constraints. Ask Bruce ([bruce-requests](bruce-requests.md)) which code built the exe and which behavior he intends.
