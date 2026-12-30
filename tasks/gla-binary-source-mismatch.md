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

Probably explains Bruce's report that Rust's Stochastic OT does better than VB6 ([stochastic-ot-accuracy](stochastic-ot-accuracy.md)).

## Decide

Which to follow: the exe (our goldens) or the source? The stale update is a real learning bug: it moves non-distinguishing constraints. Ask Bruce ([bruce-requests](bruce-requests.md)) which code built the exe and which behavior he intends.
