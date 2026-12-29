---
status: open
type: bug
priority: medium
depends_on: [winner-rival-model]
---

# A priori rankings: LFCD recollection

## Done

- RCD no longer exits early when no informative pairs remain (VB6 `RecursiveConstraintDemotion.bas` keeps looping), in `run_rcd_internal` and `run_rcd_with_winner_indices`.
- `apply_fred_options` passes a priori ERCs to FRed for RCD (MIB/details). BCD/LFCD pass none.
- No classical path uses `_Down`; only `gla.rs` does.

## Remaining

- LFCD with a priori: VB6 A Priori section (`Main.frm:5601`), FRed ERCs (`Fred.bas:162`) and the buggy necessity path (`Main.frm:5974`) depend only on the menu check, not the algorithm. The `lfcd_apriori` golden shows none of them (a priori probably inactive at capture), so Rust still omits all three for LFCD (`lfcd.rs` passes `&[]` to `compute_extra_analyses`; `lib.rs` passes `&[]` to `apply_fred_options`). **Recollect** with a priori rankings that change the LFCD ranking (e.g. Max>>*Coda), then make LFCD behave like RCD.
- Failure path still differs from VB6 (pseudo-stratum for unrankable constraints); see [classical-failure-path](done/classical-failure-path.md) (done).

## Acceptance Criteria

- [ ] `lfcd_apriori` recollected and passing with a priori effects active
