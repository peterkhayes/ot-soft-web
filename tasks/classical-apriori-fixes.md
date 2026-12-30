---
status: open
type: bug
priority: medium
depends_on: [winner-rival-model]
---

# A priori rankings: VB6 rejects the Tiny a priori file for LFCD only

## Done

- RCD no longer exits early when no informative pairs remain (VB6 `RecursiveConstraintDemotion.bas` keeps looping), in `run_rcd_internal` and `run_rcd_with_winner_indices`.
- `apply_fred_options` passes a priori ERCs to FRed for RCD (MIB/details). BCD/LFCD pass none.
- No classical path uses `_Down`; only `gla.rs` does.

## Remaining

- LFCD with a priori: VB6 A Priori section (`Main.frm:5601`), FRed ERCs (`Fred.bas:162`) and the buggy necessity path (`Main.frm:5974`) depend only on the menu check, not the algorithm. The `lfcd_apriori` golden shows none of them (a priori probably inactive at capture), so Rust still omits all three for LFCD (`lfcd.rs` passes `&[]` to `compute_extra_analyses`; `lib.rs` passes `&[]` to `apply_fred_options`). **Recollect** with a priori rankings that change the LFCD ranking (e.g. Max>>*Coda), then make LFCD behave like RCD.
- **Finding (Dec 2026 CI run):** with `TinyIllustrativeFileAPriori.txt`, VB6 LFCD shows "Sorry, I can't do a priori rankings ... column 2, you have the constraint name *NoOns, but in the input file ... *No Onset" and runs without a priori (`golden/TinyIllustrativeFile/TinyIllustrativeFile_lfcd_apriori/dialogs.txt`). The same file raises no dialog for `rcd_apriori`/`ft_apriori`. So the existing golden *is* VB6's LFCD+a priori output for this file. Cause: `Main.frm:5298` passes `mAbbrev(), mConstraintName()` into LFCD's `ConstraintName(), Abbrev()` (swapped), so LFCD's `ReadAPrioriRankingsAsTable` checks headers against *full* names. On mismatch VB6 warns and runs without a priori; Rust neither warns nor drops it. Port: LFCD checks a priori headers against full names; a header mismatch becomes a warning (`RCDResult::warnings`) and the run continues without a priori. Then drop the `dialogs` leniency on `TinyIllustrativeFile_lfcd_apriori`. To test a priori effects in LFCD, recollect with a file whose headers are the full names.
- Failure path still differs from VB6 (pseudo-stratum for unrankable constraints); see [classical-failure-path](done/classical-failure-path.md) (done).

## Acceptance Criteria

- [ ] `lfcd_apriori` recollected and passing with a priori effects active
