---
status: done
type: bug
priority: medium
depends_on: [winner-rival-model]
---

# RCD/BCD failure output, strata and diagnostic tableaux

## Description

Done (Dec 2026):

- **Failure text.** `Main.frm:5589-5598` ported (`classical_notes.rs::ranking_failure_*`): no strata, no Tableaux/necessity/FRed/mini-tableaux on failure; "To obtain diagnostic tableaux" hints only when diagnostics are off. Text and HTML.
- **Failure strata.** RCD (and `run_rcd_with_winner_indices`) put unrankable constraints in a pseudo-stratum with `num_strata = current_stratum` (`RCDResult::assign_pseudo_stratum`). BCD sets `num_strata = current_stratum` and leaves leftovers at 0 (`BCD.bas`). LFCD already matched.
- **Diagnostic filter.** `compute_diagnostic_filter` drops the `>0` guard (VB6 `Stratum < NumberOfStrata` counts stratum 0), so BCD failure yields empty diagnostics, as VB6.
- **Layout.** "Diagnostic Tableaux" and "Tableaux" headers are always printed; `RCDResult::diagnostic_subtableau` builds the filtered tableau and the standard printers render it, with exclamation points off (`SentExclamationPointChoice = False`, `FATAL_MARK`/`NO_FATAL_MARK`).
- Unit tests: `rcd.rs` (3-way cycle plus always-satisfied C0; RCD and BCD, diagnostics on/off, text and HTML).

## Not reproduced

- The follow-up "VB6 prints the A Priori Rankings section after `SkipHooeyPoint`" does not hold in the source: `PrintOutTheAprioriRankings` is called only from `SummarizeRankerResults` (`Main.frm:5605`), which the `GoTo SkipHooeyPoint` (`Main.frm:5336`) skips. Rust omits it. Confirm with a golden (see `golden-files.md`).

## Acceptance Criteria

- [x] Fixture: 3-way cycle across three forms plus always-satisfied C0 (fails at stratum 2), diagnostics on and off (unit tests)
- [ ] VB6 golden for the same fixture (`golden-files.md`)
