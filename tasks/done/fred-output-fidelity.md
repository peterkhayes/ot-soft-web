---
status: done
type: bug
priority: low
depends_on: [winner-rival-model]
---

# FRed / mini-tableaux / misc classical output fidelity

## Description

Done (ported branch-for-branch from `Fred.bas`, `PrintMiniTableaux.bas`, `Main.frm:6481` `LookForMinimalPairs`; code in `rust/src/fred.rs`, `output/fred.rs`, `classical.rs` `MinimalPairs`, `output/classical_text.rs`):

- [x] Minimal pairs: VB6 stores 4, lists 5 (slot 5 reads form 0: empty derivation and empty mini-tableau), counts the rest. 6+ in the second direction of a contradiction returns `OtError::MinimalPairsOverflow` (`RCDResult::check_diagnostics`, called by every `format_*` export; see [error-handling](error-handling.md)).
- [x] Contradiction text now lists a mini-tableau per minimal pair (`PrintMiniTableaux.Main`, with `!` on the fatal violation).
- [x] Messages: FRed "None of the constraints prefers a loser...", the unsatisfiable/duplicate warnings (the duplicate one omits the input form, as VB6 does), "No such tableaux could be created...". FRed that stops there prints no rankings and no mini-tableaux.
- [x] Verbose FRed text is transcribed from `RecursiveRoutine` / `FusionOfTotalResidue` / `EntailmentCheck` / `ReportResults` (typed trace in `FRedResult::trace`, rendered in `output/fred.rs`); the "Final result" heading is a numbered level-1 heading. No golden covers verbose output yet ([golden-files](../golden-files.md)).
- [x] `format_section_fred` uses `FRedResult::ranking_groups` (shared with `ranking_strings`).
- [x] "Not necessary (but included...)" continuation indent (longest abbreviation + 8).
- [x] HTML: unbordered header cells carry no class, header text `/a/:`, mini-tableau shading follows `PrintTableaux.Main` (`cl9` after the winner's first winning constraint). All harness `normalize` opt-outs for the Ilokano and Tiny RCD/BCD/LFCD cases are gone.

- [x] BCD tie warning: now only the UI warning (`RCDResult::tie_warning`), no report text. Matches `BCDExitTasks` (BCD.bas:771): only `mUpperTieFlag`, so a tie in the final stratum never warns; `mTieFlag` persists across strata (BCD.bas:156, 581-588).
- [x] BCD specific edge case (option removed from the UI, kept minimal): with every active faithfulness constraint Subsetted, nothing is ranked and BCD fails (BCD.bas:468-492). "Favor Specificity" logs every blocker like VB6 (no `break`).
- [x] HowIRanked log: RCD text transcribed from RecursiveConstraintDemotion.bas (headers, a priori lines, "joins new stratum", failure text, results after the informativeness update); `log_results_so_far` ports `PrintResultsOfRankingSoFar` (blank lines, faithfulness passed in). RCD passes all-False faithfulness (VB6 `mFaithfulness` quirk), so it lists every constraint as markedness. Necessity/mass-deletion reruns and FRed run under `log::suppressed`. The "Input file:" line is omitted (no path in the library).
- [x] HTML FRed: verbose adds the two-column ERC table (Fred.bas:862-898) and both tables use one helper (`PrintHTMTable` cell format). Headings/paragraphs stay `<h2>`/`<p>` (the harness compares only tables).
- [x] `format_fred_output` and `FRedResult::format_report` removed (no caller).

- [x] BCD/LFCD HowIRanked text transcribed from `BCD.bas` / `LowFaithfulnessConstraintDemotion.bas` (Rust-invented "Starting"/"After stratum"/"SUCCEEDED" lines gone; "Input file:" omitted). LFCD prints full constraint names where VB6 says `Abbrev(i)`: `Main.frm:5298` swaps the arguments. No VB6 BCD/LFCD HowIRanked golden yet ([golden-files](../golden-files.md)).
- [x] HTML FRed verbose search tree: `<p>` paragraphs plus one `PrintHTMTable` per ERC set (`FRedResult::trace_html`); the empty-residue table has one empty row per working-set ERC.
- [x] HTML contradictions print the empty slot-5 mini-tableau.

Notes:

- **FRed static state.** VB6's `Static CheckSet` and `mFailureFlag` are never reset per session. Not reproduced, by design (collect goldens in fresh sessions).

## Acceptance Criteria

- [x] Open items above
- [x] Fixtures (6+ minimal pairs; no loser-preferrers; unsatisfiable/duplicate warnings) covered by unit tests in `rcd.rs` and `fred.rs`. Still unverified against VB6: see the FRed rows in [golden-files](../golden-files.md).
- [x] `format_fred_output` removed.
