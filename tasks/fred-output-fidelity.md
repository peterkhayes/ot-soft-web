---
status: open
type: bug
priority: low
depends_on: [winner-rival-model]
---

# FRed / mini-tableaux / misc classical output fidelity

## Description

Done (ported branch-for-branch from `Fred.bas`, `PrintMiniTableaux.bas`, `Main.frm:6481` `LookForMinimalPairs`; code in `rust/src/fred.rs`, `output/fred.rs`, `classical.rs` `MinimalPairs`, `output/classical_text.rs`):

- [x] Minimal pairs: VB6 stores 4, lists 5 (slot 5 reads form 0: empty derivation and empty mini-tableau), counts the rest. 6+ in the second direction of a contradiction returns `OtError::MinimalPairsOverflow` (`RCDResult::check_diagnostics`, called by every `format_*` export; see [error-handling](done/error-handling.md)).
- [x] Contradiction text now lists a mini-tableau per minimal pair (`PrintMiniTableaux.Main`, with `!` on the fatal violation).
- [x] Messages: FRed "None of the constraints prefers a loser...", the unsatisfiable/duplicate warnings (the duplicate one omits the input form, as VB6 does), "No such tableaux could be created...". FRed that stops there prints no rankings and no mini-tableaux.
- [x] Verbose FRed text is transcribed from `RecursiveRoutine` / `FusionOfTotalResidue` / `EntailmentCheck` / `ReportResults` (typed trace in `FRedResult::trace`, rendered in `output/fred.rs`); the "Final result" heading is a numbered level-1 heading. No golden covers verbose output yet ([golden-files](golden-files.md)).
- [x] `format_section_fred` uses `FRedResult::ranking_groups` (shared with `ranking_strings`); `format_fred_output` uses its filename.
- [x] "Not necessary (but included...)" continuation indent (longest abbreviation + 8).
- [x] HTML: unbordered header cells carry no class, header text `/a/:`, mini-tableau shading follows `PrintTableaux.Main` (`cl9` after the winner's first winning constraint). All harness `normalize` opt-outs for the Ilokano and Tiny RCD/BCD/LFCD cases are gone.

Open:

- [ ] **BCD specific edge case.** If every active faithfulness constraint is Subsetted, VB6 gets `RFCount = 0`, ranks nothing and fails. Rust (`bcd.rs` `rankable_faith.is_empty()`) ranks the leftovers.
- [ ] **BCD tie warning.** In VB6 this is only a MsgBox, shown when `mUpperTieFlag` is set (never for a tie in the final stratum). Rust writes a "Caution" paragraph into the output and includes final-stratum ties. Move it to a UI warning.
- [ ] **HowIRanked log.**
  - The message text differs.
  - Rust includes the necessity/mass-deletion reruns and FRed lines.
  - VB6 `RCD.bas` has no `Option Explicit`, so `mNumberOfConstraints` is implicitly 0 and `mFaithfulness` stays all-False (`RCD.bas:83`). VB6 therefore lists every constraint as "Markedness still unranked". Reproduce this.
- [ ] HTML FRed section is still a loose approximation (verbose detail in `<pre>`, rankings table); VB6 HTML FRed output is not compared by the harness.
- [ ] HTML contradictions skip the mini-tableau for the unfilled slot-5 evidence.

Notes:

- **FRed static state.** VB6's `Static CheckSet` and `mFailureFlag` are never reset per session. Not reproduced, by design (collect goldens in fresh sessions).

## Acceptance Criteria

- [ ] Remaining open items above
- [x] Fixtures (6+ minimal pairs; no loser-preferrers; unsatisfiable/duplicate warnings) covered by unit tests in `rcd.rs` and `fred.rs`. Still unverified against VB6: see the FRed rows in [golden-files](golden-files.md).
- [ ] `format_fred_output` (standalone FRed file) has no web caller and no VB6 equivalent (its title is invented). Remove the export unless a UI needs it.
