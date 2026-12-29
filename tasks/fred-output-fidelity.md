---
status: open
type: bug
priority: low
depends_on: [winner-rival-model]
---

# FRed / mini-tableaux / misc classical output fidelity

## Description

- **Minimal pairs.**
  - VB6 stores up to 4 arguments (`< 5`), prints up to `<=5` (the 5th reads a zeroed slot), and the reverse loop has no limit, so 6+ arguments crash it.
  - Rust stores 5.
  - Reproduce the 4/5 quirk; turn the crash into an `OtError` (see [error-handling](done/error-handling.md)).
  - [ ] 6+ minimal pairs: return an `OtError` at the point VB6 overflows its array, with a unit test (site listed in the error-handling audit table).
- **Per-argument mini-tableaux.** Rust's text output omits the ones VB6 prints (`PrintMiniTableaux.Main`).
- **Missing messages:**
  - FRed: "None of the constraints prefers a loser, so no ranking is possible or necessary."
  - Mini-tableaux: "No such tableaux could be created…"
  - FRed duplicate/unsatisfiable warnings (`Fred.bas` ~200).
- **BCD specific edge case.** If every active faithfulness constraint is Subsetted, VB6 gets `RFCount = 0`, ranks nothing and fails. Rust (`bcd.rs` `rankable_faith.is_empty()`) ranks the leftovers.
- **BCD tie warning.** In VB6 this is only a MsgBox, shown when `mUpperTieFlag` is set (never for a tie in the final stratum). Rust writes a "Caution" paragraph into the output and includes final-stratum ties. Move it to a UI warning.
- **HowIRanked log.**
  - The message text differs.
  - Rust includes the necessity/mass-deletion reruns and FRed lines.
  - VB6 `RCD.bas` has no `Option Explicit`, so `mNumberOfConstraints` is implicitly 0 and `mFaithfulness` stays all-False (`RCD.bas:83`). VB6 therefore lists every constraint as "Markedness still unranked". Reproduce this.
- **FRed static state.** VB6's `Static CheckSet` and `mFailureFlag` are never reset per session. Not reproduced, by design (collect goldens in fresh sessions). Note it in docs.

- **Harness opt-outs** (`ilokano_(rcd|bcd|lfcd)_*` in `conformance/manifest.json`; remove when fixed):
  - [ ] Continuation lines of "Not necessary (but included to show Faithfulness violations / of a winning candidate)" are indented to the longest constraint name in VB6 (22 spaces for Ilokano) but at a fixed 14 spaces in Rust.
- **HTML class opt-outs** (`*_html` cases, `html_shading` + `html_colons`; remove when fixed):
  - [ ] VB6 puts no class on unbordered header cells; Rust writes `cl10`.
  - [ ] Mini-tableaux: VB6 uses `cl9` (no background) for unbordered violation cells where Rust uses `cl10` (white).
  - [ ] VB6 header cells read `/a/:` (trailing colon); Rust writes `/a/`.


## Acceptance Criteria

- [ ] Fixtures (6+ minimal pairs; no loser-preferrers; all pairs with 2+ W's; BCD-specific identical faith columns) match VB6 or return the mapped error
- `output/fred.rs` `format_section_fred` duplicates `FRedResult::ranking_strings`; `format_fred_output` ignores `_filename`.
