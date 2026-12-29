---
status: open
type: bug
priority: low
depends_on: [vb6-exchange-sort]
---

# NHG: approximate tableaux

## Description

Everything else in `output/nhg.rs` now follows VB6 `PrintNHGResults` / `NHGTestGrammar` / `PrintFinalDetails` (draft file only), and the TabbedOutput and MostRecentWeights files are produced. Initial-weight modes, warnings, and the 201-trial history cadence are done.

Left: `PrepareApproximateTableaux`, printed after the matchup when the user ticks "include tableaux" (no NHG option exists yet; default of VB6's `IncludeTableauxInGLAOutput` is the remembered choice). It needs the shared `PrintTableaux.Main` text printer (normal and reversed axes, `mnuSortCandidatesByHarmony`, stratum separators), is ported in `output/vb6_tableaux.rs` (use `TableauStyle::Other`, `approximate_form`, `pseudostrata`; see `output/gla.rs` `format_approximate_tableaux`). NHG still needs the include-tableaux option, its weights-based labels, and the call.

VB6 quirks to reproduce when porting:

- Strata come from sorting weights (`LocalStratum`), constraint labels are `abbrev (weight)`.
- The "winner" is slot 0, which the file reader leaves empty with zero violations: it is never beaten, so VB6 prints an empty winner row and lists every candidate as a rival, each with its generated proportion appended when positive.
- `PrintTableaux` prints no "Tableaux" header for non-GLA algorithms.

## Acceptance Criteria

- [ ] Approximate tableaux printed after the matchup, behind an option
