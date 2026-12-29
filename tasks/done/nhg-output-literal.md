---
status: done
type: bug
priority: low
depends_on: []
---

# NHG: approximate tableaux

## Description

Ported VB6 `PrepareApproximateTableaux` and its `PrintTableaux.Main` call (`NoisyHarmonicGrammar.frm:3274-3480`) in `rust/src/output/nhg.rs`, using the shared printer `output/vb6_tableaux.rs` (`TableauStyle::Other`). Printed after the matchup when `NhgOptions.include_tableaux` is set (web: "Include tableaux in output"); axis mode and candidate sorting come from the shared tableau-analysis choices.

VB6 quirks reproduced:

- Strata and the winner search come from sorting weights (`LocalStratum`, `SlotFiller`); constraint labels are `abbrev (weight)`, where `Str(ThreeDecPlaces(w))` reads the formatted string back as a number (`3.000` prints `3`, `1.500` prints `1.5`).
- The "winner" is slot 0, which the file reader leaves empty with zero violations: never beaten, so the winner row is empty and every candidate is a rival, each with its generated proportion appended when positive.
- No "Tableaux" header for non-GLA algorithms; no `!` marks.

## Acceptance Criteria

- [x] Approximate tableaux printed after the matchup, behind an option
