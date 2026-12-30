---
status: done
type: bug
priority: medium
depends_on: []
---

# GLA: duplicate-violation candidates (report and merge)

VB6 GLA (Stochastic OT and MaxEnt) checks for same-input candidates with identical violations before learning (`boersma.frm:1381`, `HuntForDuplicateViolations` `:1731`, `AmalgamateCandidates` `:1799`). Rust GLA had no equivalent.

- The report gets a "Candidates with duplicate violations" section even when the user answers No, so default output differs too.
- Yes merges the duplicates: names joined with ` & `, frequencies summed. The merged tableau is what gets learned and reported.

Shared with factorial typology: `rust/src/duplicates.rs`, `output/duplicate_violations.rs`. Differences:

- GLA sums merged frequencies; FT keeps the first one (`MergedFrequency`).
- VB6 bug, reproduced: the merge updates `mFrequency` but not `mRivalFrequency`, so `TabbedOutput.txt` and `CollateRuns.txt` print the frequency that slot had before merging (`unmerged_frequency` in `output/gla.rs`).
- Exact proportions are validated after merging, which can make fractional frequencies whole.

Transcribed from the source; no VB6 golden yet ([golden-files](../golden-files.md)).

## Acceptance Criteria

- [x] Duplicate section printed in GLA output (both modes), same position as VB6
- [x] Merge option in `GlaOptions` and the GLA panel; default Ignore, as in FT
- [x] Affects collate runs and side files as in VB6
- [x] Unit test: merging sums frequencies
