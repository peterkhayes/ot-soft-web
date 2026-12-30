---
status: open
type: bug
priority: medium
depends_on: []
---

# GLA: duplicate-violation candidates (report and merge)

VB6 GLA (Stochastic OT and MaxEnt) checks for same-input candidates with identical violations before learning (`boersma.frm:1381`, `HuntForDuplicateViolations` `:1731`, `AmalgamateCandidates` `:1799`). Rust GLA has no equivalent.

- The report gets a "Candidates with duplicate violations" section even when the user answers No, so default output differs too.
- Yes merges the duplicates: names joined with ` & `, frequencies summed. The merged tableau is what gets learned and reported.

Factorial typology already has this: `DuplicateHandling` (`options.rs`), `find_duplicate_violations` and `Tableau::amalgamated` (`factorial_typology.rs`), section text in `output/factorial_typology.rs`. Share it. The GLA check runs after `InstallWinnerAsRival`; compare candidate order and text with the FT version before reusing.

## Acceptance Criteria

- [ ] Duplicate section printed in GLA output (both modes), same position as VB6
- [ ] Merge option in `GlaOptions` and the GLA panel; default Ignore, as in FT
- [ ] Affects collate runs and side files as in VB6
- [ ] Unit test: merging sums frequencies
