---
status: done
type: testing
priority: high
depends_on: []
---

# Handle options that exist in the web app but are unreachable in VB6

## Description

Policy (decided Dec 2026): options that are unreachable in VB6 2.7 but fit the program's goals are **kept**. Their default is the VB6 value; conformance cases only use the VB6 value; other values are covered by Rust unit tests. Options that are more dramatic departures are removed.

Known cases:

- **MaxEnt Gaussian prior.** `MyMaxEnt.frm:556` hardcodes `mUsingPriorTerm = False`; there is no UI for it. Keep (default off). Remove the 6 manifest cases (`*_maxent_prior`, `*_maxent_sigma10` for Tiny, Ilokano, Anttila) whose goldens can never be collected; cover them with unit tests instead.
- **BCD "Favor specificity".** `mnuSpecificBCD` has `Visible=0` in VB6. Keep (default off). `conformance/golden/IlokanoHiatusResolution/bcd_specific.txt` was replaced with Rust output in commit c6cdf85, so it is a self-snapshot, not a VB6 golden. Move it out of `conformance/golden/` into a Rust snapshot test and remove the manifest case. (The `mnuSpecificBCD` menu can be made visible via the VB6 ini file; if collected that way it can come back as a real golden.)
- Audit the rest of the UI for other non-VB6 options (e.g. GLA Gaussian prior with a global sigma, see [gla-initial-rankings-prior](../gla-initial-rankings-prior.md)) and apply the same policy.

## Acceptance Criteria

- [x] No manifest case depends on a golden that VB6 cannot produce
- [x] Non-VB6 option values covered by unit tests
- [x] UI labels these options as additions not present in VB6 OTSoft (short note/tooltip)

## Findings

- Removed 8 manifest cases (6 MaxEnt prior/sigma10, `ilokano_bcd_specific`, `anttila_bcd_specific`) and `golden/IlokanoHiatusResolution/bcd_specific.txt`. Coverage: `bcd.rs::test_ilokano_bcd_specific_subsets` (strata) and `maxent.rs::test_maxent_gaussian_prior_shrinks_weights` (sigma^2 1 and 10 vs. no prior).
- Defaults match VB6: `MaxEntOptions::default()` has `use_prior: false`; the RCD panel defaults to algorithm `rcd` (BCD specific is only selectable).
- UI: "(not in OTSoft 2.7)" suffix/tooltip (`NOT_IN_VB6_*` in `web/src/constants.ts`) on the MaxEnt prior checkbox and the "BCD (Specific)" option.
- Follow-up: `TinyIllustrativeFile_bcd_specific` remains in the manifest, but its golden is byte-identical to `bcd_defaults.txt` (collected with the hidden menu item, i.e. plain BCD). It passes only because specificity does not change Tiny's result; consider removing it.
- Follow-up: GLA "Gaussian prior (L2 regularization)" with one global sigma (`GlaFrameworkOptions.tsx`) is not in VB6, which reads per-constraint mu/sigma from a file. Tracked by [gla-initial-rankings-prior](../gla-initial-rankings-prior.md); not labeled yet.
