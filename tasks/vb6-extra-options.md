---
status: open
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
- Audit the rest of the UI for other non-VB6 options (e.g. GLA Gaussian prior with a global sigma, see [gla-initial-rankings-prior](gla-initial-rankings-prior.md)) and apply the same policy.

## Acceptance Criteria

- [ ] No manifest case depends on a golden that VB6 cannot produce
- [ ] Non-VB6 option values covered by unit tests
- [ ] UI labels these options as additions not present in VB6 OTSoft (short note/tooltip)
