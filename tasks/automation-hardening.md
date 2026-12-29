---
status: open
type: testing
priority: high
depends_on: []
---

# Harden the Windows VB6 automation for bulk collection

## Description

`conformance/automation/` (pywinauto) has problems that make goldens unreliable and block bulk runs:

- **Settings leak between cases.** The driver deletes `OTSoftRememberUserChoices.txt` next to the exe, but VB6 reads it from `gSafePlaceToWriteTo`, normally `c:\windows\temp` (`Main.frm:710`). Options the driver doesn't set leak between cases (candidate sorting, FT tableaux, FTSum, FRed for FT).
- **Static state.** VB6 keeps static/module state across runs: FRed `CheckSet` and `mFailureFlag`, GLA/NHG `mTotalFrequency`, stage counts, `gAPrioriRankingsTable`. **Launch a fresh OTSoft process per case.**
- **Dialogs.** The MsgBox dismisser clicks "Yes" then raises `DialogDismissedError`, so the case fails. Multi-winner RCD, duplicate-violation FT and parse-error cases can't be collected. "Click Yes to edit the file" would open an editor and hang. Add per-case dialog scripting to the manifest (`"dialogs": [{"match": "...", "button": "No", "record": true}]`) and record dialog text as part of the golden (it is VB6's error output).
- **Side files.** Only DraftOutput.txt and ResultsFor.htm are collected. Also collect FTSum, CompactSum, TOrder, Sorted.txt, HowIRanked, Stringency, MaxEnt/GLA/NHG history and tabbed files, keyed by case.
- **Stale outputs.** No mtime check, and the output dir is only cleaned per input group. Reject outputs older than the run start.
- **Algorithm coverage.** Add GLA (SOT/MaxEnt) and NHG, including FullHistory output needed for [seeded-rng](seeded-rng.md) seed recovery, and MaxEnt decimal places blank.
- **Exposing options.** Set `mnuSpecificBCD` visible via the ini, if feasible, so BCD-specific can be collected.
- Fix `automation/README.md` (see [docs-corrections](docs-corrections.md)).

## Acceptance Criteria

- [ ] Fresh process per case; settings reset at the real path
- [ ] Dialog scripting; dialog text recorded
- [ ] All side files collected
- [ ] GLA/NHG supported
