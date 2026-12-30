---
status: open
type: testing
priority: high
depends_on: []
---

# Compare more of VB6's output in the Rust conformance runner

## Description

`rust/tests/conformance.rs` compares only each case's main output (`golden_file`). The automation now also collects (see `conformance/automation/README.md`):

- **Side files** (`side_files` → `<golden dir>/<case id>/<file>`): Sorted.txt, HowIRanked, FTSum, CompactSum, TOrder, Stringency, GLA/NHG/MaxEnt history files.
- **Dialogs** (`<golden dir>/<case id>/dialogs.txt`): VB6 MsgBox text and the button answered. This is VB6's error/warning output, e.g. "can't deal with multiple winners" (Anttila classical cases) and "can't do a priori rankings" (`TinyIllustrativeFile_lfcd_apriori`).

## Plan

1. For each `side_files` glob, compare the collected file with the matching Rust output (map VB6 file names to Rust exporters; fail if a golden has no Rust counterpart rather than silently skipping). Same normalizations as the main output.
2. **Done.** Compare `dialogs.txt` with the warnings/errors Rust reports for the case, in order (exact text, after a documented normalization for MsgBox line wrapping if needed). Decide where Rust exposes these (the run's warnings list).
3. Add `gla`/`nhg` dispatch once [seeded-rng](seeded-rng.md) makes their output reproducible; until then keep them in a separate manifest.
4. Then add side-file cases to `manifest.json` (Sorted.txt, HowIRanked, FTSum) and collect them with the `vb6-goldens` workflow.

## Acceptance Criteria

- [ ] Side-file goldens are compared
- [x] `dialogs.txt` compared with `warnings()` (RCD/BCD/LFCD multiple-winner caution and BCD tie caution on `RCDResult`, FT duplicate prompt on `FactorialTypologyResult`); Anttila dialogs pass, `lfcd_apriori` tracked via the `dialogs` leniency
- [ ] At least one Sorted.txt, HowIRanked and FTSum case collected and passing
