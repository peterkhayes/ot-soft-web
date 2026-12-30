---
status: open
type: bug
priority: low
depends_on: [winner-rival-model]
---

# A priori rankings: recollect LFCD golden with a priori active

## Done

- RCD keeps looping when no informative pairs remain; `apply_fred_options` passes a priori ERCs to FRed for RCD and LFCD.
- `apriori::parse_apriori` returns `AprioriRankings { table, warnings }`: header/row-label mismatch, self- and mutual domination give "no a priori" plus the VB6 MsgBox text (file names are `INPUT_FILE_PLACEHOLDER`/`APRIORI_FILE_PLACEHOLDER`, substituted by the conformance runner); too few lines is silent; circular chain stays `OtError::AprioriCircular`. Cells/labels are not trimmed. Warnings surface on `RCDResult` (RCD/LFCD), `FactorialTypologyResult`/`FtRunner`, `GlaResult`.
- LFCD quirks (`Main.frm:5298` swapped args): a priori labels are checked against full names; faithfulness is classified by abbreviation. LFCD now shows the A Priori section, FRed ERCs and necessity like RCD when a priori is active.
- `lfcd_apriori` conformance: `dialogs` leniency removed.

## Remaining

- No VB6 golden has a priori *active* in LFCD (the Tiny file uses abbreviations, so VB6 rejects it). Recollect `TinyIllustrativeFile_lfcd_apriori`-style case with a full-name-header file, then check the A Priori section, FRed and necessity output.
- NHG ignores a priori (`NoisyHarmonicGrammar.frm:1362` reads it; Rust `NhgOptions` has no a priori text).
- Failure path still differs from VB6 (pseudo-stratum for unrankable constraints); see [classical-failure-path](done/classical-failure-path.md) (done).

## Acceptance Criteria

- [ ] LFCD a priori-active case recollected and passing
