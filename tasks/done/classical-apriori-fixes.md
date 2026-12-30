---
status: done
type: bug
priority: low
depends_on: [winner-rival-model]
---

# A priori rankings: recollect LFCD golden with a priori active

## Done

- RCD keeps looping when no informative pairs remain; `apply_fred_options` passes a priori ERCs to FRed for RCD and LFCD.
- `apriori::parse_apriori` returns `AprioriRankings { table, warnings }`: header/row-label mismatch, self- and mutual domination give "no a priori" plus the VB6 MsgBox text (file names come from `AprioriFileNames::for_input(<input file name>)`: the a priori file is the input's stem + `APriori.txt`); too few lines is silent; circular chain stays `OtError::AprioriCircular`. Cells/labels are not trimmed. Warnings surface on `RCDResult` (RCD/LFCD), `FactorialTypologyResult`/`FtRunner`, `GlaResult`.
- LFCD quirks (`Main.frm:5298` swapped args): a priori labels are checked against full names; faithfulness is classified by abbreviation. LFCD now shows the A Priori section, FRed ERCs and necessity like RCD when a priori is active.
- `lfcd_apriori` conformance: `dialogs` leniency removed.

- `TinyIllustrativeFile_lfcd_apriori_active` (full-name file `*No Onset >> *Coda`, `Max(t) >> Dep(?)`; changes the strata): A Priori section, FRed and necessity match VB6 as ported.
- `TinyIllustrativeFile_lfcd_apriori_contradiction` (`Max(t) >> *Coda`, diagnostics on): fixed failure-path blank lines (`PrintPara` + `PrintLevel1Header`: two blanks before each header after the Result, Diagnostic Tableaux and their Tableaux header; also applies to "Contradiction Located", unverified by golden).

## Acceptance Criteria

- [x] LFCD a priori-active case recollected and passing
