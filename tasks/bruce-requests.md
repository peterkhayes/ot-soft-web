---
status: open
type: testing
priority: medium
depends_on: []
---

# Questions and data requests for Bruce

## Code version

My .exe and source code versions are out of date. Can I have the latest stable version, with matching exe?

Current .exe looks older than the current source (details: [gla-binary-source-mismatch](gla-binary-source-mismatch.md)).

## Data

### Existing papers

Can we use the datasets from papers as found on your website? If so, are you all right committing them to the repo? How do you want to handle attribution or similar?

### Other data

Any other sources you're aware of?

## Possible bugs in the code

### General questions

- What's the best way to alert you to possible bugs?
- How should we think about conformance between Web and VB6, if VB6 has a bug? My default is to reproduce the bug.

### List

Each item gives what a user sees, then where it comes from. We reproduce all of these in the web version for now.

- **Constraint necessity ignores a priori rankings' results.** With "Constrain algorithms by a priori rankings" on, the check for which constraints are necessary records each result under constraint 0 instead of the constraint being tested (`Main.frm:5974`: `TrulyNeeded(OuterConstraintIndex)` should be `TrulyNeeded(ConstraintUnderAssessment)`; `OuterConstraintIndex` is never set in that loop). So nearly every constraint is reported "Not necessary", and the "removed en masse" check then always fails.
- **LFCD gets constraint names and abbreviations swapped.** `Main.frm:5298` passes `mAbbrev(), mConstraintName()` in the wrong order. Inside LFCD this means:
  - a priori rankings files must use full constraint names as headers. Abbreviation headers, which RCD and FT require, bring up "Sorry, I can't do a priori rankings", and LFCD runs without them.
  - faithfulness constraints are detected from the abbreviation, not the name. E.g. a constraint abbreviated `Id (asp)` is not recognized as faithfulness (no `Id(` prefix), so LFCD gives plain RCD's grammar.
  - HowIRanked prints full names where abbreviations are expected.
- **RCD crashes on a rejected a priori file.** If the a priori rankings file can't be read, `RecursiveConstraintDemotion.bas:77` tries to uncheck `mnuConstrainAlgorithmsByAPrioriRankings` without the `Form1.` prefix, so RCD stops with "Program error 72078". LFCD, BCD and FT just carry on without the a priori rankings.
- **RCD's HowIRanked calls every constraint Markedness.** The faithfulness loop in `RecursiveConstraintDemotion.bas` runs to `mNumberOfConstraints`, which is never set in that module (no `Option Explicit`, so it is a fresh variable equal to 0). The loop never runs.
- **Factorial typology can lose ranking arguments.** In `Fred.bas` `NovelSendOnERCs`, `Static CheckSet` remembers which ERC sets have been checked and is never cleared. In a factorial typology with ranking arguments, a set checked for one grammar is skipped for later ones, so later grammars can be missing arguments or crash with error 9. Reproducible with TinyIllustrativeFile, with details off.
- **GLA never prints a priori rankings.** `boersma.frm:1267` checks `mnuAPrioriRankings.Checked`, but that is a menu heading that is never checked; the option itself is a submenu item. So GLA reports never include the a priori rankings.
- **NHG variants E and F: the below-zero count ignores noise.** These variants add noise per cell, after multiplying. The check for weights pushed below zero (`NoisyHarmonicGrammar.frm:2553`, `w + Perturbation(c)/v < 0`) reads the `Perturbation` array, which only variants C and D fill; here it is all zeros. So it counts weights that were already negative, not ones the noise pushed below zero.
- **MaxEnt shares its iteration count with GLA and NHG.** MaxEnt's "iterations" box is loaded from and saved to `gNumberOfDataPresentations`, the same ini value as GLA/NHG's number of learning trials (`MyMaxEnt.frm:244`, `:549`). So MaxEnt's default is whatever GLA or NHG last used, and running MaxEnt changes their default.
- **HTML tableaux lose fatal counts of 10 or more.** For a fatal violation count with two or more digits, `PrintTableaux.bas:762` prints the number and `!` to the text file, but only `!` to the HTML file.

## Hidden options

Two options are in the VB6 code but can't be turned on from the UI. The web version currently offers both, marked "not in VB6". Should we keep them, or hide them as VB6 does?

- **BCD "Favor specificity"** (`mnuSpecificBCD`): the menu item works but is set invisible. It learned the correct grammars in your 2004 paper; why is it hidden?
- **MaxEnt prior**: switched off in code, with the comment "Turned off, with no interface access. I would like to retry it." (`MyMaxEnt.frm:551`). Is it ready to use?

## UI

Are you interested in a specific UI? I could make it resemble VB6 relatively easily.

## Next steps

Do you think your collaborators on OT-Soft want to sign off in any way? Discomfort with AI usage?
