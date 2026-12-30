---
status: open
type: testing
priority: medium
depends_on: []
---

# Questions and data requests for Bruce

## Data

Real research datasets, especially ones with:

- variation and frequency data
- fractional frequencies or proportions
- non-ASCII / IPA characters, ideally in their original Windows-1252 files
- large constraint sets (15+)
- known ranking failures
- a priori ranking files

Include the settings he used and VB6's output files, where available.

## Questions

1. **Released exe vs source.** The shipped `OTSoft2.7.exe` does not match the source we have ([gla-binary-source-mismatch](gla-binary-source-mismatch.md)): its Stochastic OT update moves constraints that don't distinguish the two candidates, it re-applies a priori rankings after every trial, and its FullHistory lacks the change columns. All three match the block commented out at `boersma.frm:2845-2890`, so the exe looks older than the source. Is that right, is the source's update the one he intends, and can he send an exe built from it?
2. **Rulings on VB6 behaviors we plan to reproduce:**
   - `Main.frm:5974`: `TrulyNeeded(OuterConstraintIndex)` is always index 0 when a priori rankings are on.
   - NHG variants C/E/F: the negative-weight check uses an unfilled `Perturbation` array.
   - RCD.bas: without `Option Explicit`, HowIRanked lists every constraint as Markedness.
   - MaxEnt iteration default comes from the shared ini value.
   - `Main.frm:5298`: LFCD is called with `mAbbrev(), mConstraintName()` swapped. Inside LFCD this means a priori file headers must be full names (abbreviation headers, which RCD/FT require, trigger the "Sorry, I can't do a priori rankings" dialog and LFCD runs without a priori), faithfulness is classified by abbreviation, and HowIRanked prints full names.

   - `RecursiveConstraintDemotion.bas:77`: when the a priori file is rejected, RCD stops with "Program error 72078" (undeclared `mnuConstrain...`); LFCD, BCD and FT go on without it.
   - `Fred.bas` `NovelSendOnERCs`: `Static CheckSet` is never cleared, so in a factorial typology with ranking arguments, later grammars can lack arguments, or crash with error 9 (TinyIllustrativeFile, details off).
   - `boersma.frm:1267`: tests a menu heading that is never checked, so GLA reports never print the a priori rankings.
   - `PrintTableaux.bas:762`: in HTML tableaux a fatal count of 10 or more prints as `!` alone.

   Does he want these reproduced (default policy), or fixed in both versions?
3. **Stochastic OT accuracy.** Did his VB6 output show the "Caution" (zero-probability) line? (See [stochastic-ot-accuracy](stochastic-ot-accuracy.md).)
4. **Hidden or dead options.** BCD "Favor specificity" (`mnuSpecificBCD`, `Visible=0`) and the MaxEnt prior (hardcoded off): intentionally hidden, or unfinished?
5. **Source currency.** Is `source/vb6/` his current code? Some changes are recent (e.g. GLA sorting removed Dec 2025; FT step 1a commented out Feb 2026). Use `/update-source` to pull in anything newer.
