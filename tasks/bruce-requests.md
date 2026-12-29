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

1. **VB6 seed build.** Could he build a VB6 OTSoft with a hidden ini setting for a fixed `Rnd` seed (`Rnd -1: Randomize <seed>`)? This would make GLA/NHG goldens exact without seed recovery ([seeded-rng](seeded-rng.md)).
2. **Rulings on VB6 behaviors we plan to reproduce:**
   - `Main.frm:5974`: `TrulyNeeded(OuterConstraintIndex)` is always index 0 when a priori rankings are on.
   - NHG variants C/E/F: the negative-weight check uses an unfilled `Perturbation` array.
   - RCD.bas: without `Option Explicit`, HowIRanked lists every constraint as Markedness.
   - MaxEnt iteration default comes from the shared ini value.

   Does he want these reproduced (default policy), or fixed in both versions?
3. **Stochastic OT accuracy.** Did his VB6 output show the "Caution" (zero-probability) line? (See [stochastic-ot-accuracy](stochastic-ot-accuracy.md).)
4. **Hidden or dead options.** BCD "Favor specificity" (`mnuSpecificBCD`, `Visible=0`) and the MaxEnt prior (hardcoded off): intentionally hidden, or unfinished?
5. **Source currency.** Is `source/vb6/` his current code? Some changes are recent (e.g. GLA sorting removed Dec 2025; FT step 1a commented out Feb 2026). Use `/update-source` to pull in anything newer.
6. **GLA "exact proportions".** The port now returns error `gla_exact_proportions` because a code reading says VB6 crashes there (`boersma.frm:2555` writes to an unopened `DebugFile`, runtime error 52, unless the Debug menu is on). Does exact proportions actually work for him? If it does, the reading is wrong and the error must be reverted (`Tableau::validate_gla_options` in `rust/src/gla.rs`). Can also be checked on the Windows laptop.
7. **LFCD with a priori rankings.** The Rust port ignores a priori rankings in LFCD's FRed and necessity steps, matching the only golden we have (`lfcd_apriori`), where the a priori file does not change the ranking. Need a recollected golden with an a priori ranking that changes LFCD's result (e.g. Max>>*Coda on TinyIllustrativeFile) to confirm.
8. **MaxEnt golden after real learning.** The only MaxEnt golden is TinyIllustrativeFile at 0 iterations, so the new Single-precision MaxEnt is unverified after actual learning. Need goldens at e.g. 5, 100 and 1000 iterations (TinyIllustrativeFile and Ilokano), plus the Ilokano/Anttila maxent_defaults goldens that are missing.
