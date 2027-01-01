---
status: open
type: testing
priority: medium
depends_on: []
---

# Conformance inputs from Bruce's published data

Survey (2026-12-29) of https://brucehayes.org/: homepage, subpages, 94 papers, 12 supplement zips. Paths below are relative to that URL unless absolute.

Status: nothing imported. Permission is unresolved (question 1); do not commit any of this data before Bruce answers. Checking it locally without committing is a separate task: [private-data-check](private-data-check.md). "Ranks"/"fails" come from a throwaway RCD script, not VB6 or our Rust.

## Tier 1

| Source | Files | Contents | Covers |
|---|---|---|---|
| Vowel harmony seminar, 2010 | `251VowelHarmony/HayesOTSoftFilesForVowelHarmonySystems.zip` | 19 `.xls`, 31 tableau sheets, 4-12 constraints | 24 rank, 7 fail (below) |
| Hayes 2004, Phonological Acquisition in OT | `Acquisition/{Azba,Korean,KoreanWithStarUnasp,Turkish}.xls`; 11 run histories (`.htm`) linked from `Acquisition/` | 7-9 constraints, 24-128 candidates | LFCD, BCD, specific BCD. Histories are from an old version and hand-edited HTML: use for strata, not text |
| Hayes & White 2015, Saltation | `Saltation/InputFileForLargerGrammar.txt` | 13 constraints, 17 inputs, 44 candidates; ranks in 7 strata | RCD, FRed, FT. Paper used OTSoft 2.3.3 |
| Zuraw & Hayes 2017 | `papers/SupplementalFilesZurawHayes2016.zip`, `HungarianDataFiles/Hungarian_for_OTSoft_MaxEnt_output.txt` | 233 inputs, 12 constraints | Fractional frequencies, Windows-1252 accents. MaxEnt Grammar Tool output: convert the tableaux at the top, drop the weights and predictions after them |
| Hayes 2017, Varieties of Noisy HG | `papers/SupplementalMaterialsForHayes_VarietiesOfNHG.zip` | 11 distinct small inputs; OTSoft 2.5 output folders with settings | NHG variants. Unseeded: statistical comparison only |
| Hayes & Kaplan 2023 | `papers/SupplementaryMaterials_HayesKaplan_LISquib.zip`, `OTSoftInput` sheets | 4 inputs with OTSoft 2.6 outputs, 1,000,000 test cycles | NHG, negative weights allowed and not. Statistical only |
| McPherson & Hayes 2016, Tommo So | `papers/SupplementalFilesMcPhersonAndHayes2016.zip`, `CalculationsForNHG.xls` | 21 inputs (10 variable), 11 constraints | MaxEnt, GLA, NHG. Strip the calculation columns |

Seminar sheets of interest:

- Fail: FinnishKiparskyPajusalu/NoConjunction (at stratum 1), Lango/Maxent, Manchu/Walker, Turkish/woConjoined, Warlpiri/FirstTry, Yoruba/NoConj, Yoruba/NoConjOld
- Inputs with no winner marked: Moba/Sheet1 (1), Warlpiri/McCarthyOldNewMarkedness (2)
- Variation: FinnishRingenHeinamaki (10 of 15 inputs), Shor (1)

## Tier 2

- Boersma & Hayes 2001: https://www.fon.hum.uva.nl/paul/gla/ (`Ilokano_data.txt`, `Anttila_data.txt`, `Faetar_data.txt`, `GLA_tdeletion.txt`, `Reynolds_tdeletion.txt`). Praat OTGrammar format; needs a converter.
- Hayes & Moore-Cantwell 2011, Hopkins: `GMHopkins/Tableaux.txt`. 583 lines, 8,633 candidates, up to 932 per input (VB6 arrays hold ~1000). Stress test; different column layout.
- Hayes & Moore-Cantwell MaxEnt book supplement (Aug 2026): `papers/SupplementaryMaterialsHayesMooreCantwellMaxentBookAugust%202026.zip`. Small clean inputs, some non-ASCII. Book appears unpublished.
- Course files: `201A/IndonesianStartupFile.xlsx` (one sheet ranks, one fails), `201A/HebrewStart.zip`, `201A/JapaneseGeminatesInMaxEnt.xlsx`.

Not found: a priori ranking files, IPA data, 2.7 outputs. Every import still needs fresh VB6 goldens ([golden-files](done/golden-files.md)).

## Steps

1. Get answers to questions 1-3.
2. Import the seminar, Acquisition and Saltation files first (deterministic, little conversion). VB6 can't read `.xls`: export each sheet to tab-delimited text, CRLF, Windows-1252, original cell text.
3. Add manifest cases; collect goldens; file failures as tasks.
4. Record source and credit for each imported file.

## Questions for Bruce

1. **Permission.** No terms of use were found on the datasets. May they go in this public repo, and with what credit?
2. **Co-authors.** Should Zuraw, White, McPherson, Kaplan, Moore-Cantwell or Boersma be asked too?
3. **Book data.** Usable now, or only after publication?
4. **Seminar files.** Are the failing sheets ("FirstTry", "Old", "NoConj") deliberate? Are the missing winners in Moba and Warlpiri intentional?
5. **Zuraw & Hayes 2017.** The paper cites OTSoft input files, but the zip has only scripts and outputs. Are the Tagalog, French and Hungarian originals available?
6. **Ignored last line.** Zuraw's R scripts (in the same zip) say OTSoft ignores the last line of the input, and append a line of tabs as a workaround. Known bug? Still present?
7. **Saltation.** Do the `EnforcePMap` dummy inputs replace an a priori rankings file? Does he have any real a priori files?
8. **Favor specificity.** It learned the correct grammars in the 2004 paper; why is it hidden now? (Extends "Hidden options" in [bruce-requests](bruce-requests.md).)
9. **Other inputs.** Does he have the OTSoft files for Hayes & Londe 2006 (Hungarian) and the Hopkins paper?
10. **Dead links (404).** `otsoft/otsoft.zip`, `otsoft2.3.1_.zip`, `otsoft2.3.2.zip`, `otsoft2.3.3.zip`; `GLA/RankingValuesToProbabilities.txt`; `201A/JapaneseGeminatesinMaxEntWithStats.xls`; five 1980s papers (`papers/hayes1982...` to `hayes1988...`, lowercase names). Copies?

## Acceptance Criteria

- [ ] Permission and credit settled
- [ ] Tier 1 deterministic inputs in `examples/`, with manifest cases and goldens
- [ ] Tier 2 imported or declined, with reasons
