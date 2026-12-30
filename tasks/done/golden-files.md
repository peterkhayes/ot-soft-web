---
status: done
type: testing
priority: high
depends_on: []
---

# Collect remaining VB6 golden files

(Merges the earlier "Collect golden files for BasicRCD_FT and Anttila" task. No BasicRCD_FT example exists.)

## Outcome (Dec 2026)

- GLA exact proportions: VB6 crashes as read (error 52).
- GLA "where needed" with labels of 75 characters or less: VB6 always crashes (error 9); Rust prints normal tableaux.
- NHG and GLA tableaux depend on the seed, so they are tested on synthetic inputs whose result never varies, not on Tiny and Ilokano.
- Anttila with a sorted file: VB6 writes none, because the subset problem ends the report first.

## Description

As of 2026-12-30, `make conformance-test` runs 49 cases and skips none. Collect with the `vb6-goldens` GitHub Actions workflow (`conformance/automation/README.md`). Inputs for the "New:" rows can come from [synthetic-corpus](synthetic-corpus.md).

Collect these with the hardened automation, in fresh OTSoft sessions:

| Case | Notes |
|---|---|
| New: NHG with include-tableaux on (axes switched and not, candidate sorting on and off) on TinyIllustrativeFile and Ilokano | Empty winner row and all candidates as rivals with appended generated proportions; `abbrev (weight)` labels via `Str(ThreeDecPlaces(w))` (assumed to print `3`, `1.5`, unverified; a thousands separator or `-0.000` also assumed) ([nhg-output-literal](nhg-output-literal.md)) |
| New: FT with "Include tableaux" on and FRed on/off (TinyIllustrativeFile, Ilokano; axes switched and not, candidate sorting on and off; MIB, details, mini-tableaux variants), and FT on a file with duplicate-violation candidates answering Yes (merge) in the prompt (dialog rule `button: Yes`) | Per-pattern "Tableaux:" and FRed layout and blank lines around the level-1 headers (assumed one leading blank per header, as `PrintLevel1Header`), `& `-joined merged candidate names, merge answer text; `Sorted.txt` side effect of `PrintTableaux.Main` in FT not ported ([ft-fidelity](ft-fidelity.md)) |
| New: FRed edge cases for [fred-output-fidelity](fred-output-fidelity.md): (a) "Detailed arguments" on with RCD and with MIB (text, Tiny and Ilokano); (b) a failed ranking with diagnostics where a contradiction has 1, 5 and 6 minimal pairs in each direction (checks the mini-tableau text, the empty fifth slot and the crash for 6); (c) no loser-preferring constraint at all (every rival bounded by the winner); (d) Mini-Tableaux with no qualifying pair | Verbose text, `PrintMiniTableaux` spacing, the `minimal_pairs_overflow` crash and "No such tableaux" are transcribed but unverified |
| New: classical failure path. 3-way cycle C1>>C2>>C3>>C1 over three forms plus an always-satisfied C0; RCD, BCD, LFCD with "Diagnostics if Ranking Fails" on and off. Also a subset-problem input (Anttila) with a priori rankings on | Failure Result text, diagnostic tableaux layout and blank lines, empty BCD diagnostics, whether the A Priori section prints after `SkipHooeyPoint` ([classical-failure-path](classical-failure-path.md)) |
| New: Sorted.txt ("Save as .txt sorted by rank" on, candidate sorting on and off) for TinyIllustrativeFile and Anttila (multiple positive frequencies, rival frequencies unmoved) | Byte layout, `" 1 "` number padding, frequencies left in original rival slots, tie order of the exchange sort ([sorted-input-fidelity](sorted-input-fidelity.md)); conformance runner needs a Sorted.txt comparison |
| Check: GLA with "exact proportions" on, whole-number frequencies, Debug menu off | Code reading says VB6 crashes (`boersma.frm:2555`, error 52); port returns `gla_exact_proportions`. If VB6 runs fine, revert `Tableau::validate_gla_options` in `rust/src/gla.rs` |
| New: GLA SOT with include-tableaux on and "where needed" axes, and a short-label file | `PrintTableaux.PickAxes` flags only the first qualifying form and the label total is never reset; with total <= 75 VB6 may index an unallocated array. Port prints normal tableaux ([gla-output-literal](gla-output-literal.md)) |
| New: RCD, BCD and LFCD "Show how ranking was done" files (HowIRanked*.txt) on Tiny, plus a BCD run with a final-stratum tie and one with a non-final tie, and an HTML FRed run with Detailed arguments | HowIRanked text (RCD transcribed, BCD/LFCD only partly), the MsgBox tie rule, verbose HTML ERC table |
| New: GLA run with history, full history, CollateRuns on | Exact `Print` text of Doubles/Singles (exponent forms, sign slot, trailing tabs) in `output/gla.rs` and `gla.rs` history helpers |
| New: GLA (Stochastic OT and MaxEnt) on a file with duplicate-violation candidates, answering No and Yes, with a candidate after the merged pair; check TabbedOutput.txt, and CollateRuns.txt for a multiple run | Section position, summed frequencies in the matchup, unmerged frequencies in the side files ([gla-duplicate-candidates](gla-duplicate-candidates.md)) |
| New: HTML output for a priori rankings, the cautionary note, ranking failure with diagnostics, constraint-set problems, and FRed with Detailed arguments | Text outside tables is compared now ([harness-html-text](harness-html-text.md)), but the 4 HTML goldens cover only successful runs without a priori rankings |

Dropped (not collectable, per [vb6-extra-options](vb6-extra-options.md)): the `*_maxent_prior`, `*_maxent_sigma10`, `ilokano_bcd_specific` and `anttila_bcd_specific` cases.

## Acceptance Criteria

- [x] All listed goldens collected, except GLA history files and CollateRuns ([gla-side-file-goldens](../gla-side-file-goldens.md))
- [x] `REQUIRE_GOLDEN=1 make conformance-test` reports no missing files

## Side files (runner compares them; see `conformance/CLAUDE.md`)

- [x] MaxEnt `*HistoryOfWeights.txt` and `*HistoryOfOutputProbabilities.txt` (the `*_maxent_<n>iter` cases).
- [x] Sorted.txt after a *failed* ranking with diagnostic tableaux on (`Main.frm:7091` overwrites the file): confirmed and ported.
- [x] Side files for BCD/LFCD (HowIRanked headers differ per algorithm) and for an a priori case.

Collected Dec 2026 (all pass): LFCD with a full-name a priori file, active and contradicted ([classical-apriori-fixes](classical-apriori-fixes.md)); MaxEnt after 1/5/100/1000 iterations and a denormal case ([maxent-fidelity](maxent-fidelity.md)).
