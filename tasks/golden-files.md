---
| New: NHG with include-tableaux on (axes switched and not, candidate sorting on and off) on TinyIllustrativeFile and Ilokano | Empty winner row and all candidates as rivals with appended generated proportions; `abbrev (weight)` labels via `Str(ThreeDecPlaces(w))` (assumed to print `3`, `1.5`, unverified; a thousands separator or `-0.000` also assumed) ([nhg-output-literal](done/nhg-output-literal.md)) |
status: open
type: testing
priority: high
depends_on: [vb6-extra-options, conformance-runner-coverage]
---

# Collect remaining VB6 golden files

(Merges the earlier "Collect golden files for BasicRCD_FT and Anttila" task. No BasicRCD_FT example exists.)

## Description

As of 2026-12-30, `make conformance-test` runs 32 cases and skips 2 (Anttila FT; see [ft-fidelity](done/ft-fidelity.md)). Collect with the `vb6-goldens` GitHub Actions workflow (`conformance/automation/README.md`). Rows that check side files (Sorted.txt, HowIRanked, history) need [conformance-runner-coverage](conformance-runner-coverage.md) first. Inputs for the "New:" rows can come from [synthetic-corpus](synthetic-corpus.md).

Collect these with the hardened automation, in fresh OTSoft sessions:

| Case | Notes |
|---|---|
| `anttila_ft_defaults`, `anttila_ft_full_listing` | Collected but held back until Rust passes ([ft-fidelity](done/ft-fidelity.md)) |
| New: FT with "Include tableaux" on and FRed on/off (TinyIllustrativeFile, Ilokano; axes switched and not, candidate sorting on and off; MIB, details, mini-tableaux variants), and FT on a file with duplicate-violation candidates answering Yes (merge) in the prompt (dialog rule `button: Yes`) | Per-pattern "Tableaux:" and FRed layout and blank lines around the level-1 headers (assumed one leading blank per header, as `PrintLevel1Header`), `& `-joined merged candidate names, merge answer text; `Sorted.txt` side effect of `PrintTableaux.Main` in FT not ported ([ft-fidelity](done/ft-fidelity.md)) |
| New: FRed edge cases for [fred-output-fidelity](done/fred-output-fidelity.md): (a) "Detailed arguments" on with RCD and with MIB (text, Tiny and Ilokano); (b) a failed ranking with diagnostics where a contradiction has 1, 5 and 6 minimal pairs in each direction (checks the mini-tableau text, the empty fifth slot and the crash for 6); (c) no loser-preferring constraint at all (every rival bounded by the winner); (d) Mini-Tableaux with no qualifying pair | Verbose text, `PrintMiniTableaux` spacing, the `minimal_pairs_overflow` crash and "No such tableaux" are transcribed but unverified |
| `TinyIllustrativeFile_lfcd_apriori` | Recollected: identical. VB6 rejects this a priori file for LFCD (see [classical-apriori-fixes](classical-apriori-fixes.md)) |
| New: LFCD with an a priori file that changes the ranking (e.g. Max>>*Coda on TinyIllustrativeFile) | Decides whether LFCD should use a priori in FRed/necessity ([classical-apriori-fixes](classical-apriori-fixes.md)) |
| New: classical failure path. 3-way cycle C1>>C2>>C3>>C1 over three forms plus an always-satisfied C0; RCD, BCD, LFCD with "Diagnostics if Ranking Fails" on and off. Also a subset-problem input (Anttila) with a priori rankings on | Failure Result text, diagnostic tableaux layout and blank lines, empty BCD diagnostics, whether the A Priori section prints after `SkipHooeyPoint` ([classical-failure-path](done/classical-failure-path.md)) |
| New: MaxEnt after learning, e.g. 5/100/1000 iterations on TinyIllustrativeFile and Ilokano | Only golden is 0 iterations; Single-precision emulation unverified ([maxent-fidelity](maxent-fidelity.md)) |
| New: Sorted.txt ("Save as .txt sorted by rank" on, candidate sorting on and off) for TinyIllustrativeFile and Anttila (multiple positive frequencies, rival frequencies unmoved) | Byte layout, `" 1 "` number padding, frequencies left in original rival slots, tie order of the exchange sort ([sorted-input-fidelity](done/sorted-input-fidelity.md)); conformance runner needs a Sorted.txt comparison |
| Check: GLA with "exact proportions" on, whole-number frequencies, Debug menu off | Code reading says VB6 crashes (`boersma.frm:2555`, error 52); port returns `gla_exact_proportions`. If VB6 runs fine, revert `Tableau::validate_gla_options` in `rust/src/gla.rs` |
| New: GLA SOT with include-tableaux on and "where needed" axes, and a short-label file | `PrintTableaux.PickAxes` flags only the first qualifying form and the label total is never reset; with total <= 75 VB6 may index an unallocated array. Port prints normal tableaux ([gla-output-literal](done/gla-output-literal.md)) |
| New: RCD, BCD and LFCD "Show how ranking was done" files (HowIRanked*.txt) on Tiny, plus a BCD run with a final-stratum tie and one with a non-final tie, and an HTML FRed run with Detailed arguments | HowIRanked text (RCD transcribed, BCD/LFCD only partly), the MsgBox tie rule, verbose HTML ERC table |
| New: GLA run with history, full history, CollateRuns on | Exact `Print` text of Doubles/Singles (exponent forms, sign slot, trailing tabs) in `output/gla.rs` and `gla.rs` history helpers |

Dropped (not collectable, per [vb6-extra-options](done/vb6-extra-options.md)): the `*_maxent_prior`, `*_maxent_sigma10`, `ilokano_bcd_specific` and `anttila_bcd_specific` cases.

## Acceptance Criteria

- [ ] All listed goldens collected
- [ ] `REQUIRE_GOLDEN=1 make conformance-test` reports no missing files

## Side files (runner compares them; see `conformance/CLAUDE.md`)

- [ ] MaxEnt `*HistoryOfWeights.txt` (deterministic): add an exporter mapping in `side_file_output` and a case (`smoke_maxent_decimals_blank` already collects it).
- [ ] Sorted.txt after a *failed* ranking with diagnostic tableaux on (`Main.frm:7091` overwrites the file; not ported, see `output/sorted_input.rs`). Collect a failing case to confirm, then port.
- [ ] Side files for BCD/LFCD (HowIRanked headers differ per algorithm) and for an a priori case.
