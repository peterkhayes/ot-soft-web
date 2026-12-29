---
| New: NHG with include-tableaux on (axes switched and not, candidate sorting on and off) on TinyIllustrativeFile and Ilokano | Empty winner row and all candidates as rivals with appended generated proportions; `abbrev (weight)` labels via `Str(ThreeDecPlaces(w))` (assumed to print `3`, `1.5`, unverified; a thousands separator or `-0.000` also assumed) ([nhg-output-literal](done/nhg-output-literal.md)) |
status: open
type: testing
priority: high
depends_on: [automation-hardening, vb6-extra-options]
---

# Collect remaining VB6 golden files

(Merges the earlier "Collect golden files for BasicRCD_FT and Anttila" task. No BasicRCD_FT example exists.)

## Description

As of Dec 2026, `make conformance-test` runs 27 cases, skips 16 for missing goldens, and fails 1 (`anttila_rcd_defaults`; see [winner-rival-model](done/winner-rival-model.md)). No case has an explicit `skip` field any more.

Collect these with the hardened automation, in fresh OTSoft sessions:

| Case | Notes |
|---|---|
| `ilokano_maxent_defaults` | |
| `anttila_rcd_no_fred`, `anttila_rcd_mib` | Expect the "problem with the constraint set" output |
| `anttila_bcd_defaults`, `anttila_lfcd_defaults`, `anttila_lfcd_mib` | |
| `anttila_maxent_defaults` | |
| `anttila_ft_defaults`, `anttila_ft_full_listing` | 11 constraints → tests VB6's `3.99168E+07` factorial formatting |
| New: FRed edge cases for [fred-output-fidelity](fred-output-fidelity.md): (a) "Detailed arguments" on with RCD and with MIB (text, Tiny and Ilokano); (b) a failed ranking with diagnostics where a contradiction has 1, 5 and 6 minimal pairs in each direction (checks the mini-tableau text, the empty fifth slot and the crash for 6); (c) no loser-preferring constraint at all (every rival bounded by the winner); (d) Mini-Tableaux with no qualifying pair | Verbose text, `PrintMiniTableaux` spacing, the `minimal_pairs_overflow` crash and "No such tableaux" are transcribed but unverified |
| `TinyIllustrativeFile_lfcd_apriori` (recollect) | Current golden likely captured with a priori inactive ([classical-apriori-fixes](classical-apriori-fixes.md)) |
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
