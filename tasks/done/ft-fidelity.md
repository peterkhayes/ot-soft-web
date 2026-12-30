---
status: done
type: bug
priority: high
depends_on: [winner-rival-model]
---

# Factorial typology output fidelity

## Description

The seven FT conformance cases (TinyIllustrativeFile, ilokano, Anttila) now pass with strict whitespace and no `normalize` opt-outs. Done:

- [x] `>` marker on the first derivable candidate (compacted index 1); suppressed when `mMoreThanOneWinner`.
- [x] "(actual)" when the compacted index equals the number of candidates.
- [x] T-order rows follow candidate order.
- [x] "Candidates with duplicate violations" section, with section numbers assigned by one counter (`format_report`). The VB6 amalgamation prompt is not portable; the port always takes the "ignore" answer and prints "User elected to ignore this."
- [x] Single-winner `input --> output` paragraphs (no golden; ported from source).
- [x] No invented "No t-order implications..." / "No derivable output patterns..." text; header-only tables.
- [x] Number of grammars via `Factorial` as `Single` and `Str()` (`vb6::num::str_single`); "too large" from 35 constraints.
- [x] Grammar-line padding 36; all text tables padded like `PrintTextTable`.
- [x] "For a tabbed listing..." paragraph; the path line is normalized by the harness (see `conformance/CLAUDE.md`).
- [x] Step 1a confirmed: Rust does not install winners as candidates. The pre-filter drops permanent losers sequentially, as VB6 does.
- [x] Anttila FT goldens committed and passing. VB6 only sets `mMoreThanOneWinner` in `DeduceWinnersFromFrequencies` (RCD/BCD/LFCD), so in a fresh FT run it is False and the `>` finger and its legend always show; Rust no longer checks multiple winners here. 11 constraints prints `3.99168E+07`.
- [x] Harness opt-outs (whitespace, tabbed_listing, blank_lines) removed from all FT cases; the `tabbed_listing` leniency is gone.

## Remaining

- [x] "Include tableaux" (`mnuIncludeTableaux`) in the complete listing: `FtOptions::include_tableaux`, per-pattern "Tableaux:" via `output/vb6_tableaux.rs`; needs the complete listing, as in VB6.
- [x] FRed for FT (`chkArguerOn`): `FtOptions::include_fred/use_mib/show_details/include_mini_tableaux`; printed per pattern after the tableaux (VB6 nests it under Include tableaux).
- [x] Duplicate-violation amalgamation (`AmalgamateCandidates`): `FtOptions::duplicates` (`DuplicateHandling::Ignore` default / `Merge`).
Note: no VB6 goldens yet for the three options (see `golden-files.md`); a merged tableau also changes candidate indices, so the web builds the display from `Tableau::with_duplicates_handled`.

## Acceptance Criteria

- [x] Fixtures for each bullet match VB6 (strict whitespace), where goldens exist
- [x] FT pointing finger matches VB6 (always shown in a fresh run)
