---
status: open
type: bug
priority: high
depends_on: [winner-rival-model]
---

# Factorial typology output fidelity

## Description

The five FT conformance cases (TinyIllustrativeFile, ilokano) now pass with strict whitespace and no `normalize` opt-outs. Done:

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
- [x] Harness opt-outs (whitespace, tabbed_listing, blank_lines) removed from all FT cases; the `tabbed_listing` leniency is gone.

## Remaining

- [ ] Unported option: "Include tableaux" (`mnuIncludeTableaux`) in the complete listing.
- [ ] Unported option: FRed for FT (`chkArguerOn`).
- [ ] Duplicate-violation amalgamation (`AmalgamateCandidates`), which needs a UI choice (merge / ignore).
- [ ] Anttila FT: collected by CI (`gh workflow run vb6-goldens.yml -f filter=anttila_ft`; duplicate-violation prompt answered "No" via the manifest) but **not committed**: Rust fails both. VB6 prints `>` on the winner columns of the derivable-patterns table for multi-winner Anttila (Rust suppresses it), and Rust has one line fewer. Fix, then collect and commit the goldens. Also check E-notation (`3.99168E+07`) for 11 constraints.

## Acceptance Criteria

- [x] Fixtures for each bullet match VB6 (strict whitespace), where goldens exist
- [x] FT uses `mMoreThanOneWinner` to suppress the pointing finger
