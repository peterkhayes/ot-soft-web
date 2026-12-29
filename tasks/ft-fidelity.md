---
status: open
type: bug
priority: medium
depends_on: [winner-rival-model]
---

# Factorial typology output fidelity

## Description

The FastRCD core and pattern order match VB6. The output details don't:

- **`>` marker.** `factorial_typology.rs:625` marks original candidate 0. VB6 (`FactorialTypology.bas:849`) marks compacted index 1, the first *derivable* candidate after never-winners are filtered out.
- **"(actual)".** Rust (`:933`) uses an invented rule (`ci==last && cand[0].freq>0`). VB6 (`:1198`) prints it when the compacted index equals `mNumberOfRivals` after losers are restored, regardless of frequency.
- **T-order row order.** Rust iterates in order of first appearance in patterns (`:216`); VB6 uses candidate order. Fixture: C1,C2; form A `a1[1,0] a2[0,1]`; form B `b1[0,1] b2[1,0]`.
- **Missing text:**
  - "Candidates with duplicate violations" section and the amalgamation prompt (`:575`). This shifts section numbering, which Rust hard-codes (`lib.rs`, `format_factorial_typology_output`).
  - Single-winner `input --> output` paragraphs (`:2078`).
- **Invented text.** "No t-order implications were found." / "No derivable output patterns…". VB6 prints a header-only table.
- **Number of grammars.** VB6 `Factorial` returns a Single printed with `Str()`:
  - 11 constraints prints `3.99168E+07`
  - 21–34 constraints print E-notation
  - only 35+ prints "too large"

  Rust prints exact integers up to 20. Anttila (11 constraints) exposes this.
- **Grammar-line width.** Padding is 36 in VB6, 42 in Rust.
- **Unported options.** "Include tableaux" (`mnuIncludeTableaux`) and FRed for FT (`chkArguerOn`).
- **Step 1a.** "Install winners as candidates" was commented out in VB6 in Feb 2026 (`:136`); confirm Rust matches.

- **Harness opt-outs** (`normalize` in `conformance/manifest.json` for `*_ft_*` cases; remove each when fixed):
  - [ ] Whitespace: Rust pads the "Output #n" table columns narrower than VB6 and leaves no trailing space after `/a/:` lines.
  - [ ] `tabbed_listing`: VB6 prints "For a tabbed listing of the t-order found here, see the file" plus a path line; Rust omits both.
  - [ ] `blank_lines`: blank-line count/placement between sections differs (Rust has 1-3 extra blank lines).


## Acceptance Criteria

- [ ] Fixtures for each bullet match VB6 (strict whitespace)
- FT uses `mMoreThanOneWinner` to suppress the pointing finger; Rust FT still marks index 0 (from winner-rival-model).
