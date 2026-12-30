---
status: open
type: bug
priority: medium
depends_on: [parser-values]
---

# Port VB6 input-file layout and encoding rules literally

## Description

The Rust parser is a typed rewrite. VB6 parses with `Chomp`/`Residue`/`Val` (`Main.frm` file-reading routines). Divergences:

- [x] **Blank constraint names.** Rust filters blank header cells (`tableau.rs`) but reads violations by position (`tableau.rs:261`), so the header `\t\t\tA\t\tC` gives C the blank column's values. VB6 keeps an empty-named constraint. Two trailing header tabs also add an empty constraint in VB6 (`Residue` drops only one).
- [x] **Abbreviation row.** VB6 errors only when there are *more* abbreviations than names, and fills missing ones from the names (`Main.frm:221`, `:312`). Rust errors on any mismatch (and `test_parse_mismatched_headers` enforces this).
- [x] **Skipped rows.** (done; an input-only line not followed by candidates is `form_without_candidates`: VB6 continues with stale array contents) Rust skips rows with fewer than 3 cells or an empty candidate (`tableau.rs:222/231`). VB6 adds the rival anyway. An input-only line followed by candidates attaches those candidates to the *previous* input in Rust.
- [x] **Extra violation columns.** VB6 errors ("more columns of constraint violations than … constraints", `Main.frm:266`); Rust ignores them.
- [x] **Whitespace lines.** VB6 `VacuousLine` treats a line as blank only if every char is below code 32. A line of spaces is a data row.
- [x] **Trimming.** VB6 does not trim inputs, names or abbreviations. `" Max"` is not faithfulness in VB6 but is in Rust (`is_faithfulness`).
- **`is_faithfulness`** slices `&lower[..3]` by bytes and panics on multibyte names.
- [x] **Encoding / line endings.** (done: `vb6/text.rs`. A lone LF is deliberately also accepted as a line end: unverified in VB6, probably not a terminator there, but it only affects files VB6 could not read.)
  - VB6 files are Windows-1252, but the web app (`File.text()`) and harness (`read_to_string`) assume UTF-8.
  - `.lines()` does not split on a lone CR (VB6 `Line Input` does).
  - VB6 likely does *not* split on a bare LF.

  Accept bytes in Rust and decode (UTF-8 with BOM if valid, else Windows-1252).
- **A priori file.** Any non-empty cell (including `"0"`) means domination (`APrioriRankings.bas:254`). On a priori errors VB6 shows a MsgBox and proceeds without a priori rankings; Rust errors.
- [x] **Column widths.** Byte `.len()` is used for padding throughout, which misaligns non-ASCII names. Use char counts (VB6 `Len` on ANSI = chars).

## Acceptance Criteria

- [ ] Each bullet reproduced, with a fixture in the synthetic corpus ([synthetic-corpus](synthetic-corpus.md)) (unit tests in `tableau.rs` cover the parser bullets; no corpus yet)
- [x] Web upload passes bytes (`decode_input_bytes` wasm export); Windows-1252 files round-trip accents (`test_parse_windows_1252_ipa_and_accents`)
- [x] `second_row_is_violations` uses `vb6::num::is_an_integer`.
- [ ] Remaining here: the a priori file and `is_faithfulness` bullets (handled by other tasks/agents).
