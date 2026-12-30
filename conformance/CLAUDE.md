# Conformance Tests

Conformance tests compare Rust algorithm output against golden files collected from VB6 OTSoft on Windows. Use `/conformance` to run, collect, add, or manage test cases.

## Key Files

| File | Purpose |
|------|---------|
| `manifest.json` | Test case definitions (source of truth) |
| `golden/` | Golden output files collected from VB6 OTSoft |
| `automation/` | Python scripts + HTTP server for automated VB6 collection (see `automation/README.md`) |
| `rust/tests/conformance.rs` | Rust test runner that compares against golden files |

## manifest.json Schema

Each test case has:

- **id**: Unique identifier (e.g. `TinyIllustrativeFile_rcd_defaults`)
- **description**: Human-readable description
- **skip** (optional): Reason string — skips the case with a logged message
- **normalize** (optional): List of documented leniencies relaxing strict comparison (see below). Requires **normalize_reason** (string describing the actual divergence); the runner fails the case without it. When adding one, also record the divergence as a checklist item in the relevant `tasks/*.md`.
- **ignore_sections** (optional): List of section header substrings to strip before comparison. Sections matching `N. <header containing substring>` through the next numbered section are removed from both expected and actual output. Use for known VB6 bugs where we intentionally diverge.
- **input_file**: Path to input file relative to repo root
- **apriori_file**: Path to a priori rankings file, or `null`
- **algorithm**: One of `rcd`, `bcd`, `lfcd`, `maxent`, `factorial_typology`, plus automation-only `gla`, `nhg` (the Rust runner does not support these yet: keep them out of `manifest.json`; use a separate manifest, e.g. `automation/smoke_manifest.json`)
- **format**: `"text"` (default) or `"html"` — determines comparison strategy
- **params**: Algorithm-specific parameters (varies by algorithm)
- **golden_file**: Path to expected output, relative to repo root
- Automation-only (ignored by the Rust runner; details in `automation/README.md`):
  - **dialogs**: scripted answers `{match, button, record}` for VB6 MsgBoxes
  - **side_files**: globs of extra VB6 output files to collect into `<golden dir>/<case id>/`
  - **settings**: raw VB6 settings-file key to value overrides
  - **timeout**: seconds to wait for the VB6 run

### Algorithm params

- **rcd/bcd/lfcd**: `include_fred`, `use_mib`, `show_details`, `include_mini_tableaux` (booleans); bcd also has `specific`
- **maxent**: `iterations`, `weight_min`, `weight_max`, `use_prior`, `sigma_squared`, `decimal_places`
- **factorial_typology**: `include_full_listing`

## Comparison Strategies

Comparison is **strict by default**. Always normalized: CRLF to LF (a lone CR is kept, so it shows as a diff), date lines (only in the exact VB6 format `M-DD-YYYY, h:mm a.m.`), `OTSoft <version>` lines, `Learning time:` values, the machine-specific path line VB6 prints after "For a tabbed listing..." (FT; replaced by `<OUTPUT PATH>` in both outputs), and HowIRanked's `Input file:  <path>` line plus the blank line after it (dropped; the library has no path). Goldens are decoded as UTF-8, else Windows-1252 (so VB6's `0xA6` is `¦`). Strict text cases (and side files) also compare bytes: Rust output encoded as Windows-1252 (`encode_output`) must equal the golden bytes, CRLF to LF only. Failures print a unified-style diff (`-` golden, `+` Rust) of all differing lines, capped at 60 per case.

- **Text**: exact line comparison after `ignore_sections` stripping.
- **HTML**: the page becomes text lines and table rows in document order (`html_lines`), compared as one list, so changed, missing and moved text all show.
  - Rows: splits on `</table>` and extracts rows/cells by `<tr>` and `<td`/`<th` openings (handles VB6's missing `</td>`). Each cell is (text with tags stripped, whitespace collapsed; class `cl4`/`cl8`/`cl9`/`cl10`/none). One diff line per row. No table filtering or sorting.
  - Text: everything outside cells, plus the `[title]`. Block tags and `<br>` break lines, other tags vanish (heading markup is not compared), entities are decoded, whitespace collapses. Empty lines are dropped (vertical spacing only). Dates and versions are normalized as in text files.

### `normalize` leniencies

| Name | Effect |
|------|--------|
| `whitespace` | Text: tabs to spaces, collapse space runs, trim trailing space |
| `blank_lines` | Text: drop all blank lines |
| `floats` | Text: round floats with 5+ decimals to 4 |
| `broken_bar` | Text: U+FFFD to `¦` (rarely needed now that goldens decode as Windows-1252) |
| `html_shading` | HTML: compare only border (`cl4`/`cl8`) vs none (`cl9`/`cl10`/absent) |
| `html_colons` | HTML: ignore trailing colons in cell text |
| `dialogs` | Skip the dialogs comparison (below) |

Use the narrowest set that passes.

### Side files

Every file in `<golden dir>/<case id>/` except `dialogs.txt` is compared (text strategy, same normalization) with the Rust exporter for its name, chosen in `side_file_output` (`rust/tests/conformance.rs`): `<stem>Sorted.txt`, `HowIRanked<stem>.txt` (`get_log()` after the run), `StringencyRelationsAmongContraintsFor<stem>.txt`, `<stem>FTSum.txt`, `<stem>CompactSum.txt`, `<stem>TOrder.txt`, `<stem>HistoryOfWeights.txt` and `<stem>HistoryOfOutputProbabilities.txt` (MaxEnt). A name with no exporter fails the case. Collect with the case's `side_files` globs.

### Dialogs

Every case also compares `<golden dir>/<case id>/dialogs.txt` (VB6 MsgBox texts; absent = none) with the Rust run's `warnings()` (`run_rcd`/`run_bcd`/`run_lfcd`/`run_maxent`/`run_factorial_typology`), exactly and in order. A VB6 question (Yes/No) is ported as a warning plus the answer the manifest's `dialogs` rule gives.

## Environment

- `REQUIRE_GOLDEN=1`: a missing golden file fails the case instead of skipping it. Works as `make conformance-test REQUIRE_GOLDEN=1`. Currently fails for cases whose goldens are not yet collected (see `tasks/golden-files.md`).
