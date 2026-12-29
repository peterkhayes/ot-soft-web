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
- **ignore_sections** (optional): List of section header substrings to strip before comparison. Sections matching `N. <header containing substring>` through the next numbered section are removed from both expected and actual output. Use for known VB6 bugs where we intentionally diverge.
- **input_file**: Path to input file relative to repo root
- **apriori_file**: Path to a priori rankings file, or `null`
- **algorithm**: One of `rcd`, `bcd`, `lfcd`, `maxent`, `factorial_typology`
- **format**: `"text"` (default) or `"html"` — determines comparison strategy
- **params**: Algorithm-specific parameters (varies by algorithm)
- **golden_file**: Path to expected output, relative to repo root

### Algorithm params

- **rcd/bcd/lfcd**: `include_fred`, `use_mib`, `show_details`, `include_mini_tableaux` (booleans); bcd also has `specific`
- **maxent**: `iterations`, `weight_min`, `weight_max`, `use_prior`, `sigma_squared`
- **factorial_typology**: `include_full_listing`

## Comparison Strategies

- **Text**: Normalizes, then compares exactly (after optional `ignore_sections` stripping). Normalizations: remove `\r`; replace date lines and `OTSoft <version>` lines with placeholders; U+FFFD (lossy Latin-1 read of `¦`) → `¦`; tab → space; per line, trim trailing whitespace and collapse runs of spaces; round floats with 5+ decimals to 4 decimals; strip VB6-only "For a tabbed listing..." line plus the path line after it; replace learning times with a placeholder; collapse 4+ newlines to 3.
- **HTML**: Splits on `</table>` and extracts rows/cells by `<tr>` and `<td`/`<th` openings (handles VB6's missing `</td>`). Each cell is (text with tags stripped and whitespace collapsed, class), where class is reduced to border (`cl4`/`cl8`) or none (`cl9`/`cl10`/absent). Compares every table in order (table, row, and cell counts, then class, then text with trailing colons trimmed). No table filtering or sorting.

Tests skip gracefully when golden files are missing.
