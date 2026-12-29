---
status: open
type: testing
priority: high
depends_on: []
---

# Make the conformance harness strict enough to catch real divergences

## Description

`rust/tests/conformance.rs` normalizes so aggressively that whole classes of divergence are invisible:

- Runs of spaces (including indentation) collapse to one and tabs become spaces, so every column-width difference is hidden (e.g. FT grammar lines pad to 42 in Rust vs 36 in VB6).
- Every U+FFFD becomes `¦`, so non-ASCII Latin-1 output looks like a broken bar.
- Floats with 5+ decimals are rounded to 4 places.
- The "For a tabbed listing" line is stripped along with whatever line follows it.
- `strip_sections` treats any line starting with `\d+\. ` as a section header.
- Only the first differing line is reported.
- HTML: `normalize_class` merges shaded/unshaded cells (cl4≈cl8, cl9≈cl10≈None), so tableau shading is never compared. `conformance/CLAUDE.md` claims shaded-table filtering and sorted mini-tableaux comparison; the code does neither.
- Missing golden files are skipped silently.

## Approach

- Add a strict comparison mode (exact whitespace, no float rounding beyond VB6's own formatting). Make it the default for new cases, with a per-case or per-section opt-out (`"normalize": [...]`) that documents why.
- Report all differing lines (or a unified diff), not just the first.
- `REQUIRE_GOLDEN=1` env var turns "golden missing" into a failure (use in CI once collection catches up).
- Compare HTML cell shading classes.
- Fix `conformance/CLAUDE.md` to describe what the harness actually does.

## Acceptance Criteria

- [ ] Strict mode exists and is used by at least the Tiny/Ilokano RCD cases (expect new failures; file them)
- [ ] Full diff output on failure
- [ ] HTML shading compared
- [ ] `conformance/CLAUDE.md` accurate
