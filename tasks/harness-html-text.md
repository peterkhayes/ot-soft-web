---
status: open
type: testing
priority: medium
depends_on: []
---

# Conformance: compare HTML text outside tables

The HTML strategy (`extract_html_tables`, `rust/tests/conformance.rs`) compares only tables. Headings and paragraphs (section titles, FRed/HowIRanked prose, notes) are human-visible but unchecked, so real diffs there pass silently (CLAUDE.md "Output equivalence").

- Compare rendered text in document order: strip tags, decode entities, collapse whitespace as a browser would; keep block boundaries (`<p>`, `<h*>`, `<br>`, table rows) as line breaks.
- Known divergence to decide on: Rust uses `<h2>`/`<p>` where VB6 prints its own heading markup; compare text, not tags.
- Expect new failures in existing HTML cases; fix Rust or add a narrow, justified leniency.
