---
status: done
type: bug
priority: high
depends_on: []
---

# Parse frequencies and violations with VB6 semantics

## Description

`rust/src/tableau.rs:236` parses frequency with `parse::<usize>().unwrap_or(0)`. `"0.5"`, `"1.0"`, `"33.3"` and `"1e2"` all **silently become 0**. VB6 reads frequencies with `Val()` into a `Single`, so fractional frequencies work (and `"2abc"` → 2). This breaks every algorithm:

- RCD drops the form.
- MaxEnt, GLA and NHG train on wrong targets.
- GLA sampling (`FrequencyThresholds`, `boersma.frm:1686`) supports fractional values.

Violations: Rust uses `parse::<i32>` with a fallback of 0. VB6 (`Main.frm:292`) does `IsNumeric` then `Val` into a `Long`, so `"1.0"` → 1, `"1.5"` → 2 (banker's rounding) and `"1,000"` → 1.

## Approach

- Implement `vb6_val(&str) -> f64` (leading-numeric-prefix semantics, `&H`/`&O` prefixes, whitespace) and `vb6_is_numeric`, `vb6_clng` (banker's rounding). Unit-test them against documented VB6 behavior.
- Frequency type becomes `f64` holding a VB6 `Single` value (round through `f32` on parse). This ripples through every algorithm module.
- GLA training-data sampling must move to cumulative intervals (see [gla-learning-fidelity](gla-learning-fidelity.md)); a token pool can't represent fractional frequencies.

## Acceptance Criteria

- [ ] `vb6_val` / `vb6_clng` helpers with tests
- [ ] Frequencies are fractional throughout; no silent zeroing
- [ ] Violations parse/round like VB6
