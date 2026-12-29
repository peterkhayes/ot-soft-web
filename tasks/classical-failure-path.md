---
status: open
type: bug
priority: medium
depends_on: [winner-rival-model]
---

# RCD/BCD failure output, strata and diagnostic tableaux

## Description

- **Failure text.** On failure VB6 prints "There is no ranking of the proposed constraints which yields the correct outputs. …" (`Main.frm:5589-5598`). If diagnostics are off it adds the "To obtain diagnostic tableaux…" paragraph. It prints no strata and no Tableaux. Rust (`rcd.rs:463`, `:415`) prints "No ranking was found.", lists strata, and always prints Tableaux.
- **Failure strata.** VB6 RCD/LFCD put unrankable leftovers in a pseudo-stratum (`NumberOfStrata = CurrentStratum`). Rust RCD (`rcd.rs:2173`) and BCD return `current_stratum - 1` and leave leftovers at 0 (Rust LFCD already matches VB6).
- **Diagnostic filter.** `compute_diagnostic_filter` (`rcd.rs:1756`) therefore treats the last *successful* stratum as the problem stratum, so diagnostic tableaux come out empty when failure happens after stratum 1. Rust also adds a `>0` guard where VB6 BCD treats stratum 0 as ranked (reproduce the VB6 bug).
- **Layout.** VB6 always prints the "Diagnostic Tableaux" and "Tableaux" headers and uses the standard `PrintTableaux` layout (`Main.frm:7019-7097`). Rust returns early when empty and uses its own layout. Reuse the main tableau printer.

## Acceptance Criteria

- [ ] Fixture: 3-way cycle C1>>C2>>C3>>C1 across three forms, plus an always-satisfied C0 (fails at stratum ≥2), with diagnostics on and off, matches VB6
- VB6 still prints the A Priori Rankings section after `SkipHooeyPoint` (subset-problem path); Rust omits it (from winner-rival-model).
