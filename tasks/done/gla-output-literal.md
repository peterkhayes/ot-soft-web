---
status: done
type: bug
priority: medium
depends_on: [vb6-exchange-sort]
---

# GLA: port the output file layout literally

## Description

The Rust GLA output was redesigned. Bruce noticed this ("distinct, subset output display").

VB6 order (`RunGLA` 1260-1282, `PrepareApproximateTableaux`, `PrintFinalDetails`):

1. Ranking Values Found (unsorted)
2. A priori rankings
3. Matchup
4. Approximate tableaux
5. Pairwise conversion
6. Active Constraints
7. Testing Details
8. Parameter Values Used by the GLA (initial rankings, schedule table, total trials, Magri/prior notes, log likelihood)

Rust:

- invents a "Ranking Values (sorted)" section and a top "Parameters" block
- puts the log likelihood in section 1
- lacks the approximate tableaux and the schedule table

Port the VB6 print routines line by line, including VB6 number formatting (`Print #` on Singles, `Str()`, `Format()`), and add a strict-mode conformance case once GLA goldens exist.

## Acceptance Criteria

- [x] Section structure and formatting match VB6 for a seeded run (exact-text unit tests in `output/gla.rs`; no GLA goldens exist)

## Done

- Report, history, full history, candidate-probability history, CollateRuns, tabbed and most-recent-weights files follow VB6 `Print` formatting (`vb6/num.rs`: `str_long`, `print_*`, `format_fixed_double`).
- Gen. # is `test_counts`; web shows the log-likelihood Caution line; "Include tableaux" option (SOT only, as in VB6) uses the app-wide axis and sort-by-harmony choices.
- Shared `PrintTableaux.Main` draft-file printer: `output/vb6_tableaux.rs` (`print_tableaux`, `TableauStyle::{Gla,Other}`) plus `approximate_form`/`pseudostrata` for `PrepareApproximateTableaux`. Quirks (PickAxes "where needed", unreset label total) are in its module doc.
- Crash sites `Exp` overflow and zero SOT test trials are now `OtError` (`gla_maxent_exp_overflow`, `gla_no_test_trials`).
- Unconfirmed without VB6: see the GLA rows in [golden-files](../golden-files.md).
