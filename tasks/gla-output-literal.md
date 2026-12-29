---
status: open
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

- [ ] Section structure and formatting match VB6 for a seeded run
- "Gen. #" should be VB6 `mNumberGenerated` (Rust has exact counts in `test_counts`), not `round(prob × trials)`. Web UI does not show the log-likelihood "Caution" line (from gla-statistics-fidelity).
- Needs a literal VB6 `PrintTableaux.Main` text printer (none in Rust yet); NHG approximate tableaux need the same one (nhg-output-literal) — build it once in output/.
