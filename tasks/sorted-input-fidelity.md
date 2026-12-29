---
status: open
type: bug
priority: low
depends_on: [winner-rival-model, vb6-exchange-sort]
---

# Sorted input file fidelity

## Description

- **Winner position.** Assumes the winner is candidate 0 (`output/sorted_input.rs`); use the winner/rival view.
- **Frequencies.** VB6 doesn't move frequencies when it swaps candidates (the source says "xxx fix me"). Reproduce this.
- **Number padding.** VB6 `Print #` pads numbers with leading and trailing spaces (`" 1 "`).
- **Ignored option.** `mnuSortCandidatesByHarmony` is ignored by Rust.
- **Sort order.** Covered by [vb6-exchange-sort](vb6-exchange-sort.md).

## Acceptance Criteria

- [ ] Sorted.txt collected by automation and matched
