---
status: open
type: bug
priority: medium
depends_on: []
---

# Use VB6's unstable exchange sort everywhere VB6 sorts

## Description

VB6 sorts with unstable exchange/selection sorts. Rust uses stable `sort_by` in most places, so tied items come out in a different order. `rcd.rs` already has `vb6_sort_constraint_slice` for constraints, but other sites don't use it:

- Candidates: `rcd.rs:358`, `sorted_input.rs:103` vs `PrintTableaux.bas:218` `SortTheCandidates`. X[1,0], Y[1,0], Z[0,0] gives Z,Y,X in VB6 and Z,X,Y in Rust.
- Sorted input constraints: `sorted_input.rs:86` vs `SortTheConstraints`. Strata [2,2,1] give C,B,A in VB6 and C,A,B in Rust.
- GLA: `sorted_indices_descending`, `gla_hasse_dot`, pairwise table, active constraints vs `boersma.frm:2509-2519`, `3992-4001`. [100A,100B,120C] gives C,B,A in VB6 and C,A,B in Rust. Ties are common because untouched constraints stay at exactly 100.
- Check FT, NHG and MaxEnt sort sites too.

## Approach

Generalize the existing helper into one `vb6_exchange_sort(slice, key)` (one variant per distinct VB6 algorithm if they differ) and use it at every VB6 sort site. Comment each call site with its VB6 location.

## Acceptance Criteria

- [ ] No stable sort remains at a VB6-mirroring sort site
- [ ] Tie fixtures match VB6
