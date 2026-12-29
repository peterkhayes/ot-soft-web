---
status: done
type: bug
priority: medium
depends_on: []
---

# Use VB6's unstable exchange sort everywhere VB6 sorts

VB6 sorts with unstable exchange loops, so ties come out in a non-stable order. All VB6-mirroring Rust sites now use helpers in `rust/src/vb6/sort.rs`, one per loop shape:

- `exchange_sort_by` (forward: `For Outer=1..n / For Inner=Outer+1..n / If Inner before Outer swap`)
- `backward_exchange_sort_by` (`For i=2..n / For j=1..i-1 / If item(i) before item(j) swap`; `descending_slot_order` is the `SlotFiller` wrapper)
- `lexicographically_before` (the candidate harmony comparison, first differing constraint decides)

## Site table

| VB6 site | Algorithm, key, direction | Rust site | Status |
|---|---|---|---|
| PrintTableaux.bas:158-193 SortTheConstraints | forward, stratum asc | classical.rs `vb6_sort_constraint_slice`; sorted_input.rs; vb6_tableaux.rs `sort_constraints` | already correct |
| PrintTableaux.bas:220-259 SortTheCandidates | forward, lexicographic violations asc | classical.rs `sorted_candidate_indices` (was stable `sort_by`); sorted_input.rs; vb6_tableaux.rs `sort_candidates` | converted (classical.rs); others already correct |
| boersma.frm:2506-2518, 3410-3420 (noisy grammar) | backward, ranking value desc | gla.rs `noisy_constraint_order` (inline loop) | converted to `descending_slot_order` |
| boersma.frm:3569-3581 PrintGLAResults SlotFiller | backward, desc | output/gla.rs `ranking_order`; output/hasse.rs `gla_hasse_dot` (was stable `sort_by`) | hasse converted; gla.rs already correct |
| boersma.frm:3991-4003 PrepareApproximateTableaux | backward, desc | output/gla.rs `ranking_order` | already correct |
| boersma.frm:4205-4217 initial rankings table | backward, desc | output/gla.rs (`initial_values`) | already correct |
| NoisyHarmonicGrammar.frm:3666-3678 initial weights table | backward, desc | output/nhg.rs | already correct |
| boersma.frm:3025 (GLAReportProgress), 3111-3125 NHG, MyMaxEnt.frm:1509 | commented out / `GoTo` past the sort | none needed | no counterpart |
| MaxEnt `sort_by_weight` option | not in VB6 (VB6 sorting is commented out) | tableau.rs `sorted_indices_descending`, stable | no counterpart, left alone |
| FactorialTypology.bas / Fred.bas / BCD / RCD / LFCD | no sort loops | factorial_typology.rs `sort_unstable` on candidate indices (distinct integers, no ties); fred.rs `HashSet` is membership-only | no counterpart / no output effect |

No `HashMap`/`HashSet`/`BTreeMap` iteration determines output order.

## Tests

Tie cases: `vb6/sort.rs` unit tests; `classical.rs` `tied_rivals_follow_vb6_exchange_order` (X[1,0],Y[1,0],Z[0,1] -> Z,Y,X); `output/hasse.rs` `test_gla_hasse_dot_ties_use_vb6_slot_order` ([100A,100B,120C] -> C,B,A).
