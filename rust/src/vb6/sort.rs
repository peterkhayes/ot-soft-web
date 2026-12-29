//! VB6 exchange sorts.
//!
//! VB6 sorts with O(n^2) exchange loops that swap whenever a pair is strictly out of order.
//! These are **not** stable sorts: equal elements can end up in a different relative order than
//! they started in. Reproduce them exactly, rather than using `slice::sort_by`, wherever VB6
//! sorts. There are two loop shapes in the VB6 source; one helper per shape:
//!
//! - [`exchange_sort_by`]: forward selection-style exchange (`PrintTableaux.bas`).
//! - [`backward_exchange_sort_by`]: insertion-style exchange used for `SlotFiller` ranking
//!   orders (`boersma.frm`, `MyMaxEnt.frm`, `NoisyHarmonicGrammar.frm`).

/// Sort `items` in place with VB6's forward exchange sort
/// (`PrintTableaux.bas:158-193` `SortTheConstraints`, `:220-259` `SortTheCandidates`):
///
/// ```text
/// For Outer = 1 To n
///   For Inner = Outer + 1 To n
///     If <Inner strictly before Outer> Then swap(Inner, Outer)
/// ```
///
/// `is_before(a, b)` must return true iff `a` should strictly precede `b`.
pub fn exchange_sort_by<T>(items: &mut [T], is_before: impl Fn(&T, &T) -> bool) {
    let n = items.len();
    for outer in 0..n {
        for inner in (outer + 1)..n {
            if is_before(&items[inner], &items[outer]) {
                items.swap(outer, inner);
            }
        }
    }
}

/// Sort `items` in place with VB6's backward exchange sort
/// (`boersma.frm:2506-2518`, `:3569-3581`, `:3991-4003`, `:4205-4217`, `MyMaxEnt.frm`,
/// `NoisyHarmonicGrammar.frm:3666-3678`):
///
/// ```text
/// For i = 2 To n
///   For j = 1 To i - 1
///     If <item(i) strictly before item(j)> Then swap(i, j)
/// ```
///
/// (Sites that start at `i = 1` behave identically: the `j` loop is empty.) Differs from
/// [`exchange_sort_by`] in tie order: a later item displaces the earliest strictly-worse slot,
/// pushing that item down the list.
pub fn backward_exchange_sort_by<T>(items: &mut [T], is_before: impl Fn(&T, &T) -> bool) {
    for i in 1..items.len() {
        for j in 0..i {
            if is_before(&items[i], &items[j]) {
                items.swap(i, j);
            }
        }
    }
}

/// Constraint order VB6 reports use for "sorted by weight" tables: original indices in
/// descending order of value, via [`backward_exchange_sort_by`] on the `SlotFiller` array
/// (`If Weight(j) < Weight(i) Then swap`). Ties are not stably ordered.
pub fn descending_slot_order(values: &[f64]) -> Vec<usize> {
    let mut slots: Vec<usize> = (0..values.len()).collect();
    backward_exchange_sort_by(&mut slots, |&i, &j| values[j] < values[i]);
    slots
}

/// VB6's harmony comparison for candidates (`PrintTableaux.bas:224-257`): walk the constraint
/// columns in ranking order; the first column where the two differ decides. True iff `a`
/// strictly precedes `b` (fewer violations on that column). Fully tied candidates are not
/// "before" each other.
pub fn lexicographically_before<T: Ord>(
    a: impl IntoIterator<Item = T>,
    b: impl IntoIterator<Item = T>,
) -> bool {
    a.into_iter()
        .zip(b)
        .find(|(x, y)| x != y)
        .is_some_and(|(x, y)| x < y)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn descending_slot_order_matches_vb6_swaps() {
        assert_eq!(descending_slot_order(&[1.0, 3.0, 2.0]), vec![1, 2, 0]);
        assert_eq!(descending_slot_order(&[0.0, 0.0, 0.0]), vec![0, 1, 2]);
        // A later larger value swaps with the first slot, reversing the equal pair.
        assert_eq!(descending_slot_order(&[2.0, 2.0, 5.0]), vec![2, 1, 0]);
        // Untouched constraints at 100: [100A, 100B, 120C] gives C, B, A (stable would be C, A, B).
        assert_eq!(descending_slot_order(&[100.0, 100.0, 120.0]), vec![2, 1, 0]);
    }

    #[test]
    fn sorts_ascending_but_not_stably() {
        let mut v = vec![(2, 'a'), (2, 'b'), (1, 'c')];
        exchange_sort_by(&mut v, |a, b| a.0 < b.0);
        // 'c' swaps with 'a' (the first of the equal pair), reversing a/b.
        assert_eq!(v, vec![(1, 'c'), (2, 'b'), (2, 'a')]);
    }

    #[test]
    fn backward_exchange_differs_from_stable_sort_on_ties() {
        // Candidates X[1], Y[1], Z[0] ascending. i=2: Z before X (j=0) -> Z,Y,X; Z is not
        // before Y. Stable sort gives Z,X,Y.
        let items = vec![('X', 1), ('Y', 1), ('Z', 0)];
        let mut backward = items.clone();
        backward_exchange_sort_by(&mut backward, |a, b| a.1 < b.1);
        assert_eq!(backward.iter().map(|t| t.0).collect::<String>(), "ZYX");
        let mut stable = items;
        stable.sort_by_key(|t| t.1);
        assert_eq!(stable.iter().map(|t| t.0).collect::<String>(), "ZXY");
    }

    #[test]
    fn lexicographic_comparison_stops_at_first_difference() {
        assert!(lexicographically_before([0, 5], [1, 0]));
        assert!(!lexicographically_before([1, 0], [0, 5]));
        assert!(!lexicographically_before([1, 1], [1, 1]));
    }
}
