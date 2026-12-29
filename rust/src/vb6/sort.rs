//! VB6 exchange sort.
//!
//! VB6 sorts with an O(n^2) exchange loop (`PrintTableaux.bas:SortTheConstraints`
//! and similar) that swaps whenever an inner element is strictly "before" the
//! current outer element. This is **not** a stable sort: equal elements can
//! end up in a different relative order than they started in. Reproduce it
//! exactly, rather than using `slice::sort_by`, wherever VB6 does.

/// Sort `items` in place with VB6's exchange sort.
///
/// `is_before(a, b)` must return true iff `a` should strictly precede `b`.
/// For each outer position, any later element that is strictly before it is
/// swapped into the outer position.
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sorts_ascending_but_not_stably() {
        let mut v = vec![(2, 'a'), (2, 'b'), (1, 'c')];
        exchange_sort_by(&mut v, |a, b| a.0 < b.0);
        // 'c' swaps with 'a' (the first of the equal pair), reversing a/b.
        assert_eq!(v, vec![(1, 'c'), (2, 'b'), (2, 'a')]);
    }
}
