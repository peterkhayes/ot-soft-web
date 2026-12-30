//! Training-exemplar selection shared by GLA and NHG, following VB6's
//! `FrequencyThresholds` / `SelectExemplars`.
//!
//! Each candidate with positive frequency owns a sub-interval of [0, 1) whose
//! width is its share of the total frequency. One uniform random number is
//! drawn per trial and the candidate whose interval contains it is selected,
//! so fractional frequencies work. In exact-proportions mode a shuffled token
//! pool is used instead, which requires whole-number frequencies; as in VB6,
//! exact mode is silently disabled when any frequency is fractional.

use crate::learning::rng::Rng;
use crate::tableau::Tableau;
use crate::vb6::num::to_single;

/// Arithmetic precision of VB6's interval variables (GLA uses `Double`, NHG
/// uses `Single`).
#[derive(Debug, Clone, Copy)]
pub(crate) enum Precision {
    Double,
    Single,
}

impl Precision {
    fn round(self, value: f64) -> f64 {
        match self {
            Precision::Double => value,
            Precision::Single => to_single(value),
        }
    }
}

/// A candidate's interval `[lower, upper)` within [0, 1).
#[derive(Debug, Clone)]
struct Interval {
    form: usize,
    candidate: usize,
    lower: f64,
    upper: f64,
}

/// Shown when exact proportions are requested but some frequency is fractional.
pub(crate) const EXACT_FALLBACK_WARNING: &str = "Caution:  you've requested exact frequency matching, but OTSoft can do this only if frequencies are all whole numbers.  Please fix your input file first if you want to use this method.  When you click ok, OTSoft will proceed with inexact frequency matching.";

/// True when every candidate frequency is a whole number (exact-proportions precondition).
pub(crate) fn has_only_whole_frequencies(tableau: &Tableau) -> bool {
    tableau
        .forms
        .iter()
        .flat_map(|f| &f.candidates)
        .all(|c| c.frequency == c.frequency.floor())
}

/// Selects (form index, candidate index) training exemplars.
#[derive(Debug, Clone)]
pub(crate) struct ExemplarSelector {
    intervals: Vec<Interval>,
    /// Token pool for exact-proportions mode; empty otherwise.
    pool: Vec<(usize, usize)>,
    pool_cursor: usize,
    exact: bool,
    /// Exact proportions were requested but fractional frequencies forced inexact matching.
    exact_fell_back: bool,
    /// VB6 leaves the previous selection untouched when no interval matches.
    last: Option<(usize, usize)>,
}

impl ExemplarSelector {
    /// Build the selector from a tableau's frequencies.
    pub(crate) fn new(tableau: &Tableau, precision: Precision, exact_requested: bool) -> Self {
        let positive = || {
            tableau.forms.iter().enumerate().flat_map(|(fi, form)| {
                form.candidates
                    .iter()
                    .enumerate()
                    .map(move |(ci, c)| (fi, ci, c.frequency))
            })
        };
        let total = positive().fold(0.0, |acc, (_, _, f)| precision.round(acc + f));
        let mut upper_bound = 0.0;
        let intervals: Vec<Interval> = positive()
            .filter(|&(_, _, f)| f > 0.0)
            .map(|(form, candidate, f)| {
                let share = precision.round(f / total);
                let lower = upper_bound;
                upper_bound = precision.round(upper_bound + share);
                Interval {
                    form,
                    candidate,
                    lower,
                    upper: upper_bound,
                }
            })
            .collect();

        let all_whole = has_only_whole_frequencies(tableau);
        let exact = exact_requested && all_whole;
        if exact_requested && !all_whole {
            crate::ot_log!(
                "Exact proportions requested, but frequencies are not all whole numbers; using inexact frequency matching."
            );
        }
        let pool: Vec<(usize, usize)> = if exact {
            positive()
                .flat_map(|(fi, ci, f)| std::iter::repeat_n((fi, ci), f as usize))
                .collect()
        } else {
            Vec::new()
        };
        let pool_cursor = pool.len(); // triggers shuffle on first use
        ExemplarSelector {
            intervals,
            pool,
            pool_cursor,
            exact,
            exact_fell_back: exact_requested && !all_whole,
            last: None,
        }
    }

    /// Warning for the VB6 MsgBox shown when exact proportions meet fractional frequencies
    /// (VB6 turns the option off and carries on).
    pub(crate) fn exact_fallback_warning(&self) -> Option<String> {
        self.exact_fell_back
            .then(|| EXACT_FALLBACK_WARNING.to_string())
    }

    /// True if no candidate has positive frequency (nothing to train on).
    pub(crate) fn is_empty(&self) -> bool {
        self.intervals.is_empty()
    }

    /// Size of the exact-proportions token pool, if exact mode is active.
    pub(crate) fn exact_pool_size(&self) -> Option<usize> {
        (self.exact && !self.pool.is_empty()).then_some(self.pool.len())
    }

    /// Number of distinct training exemplars (for logging): the pool size in
    /// exact mode, else the number of candidates with positive frequency.
    pub(crate) fn exemplar_count(&self) -> usize {
        if self.exact {
            self.pool.len()
        } else {
            self.intervals.len()
        }
    }

    /// Draw the next exemplar. Calls the RNG once per trial (inexact mode);
    /// in exact mode, once per pool element on each reshuffle.
    pub(crate) fn select(&mut self, rng: &mut Rng) -> (usize, usize) {
        self.select_counted(rng).0
    }

    /// Like [`select`](Self::select), also reporting whether the draw hit an interval. VB6
    /// (NHG) tallies the learning frequency only on a hit; on a miss the previous exemplar is
    /// reused uncounted.
    pub(crate) fn select_counted(&mut self, rng: &mut Rng) -> ((usize, usize), bool) {
        if self.exact {
            let size = self.pool.len();
            if self.pool_cursor >= size {
                // VB6 ShuffleDataPresentationArray: swap every position with a
                // uniformly chosen position (biased, unlike Fisher-Yates).
                for i in 0..size {
                    let j = (rng.uniform() * size as f64) as usize;
                    self.pool.swap(i, j);
                }
                self.pool_cursor = 0;
            }
            let pair = self.pool[self.pool_cursor];
            self.pool_cursor += 1;
            return (pair, true);
        }
        // `Rnd()` is a VB6 Single in both GLA and NHG, whatever the interval precision.
        let r = to_single(rng.uniform());
        let hit = self
            .intervals
            .iter()
            .find(|iv| r >= iv.lower && r < iv.upper);
        if let Some(iv) = hit {
            self.last = Some((iv.form, iv.candidate));
        }
        // Round-off can leave the top of [0,1) uncovered; VB6 then keeps the
        // previous selection. Before any selection, fall back to the last interval.
        let pair = self.last.unwrap_or_else(|| {
            let iv = self
                .intervals
                .last()
                .expect("select called with no training data");
            (iv.form, iv.candidate)
        });
        (pair, hit.is_some())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const TABLEAU: &str = "\t\t\tC1\n\t\t\tC1\ninput\ta\t0.5\t1\n\tb\t1.5\t0\n\tc\t0\t0\n";

    #[test]
    fn fractional_frequencies_get_proportional_intervals() {
        let tableau = Tableau::parse(TABLEAU).unwrap();
        let sel = ExemplarSelector::new(&tableau, Precision::Double, false);
        assert_eq!(sel.intervals.len(), 2);
        assert!((sel.intervals[0].upper - 0.25).abs() < 1e-12);
        assert!((sel.intervals[1].upper - 1.0).abs() < 1e-12);
    }

    #[test]
    fn exact_mode_disabled_for_fractional_frequencies() {
        let tableau = Tableau::parse(TABLEAU).unwrap();
        let sel = ExemplarSelector::new(&tableau, Precision::Double, true);
        assert_eq!(sel.exact_pool_size(), None);
    }

    #[test]
    fn interval_miss_reuses_previous_exemplar_uncounted() {
        let tableau = Tableau::parse(TABLEAU).unwrap();
        let mut sel = ExemplarSelector::new(&tableau, Precision::Single, false);
        // Simulate round-off leaving the top of [0, 1) uncovered.
        for iv in &mut sel.intervals {
            iv.upper *= 0.5;
        }
        let mut rng = Rng::new(crate::learning::rng::GaussianMode::Standard);
        let mut last_hit = None;
        let mut misses = 0;
        for _ in 0..200 {
            let (pair, matched) = sel.select_counted(&mut rng);
            if matched {
                last_hit = Some(pair);
            } else if let Some(prev) = last_hit {
                assert_eq!(pair, prev);
                misses += 1;
            }
        }
        assert!(misses > 0, "expected some misses");
    }
}
