//! Sorted input file (`Sorted.txt`).
//!
//! Literal port of VB6 `PrintTableaux.bas:SaveSortedInputFile`, fed by `SetUpSortedArrays`,
//! `SortTheConstraints` and `SortTheCandidates`:
//!
//! - Constraints are ordered by stratum with the VB6 exchange sort (not stable).
//! - Per input, the VB6 winner (`winners.rs`) is printed first, then the rivals, which
//!   `SortTheCandidates` exchange-sorts by lexicographic violations through the sorted
//!   constraints (skipped when "sort candidates by harmony" is off).
//! - VB6 swaps rival names and violations but not rival frequencies (source comment
//!   "xxx fix me"), so each rival slot keeps the frequency of the original rival in that slot.
//! - Numbers are written with `Print #file, <number>;`, so each carries VB6's sign slot and a
//!   trailing space (`" 1 "`, `" .5 "`); zero violations and frequencies are blank cells.

use crate::classical::RCDResult;
use crate::tableau::{InputForm, Tableau};
use crate::vb6::num::{print_long, print_single};
use crate::vb6::sort::{exchange_sort_by, lexicographically_before};

const TAB: char = '\t';

/// Where rival frequencies appear after the candidates are sorted.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FrequencyPlacement {
    /// VB6 behaviour: frequencies stay in their original rival slots while names and
    /// violations move.
    Vb6Literal,
    /// Frequencies travel with their candidate. Not VB6; only for re-parsing the output as a
    /// tableau for display, where scrambled frequencies would change the winner.
    FollowCandidate,
}

/// Options for [`format_sorted_input`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SortedInputOptions {
    /// VB6 `mnuSortCandidatesByHarmony.Checked`.
    pub sort_candidates: bool,
    pub frequencies: FrequencyPlacement,
}

impl Default for SortedInputOptions {
    /// VB6 defaults: sort candidates by harmony, frequencies left in place.
    fn default() -> Self {
        Self {
            sort_candidates: true,
            frequencies: FrequencyPlacement::Vb6Literal,
        }
    }
}

/// Format the sorted input file for an RCD/BCD/LFCD result.
pub fn format_sorted_input(
    tableau: &Tableau,
    result: &RCDResult,
    options: SortedInputOptions,
) -> String {
    let constraints = sorted_constraint_indices(tableau, result);
    let mut out = String::new();

    // Constraint names, then abbreviations: two tabs, then tab + text per constraint.
    for name_of in [
        |t: &Tableau, ci: usize| t.constraints[ci].full_name(),
        |t: &Tableau, ci: usize| t.constraints[ci].abbrev(),
    ] {
        out.push(TAB);
        out.push(TAB);
        for &ci in &constraints {
            out.push(TAB);
            out.push_str(&name_of(tableau, ci));
        }
        out.push('\n');
    }

    for form in &tableau.forms {
        let rows = sorted_rows(form, &constraints, options);
        for (row_idx, row) in rows.iter().enumerate() {
            let cand = &form.candidates[row.candidate];
            if row_idx == 0 {
                out.push_str(&form.input);
            }
            out.push(TAB);
            out.push_str(&cand.form);
            out.push(TAB);
            if row.frequency != 0.0 {
                out.push_str(&print_single(row.frequency as f32));
            }
            for &ci in &constraints {
                out.push(TAB);
                let v = cand.violations[ci];
                if v != 0 {
                    out.push_str(&print_long(i64::from(v)));
                }
            }
            out.push('\n');
        }
    }
    out
}

/// One printed candidate line: which candidate, and the frequency printed for it.
struct Row {
    candidate: usize,
    frequency: f64,
}

/// Constraint indices ordered by stratum with the VB6 exchange sort (`SortTheConstraints`).
fn sorted_constraint_indices(tableau: &Tableau, result: &RCDResult) -> Vec<usize> {
    let stratum = |ci: &usize| result.get_stratum(*ci).unwrap_or(usize::MAX);
    let mut indices: Vec<usize> = (0..tableau.constraints.len()).collect();
    exchange_sort_by(&mut indices, |a, b| stratum(a) < stratum(b));
    indices
}

/// Rows for one input: the winner, then the (optionally sorted) rivals (`SortTheCandidates`).
fn sorted_rows(form: &InputForm, constraints: &[usize], options: SortedInputOptions) -> Vec<Row> {
    let rivals = form.rival_indices();
    let mut order = rivals.clone();
    if options.sort_candidates {
        exchange_sort_by(&mut order, |&a, &b| more_harmonic(form, constraints, a, b));
    }
    let winner = form.winner_index();
    let rival_rows = order.iter().zip(&rivals).map(|(&cand, &slot)| Row {
        candidate: cand,
        frequency: match options.frequencies {
            FrequencyPlacement::Vb6Literal => form.candidates[slot].frequency,
            FrequencyPlacement::FollowCandidate => form.candidates[cand].frequency,
        },
    });
    std::iter::once(Row {
        candidate: winner,
        frequency: form.candidates[winner].frequency,
    })
    .chain(rival_rows)
    .collect()
}

/// True iff `a` has strictly fewer violations than `b` on the first constraint (in sorted
/// order) where they differ.
fn more_harmonic(form: &InputForm, constraints: &[usize], a: usize, b: usize) -> bool {
    lexicographically_before(
        constraints
            .iter()
            .map(|&ci| form.candidates[a].violations[ci]),
        constraints
            .iter()
            .map(|&ci| form.candidates[b].violations[ci]),
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Constraints A >> B. Form 1 has the winner second-to-none (first), unsorted rivals with
    /// fractional frequencies and non-ASCII names; form 2's winner is not the first candidate.
    const TABLEAU: &str = "\t\t\tAlpha\tBeta\n\t\t\tA\tB\n\
        tá\tw\t2.5\t\t1\n\
        \tr3\t0.5\t2\t\n\
        \tr1\t0.25\t1\t\n\
        \tr2\t\t1\t1\n\
        ba\tx\t\t1\t\n\
        \ty\t3\t\t1\n";

    fn run(options: SortedInputOptions) -> Vec<String> {
        let tableau = Tableau::parse(TABLEAU).unwrap();
        let result = tableau.run_rcd();
        format_sorted_input(&tableau, &result, options)
            .lines()
            .map(str::to_string)
            .collect()
    }

    #[test]
    fn literal_output_pads_numbers_and_leaves_frequencies_in_place() {
        assert_eq!(
            run(SortedInputOptions::default()),
            vec![
                "\t\t\tAlpha\tBeta",
                "\t\t\tA\tB",
                "tá\tw\t 2.5 \t\t 1 ",
                // Names sorted r1, r2, r3; frequencies stay in slot order .5, .25, blank.
                "\tr1\t .5 \t 1 \t",
                "\tr2\t .25 \t 1 \t 1 ",
                "\tr3\t\t 2 \t",
                // Winner y first; rival x keeps its own (blank) frequency.
                "ba\ty\t 3 \t\t 1 ",
                "\tx\t\t 1 \t",
            ]
        );
    }

    #[test]
    fn follow_candidate_moves_frequencies_with_names() {
        let rows = run(SortedInputOptions {
            sort_candidates: true,
            frequencies: FrequencyPlacement::FollowCandidate,
        });
        assert_eq!(
            &rows[3..6],
            [
                "\tr1\t .25 \t 1 \t",
                "\tr2\t\t 1 \t 1 ",
                "\tr3\t .5 \t 2 \t"
            ]
        );
    }

    #[test]
    fn unsorted_candidates_keep_original_rival_order() {
        let rows = run(SortedInputOptions {
            sort_candidates: false,
            ..Default::default()
        });
        assert_eq!(
            &rows[3..6],
            [
                "\tr3\t .5 \t 2 \t",
                "\tr1\t .25 \t 1 \t",
                "\tr2\t\t 1 \t 1 "
            ]
        );
    }
}
