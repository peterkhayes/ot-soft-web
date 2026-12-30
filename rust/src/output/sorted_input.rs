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
//!   trailing space (`" 1 "`, `" 0.5 "`); zero violations and frequencies are blank cells.
//!
//! # Which `PrintTableaux.Main` call wins
//!
//! `SaveSortedInputFile` runs at the end of every `PrintTableaux.Main` call (line 56-61) and
//! reopens the file for output, so the file holds the data of the LAST call of the run. For a
//! converged ranking with the argumenter (FRed) on, that is the last mini-tableau
//! (`Fred.bas:PrepareMiniTableaux`, call at line 1234): one input, the winner, one rival, only
//! the constraints either candidate violates, each with its stratum. Moreover `Main.frm:5366`
//! (`ReDim mWinnerFrequency(mNumberOfForms)`, "Frequencies are bogus here") zeroes every winner
//! frequency before `Fred.Main`, so that file prints a blank winner frequency; rival
//! frequencies are untouched. See [`SortedInputOptions::mini_tableaux_overwrite`].
//!
//! After a failed ranking the only call is that for the diagnostic tableaux (`Main.frm:7091`,
//! gated by `chkDiagnosticTableaux`), so the file holds the filtered data, in one stratum
//! ([`SortedInputOptions::diagnostics`]). Without them VB6 writes no file; the full file is
//! returned here.

use crate::classical::{MiniTableau, RCDResult};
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
    /// Emulate the file VB6 leaves behind when mini-tableaux are printed: the last
    /// mini-tableau of `result` overwrites the full file (see the module docs). Has no effect
    /// when `result` has no mini-tableaux to print (FRed off, FRed aborted, none useful).
    pub mini_tableaux_overwrite: bool,
    /// "Diagnostics if ranking fails" was on.
    pub diagnostics: bool,
}

impl Default for SortedInputOptions {
    /// VB6 defaults: sort candidates by harmony, frequencies left in place, full file.
    fn default() -> Self {
        Self {
            sort_candidates: true,
            frequencies: FrequencyPlacement::Vb6Literal,
            mini_tableaux_overwrite: false,
            diagnostics: false,
        }
    }
}

/// One candidate as `SaveSortedInputFile` sees it. `violations` is indexed like
/// [`PrintCall::constraints`].
struct CandidateData {
    form: String,
    frequency: f64,
    violations: Vec<i32>,
}

struct ConstraintData {
    name: String,
    abbrev: String,
    stratum: usize,
}

struct FormData {
    input: String,
    winner: CandidateData,
    rivals: Vec<CandidateData>,
}

/// The arguments of one `PrintTableaux.Main` call that matter to `SaveSortedInputFile`.
struct PrintCall {
    constraints: Vec<ConstraintData>,
    forms: Vec<FormData>,
}

/// Format the sorted input file for an RCD/BCD/LFCD result.
pub fn format_sorted_input(
    tableau: &Tableau,
    result: &RCDResult,
    options: SortedInputOptions,
) -> String {
    let last_mini = result
        .mini_tableaux_to_print()
        .and_then(<[MiniTableau]>::last)
        .filter(|_| options.mini_tableaux_overwrite);
    let call = match last_mini {
        Some(mini) => mini_tableau_call(tableau, result, mini),
        None if options.diagnostics && result.prints_diagnostic_tableaux(tableau) => {
            diagnostic_call(tableau, result)
        }
        None => main_tableaux_call(tableau, result),
    };
    format_print_call(&call, options)
}

fn candidate_data(
    form: &InputForm,
    candidate: usize,
    constraints: &[usize],
    frequency: f64,
) -> CandidateData {
    let cand = &form.candidates[candidate];
    CandidateData {
        form: cand.form.clone(),
        frequency,
        violations: constraints.iter().map(|&ci| cand.violations[ci]).collect(),
    }
}

fn constraint_data(
    tableau: &Tableau,
    result: &RCDResult,
    indices: &[usize],
) -> Vec<ConstraintData> {
    indices
        .iter()
        .map(|&ci| ConstraintData {
            name: tableau.constraints[ci].full_name(),
            abbrev: tableau.constraints[ci].abbrev(),
            stratum: result.get_stratum(ci).unwrap_or(usize::MAX),
        })
        .collect()
}

/// The call of `Main.frm:5349`: every form, every constraint, input-file frequencies.
fn main_tableaux_call(tableau: &Tableau, result: &RCDResult) -> PrintCall {
    let all: Vec<usize> = (0..tableau.constraints.len()).collect();
    let forms = tableau
        .forms
        .iter()
        .map(|form| {
            let winner = form.winner_index();
            let data = |c: usize| candidate_data(form, c, &all, form.candidates[c].frequency);
            FormData {
                input: form.input.clone(),
                winner: data(winner),
                rivals: form.rival_indices().into_iter().map(data).collect(),
            }
        })
        .collect();
    PrintCall {
        constraints: constraint_data(tableau, result, &all),
        forms,
    }
}

/// The call of `Fred.bas:1234` for one mini-tableau: one form, the winner (frequency zeroed by
/// `Main.frm:5366`), one rival, and the constraints in `included_constraints`.
fn mini_tableau_call(tableau: &Tableau, result: &RCDResult, mini: &MiniTableau) -> PrintCall {
    let form = &tableau.forms[mini.form_index];
    let kept = &mini.included_constraints;
    let rival_frequency = form.candidates[mini.loser_index].frequency;
    PrintCall {
        constraints: constraint_data(tableau, result, kept),
        forms: vec![FormData {
            input: form.input.clone(),
            winner: candidate_data(form, mini.winner_index, kept, 0.0),
            rivals: vec![candidate_data(
                form,
                mini.loser_index,
                kept,
                rival_frequency,
            )],
        }],
    }
}

/// The call of `Main.frm:7091`: the forms, rivals and constraints that survive the diagnostic
/// filter, with their input-file frequencies.
fn diagnostic_call(tableau: &Tableau, result: &RCDResult) -> PrintCall {
    let entries = result.compute_diagnostic_filter(tableau);
    let kept = entries
        .first()
        .map(|e| e.constraint_indices.clone())
        .unwrap_or_default();
    let forms = entries
        .iter()
        .map(|entry| {
            let form = &tableau.forms[entry.form_idx];
            let data = |c: usize| candidate_data(form, c, &kept, form.candidates[c].frequency);
            FormData {
                input: form.input.clone(),
                winner: data(entry.winner_idx),
                rivals: entry.rival_indices.iter().map(|&r| data(r)).collect(),
            }
        })
        .collect();
    PrintCall {
        constraints: constraint_data(tableau, result, &kept),
        forms,
    }
}

/// `SaveSortedInputFile` applied to one `PrintTableaux.Main` call.
fn format_print_call(call: &PrintCall, options: SortedInputOptions) -> String {
    let constraints = sorted_constraint_indices(&call.constraints);
    let mut out = String::new();

    // Constraint names, then abbreviations: two tabs, then tab + text per constraint.
    for name_of in [
        |c: &ConstraintData| c.name.clone(),
        |c: &ConstraintData| c.abbrev.clone(),
    ] {
        out.push(TAB);
        out.push(TAB);
        for &ci in &constraints {
            out.push(TAB);
            out.push_str(&name_of(&call.constraints[ci]));
        }
        out.push('\n');
    }

    for form in &call.forms {
        for (row_idx, (cand, frequency)) in sorted_rows(form, &constraints, options)
            .into_iter()
            .enumerate()
        {
            if row_idx == 0 {
                out.push_str(&form.input);
            }
            out.push(TAB);
            out.push_str(&cand.form);
            out.push(TAB);
            if frequency != 0.0 {
                out.push_str(&print_single(frequency as f32));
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

/// Constraint indices ordered by stratum with the VB6 exchange sort (`SortTheConstraints`).
fn sorted_constraint_indices(constraints: &[ConstraintData]) -> Vec<usize> {
    let mut indices: Vec<usize> = (0..constraints.len()).collect();
    exchange_sort_by(&mut indices, |&a, &b| {
        constraints[a].stratum < constraints[b].stratum
    });
    indices
}

/// Rows for one input, each with its printed frequency: the winner, then the (optionally
/// sorted) rivals (`SortTheCandidates`).
fn sorted_rows<'a>(
    form: &'a FormData,
    constraints: &[usize],
    options: SortedInputOptions,
) -> Vec<(&'a CandidateData, f64)> {
    let mut order: Vec<&CandidateData> = form.rivals.iter().collect();
    if options.sort_candidates {
        exchange_sort_by(&mut order, |a, b| more_harmonic(constraints, a, b));
    }
    let rival_rows = order.into_iter().zip(&form.rivals).map(|(cand, slot)| {
        let frequency = match options.frequencies {
            FrequencyPlacement::Vb6Literal => slot.frequency,
            FrequencyPlacement::FollowCandidate => cand.frequency,
        };
        (cand, frequency)
    });
    std::iter::once((&form.winner, form.winner.frequency))
        .chain(rival_rows)
        .collect()
}

/// True iff `a` has strictly fewer violations than `b` on the first constraint (in sorted
/// order) where they differ.
fn more_harmonic(constraints: &[usize], a: &CandidateData, b: &CandidateData) -> bool {
    lexicographically_before(
        constraints.iter().map(|&ci| a.violations[ci]),
        constraints.iter().map(|&ci| b.violations[ci]),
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
                "\tr1\t 0.5 \t 1 \t",
                "\tr2\t 0.25 \t 1 \t 1 ",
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
            ..Default::default()
        });
        assert_eq!(
            &rows[3..6],
            [
                "\tr1\t 0.25 \t 1 \t",
                "\tr2\t\t 1 \t 1 ",
                "\tr3\t 0.5 \t 2 \t"
            ]
        );
    }

    #[test]
    fn mini_tableaux_overwrite_prints_last_mini_tableau_with_blank_winner_frequency() {
        // Last useful pair: input ba, winner y vs rival x; only violated constraints remain.
        assert_eq!(
            run(SortedInputOptions {
                mini_tableaux_overwrite: true,
                ..Default::default()
            }),
            vec![
                "\t\t\tAlpha\tBeta",
                "\t\t\tA\tB",
                "ba\ty\t\t\t 1 ",
                "\tx\t\t 1 \t",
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
                "\tr3\t 0.5 \t 2 \t",
                "\tr1\t 0.25 \t 1 \t",
                "\tr2\t\t 1 \t 1 "
            ]
        );
    }
}
