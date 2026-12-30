//! VB6 winner/rival model: a literal port of `DeduceWinnersFromFrequencies`
//! (Main.frm:4448) plus `CheckSubsetRelations` (Main.frm:5654).
//!
//! VB6 picks, for each input, the highest-frequency candidate as the sole
//! winner (first one on ties; candidate 1 when every frequency is 0). *Every*
//! other candidate is a rival, in original order, including ones with a
//! positive frequency. VB6 runs this only when the digesting algorithm is RCD,
//! BCD or LFCD, so only those code paths (and FRed/diagnostics reached from
//! them) use this view.

use crate::tableau::{InputForm, Tableau};

/// Winner and rivals for one input form (indices into `InputForm::candidates`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FormWinner {
    /// Index of the winning candidate.
    pub winner: usize,
    /// All other candidates, in their original order.
    pub rivals: Vec<usize>,
    /// Number of candidates with frequency > 0 (VB6 `NumberOfWinnersPerInput`).
    pub positive_count: usize,
    /// VB6 `LocalTie` at the end of the scan: a tie at the final maximum.
    pub tie: bool,
}

/// VB6-style winner/rivals view of a whole tableau.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct WinnerRivalView {
    pub forms: Vec<FormWinner>,
    /// VB6 `mMoreThanOneWinner`: some input has more than one candidate with frequency > 0.
    pub more_than_one_winner: bool,
    /// VB6 `mGlobalTie`: some input ended its scan with a tie.
    /// (Quirk reproduced: a form with two or more all-zero candidates also counts.)
    pub global_tie: bool,
}

/// The MsgBox VB6 `CheckChoiceOfAlgorithm` (Main.frm:5610) shows before RCD/BCD/LFCD when
/// the input has multiple winners. VB6 asks Yes (continue) / No (cancel); the port always
/// continues, so the text is a warning on the result.
pub fn multiple_winners_caution(view: &WinnerRivalView) -> Option<String> {
    if !view.more_than_one_winner {
        return None;
    }
    let choice = if view.global_tie {
        "Moreover, for at least one of your input forms, there are multiple candidates that are tied for highest frequency.\n\n\
         If you continue, I will choose the first-listed highest-frequency candidate"
    } else {
        "If you continue, I will choose the highest-frequency candidate"
    };
    Some(format!(
        "Caution:  you've selected a ranking algorithm that can't deal with multiple winners, but your input file contains some.  \n\n\
         {choice} for each of your inputs to serve as the sole \"winning candidate\" for purposes of learning, and ignore the positive input frequencies of all other candidates.\n\n\
         You may find it more effective to chose the Gradual Learning Algorithm or Maxent (on the \"Choose Ranking Algorithm\" menu), which can deal with multiple winners.\n\n\
         Click Yes to continue with ranking, No to return to the main OTSoft screen."
    ))
}

/// Literal port of the per-form body of `DeduceWinnersFromFrequencies`.
pub fn deduce_form_winner(form: &InputForm) -> FormWinner {
    let mut winner = 0usize;
    let mut winning_value = -1.0_f64;
    let mut tie = false;
    let mut positive_count = 0usize;
    for (idx, cand) in form.candidates.iter().enumerate() {
        let freq = cand.frequency;
        if freq > winning_value {
            winner = idx;
            winning_value = freq;
            tie = false;
        } else if freq == winning_value {
            tie = true;
        }
        if freq > 0.0 {
            positive_count += 1;
        }
    }
    FormWinner {
        winner,
        rivals: (0..form.candidates.len())
            .filter(|&i| i != winner)
            .collect(),
        positive_count,
        tie,
    }
}

/// Port of `DeduceWinnersFromFrequencies` over all forms.
pub fn deduce_winners(tableau: &Tableau) -> WinnerRivalView {
    let forms: Vec<FormWinner> = tableau.forms.iter().map(deduce_form_winner).collect();
    let more_than_one_winner = forms.iter().any(|f| f.positive_count > 1);
    let global_tie = forms.iter().any(|f| f.tie);
    WinnerRivalView {
        forms,
        more_than_one_winner,
        global_tie,
    }
}

impl InputForm {
    /// Index of the VB6 winner for this form (see [`deduce_form_winner`]).
    pub fn winner_index(&self) -> usize {
        deduce_form_winner(self).winner
    }

    /// Indices of all VB6 rivals (every non-winner candidate, original order).
    pub fn rival_indices(&self) -> Vec<usize> {
        deduce_form_winner(self).rivals
    }
}

/// How a rival defeats the winner in `CheckSubsetRelations`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SubsetProblemKind {
    SameViolations,
    Bounds,
}

/// One problem reported by `CheckSubsetRelations`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SubsetProblem {
    pub form_index: usize,
    pub rival_index: usize,
    pub kind: SubsetProblemKind,
}

/// Port of the first half of `CheckSubsetRelations`: every rival with no more
/// violations than the winner on every constraint.
pub fn find_subset_problems(tableau: &Tableau) -> Vec<SubsetProblem> {
    let mut problems = Vec::new();
    for (form_index, form) in tableau.forms.iter().enumerate() {
        let w = deduce_form_winner(form);
        let winner = &form.candidates[w.winner];
        for &rival_index in &w.rivals {
            let rival = &form.candidates[rival_index];
            let pairs = || rival.violations.iter().zip(&winner.violations);
            let loser_bounds_winner = pairs().all(|(r, wv)| r <= wv);
            let winner_bounds_loser = pairs().all(|(r, wv)| r >= wv);
            if loser_bounds_winner {
                problems.push(SubsetProblem {
                    form_index,
                    rival_index,
                    kind: if winner_bounds_loser {
                        SubsetProblemKind::SameViolations
                    } else {
                        SubsetProblemKind::Bounds
                    },
                });
            }
        }
    }
    problems
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::output::classical_notes::{
        cautionary_note_text, format_stringency_relations, subset_problems_text,
    };

    /// Build a two-constraint tableau from `(input, [(candidate, freq, [viols])])`.
    fn tableau(rows: &[(&str, &[(&str, f64, [i32; 2])])]) -> Tableau {
        let mut text = String::from("\t\t\tC1\tC2\n\t\t\tC1\tC2\n");
        for (input, cands) in rows {
            for (i, (name, freq, v)) in cands.iter().enumerate() {
                text.push_str(&format!(
                    "{}\t{}\t{}\t{}\t{}\n",
                    if i == 0 { *input } else { "" },
                    name,
                    freq,
                    v[0],
                    v[1]
                ));
            }
        }
        Tableau::parse(&text).unwrap()
    }

    #[test]
    fn multiple_winners_pick_highest_frequency_even_if_not_first() {
        let t = tableau(&[(
            "a",
            &[("x", 1.0, [0, 1]), ("y", 3.0, [1, 0]), ("z", 3.0, [1, 1])],
        )]);
        let view = deduce_winners(&t);
        assert_eq!(view.forms[0].winner, 1);
        assert_eq!(view.forms[0].rivals, vec![0, 2]);
        assert!(view.more_than_one_winner);
        assert!(view.global_tie);
        let text = cautionary_note_text("Recursive Constraint Demotion", true);
        assert!(text.contains("Moreover, in at least one case"));
        let caution = multiple_winners_caution(&view).unwrap();
        assert!(caution.contains("some.  \n\nMoreover, for at least one"));
        assert!(caution.contains("first-listed highest-frequency candidate for each"));
    }

    #[test]
    fn all_zero_form_uses_first_candidate() {
        let t = tableau(&[("a", &[("x", 0.0, [0, 1]), ("y", 0.0, [1, 0])])]);
        let view = deduce_winners(&t);
        assert_eq!(view.forms[0].winner, 0);
        assert!(!view.more_than_one_winner);
        assert_eq!(multiple_winners_caution(&view), None);
    }

    #[test]
    fn identical_rival_triggers_subset_problem() {
        let t = tableau(&[("a", &[("x", 1.0, [1, 0]), ("y", 0.0, [1, 0])])]);
        let problems = find_subset_problems(&t);
        assert_eq!(problems.len(), 1);
        assert_eq!(problems[0].kind, SubsetProblemKind::SameViolations);
        let text = subset_problems_text(&t, &problems);
        assert!(text.contains("There's a problem with the constraint set."));
        assert!(text.contains("has exactly the same violations as winning candidate [x]."));
    }

    #[test]
    fn harmonically_bounding_rival_is_reported() {
        let t = tableau(&[("a", &[("x", 1.0, [1, 1]), ("y", 0.0, [0, 1])])]);
        let problems = find_subset_problems(&t);
        assert_eq!(problems.len(), 1);
        assert_eq!(problems[0].kind, SubsetProblemKind::Bounds);
        assert!(
            subset_problems_text(&t, &problems)
                .contains("harmonically bounds winning candidate [x].")
        );
    }

    #[test]
    fn stringency_report_lists_subset_relations() {
        let t = tableau(&[(
            "a",
            &[("x", 1.0, [0, 0]), ("y", 0.0, [1, 1]), ("z", 0.0, [0, 1])],
        )]);
        let report = format_stringency_relations(&t);
        assert!(report.contains("C1\t has a strict subset of the violations of \tC2"));
    }
}
