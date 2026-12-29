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
        rivals: (0..form.candidates.len()).filter(|&i| i != winner).collect(),
        positive_count,
        tie,
    }
}

/// Port of `DeduceWinnersFromFrequencies` over all forms.
pub fn deduce_winners(tableau: &Tableau) -> WinnerRivalView {
    let forms: Vec<FormWinner> = tableau.forms.iter().map(deduce_form_winner).collect();
    let more_than_one_winner = forms.iter().any(|f| f.positive_count > 1);
    let global_tie = forms.iter().any(|f| f.tie);
    WinnerRivalView { forms, more_than_one_winner, global_tie }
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

/// VB6 `PrintPara` for the text file: `PARA` splits the paragraph into lines,
/// whitespace-only lines are dropped, and a blank line follows.
fn para_text(text: &str) -> String {
    let segments: Vec<&str> = text.split("PARA").collect();
    let (last, init) = segments.split_last().expect("split yields at least one segment");
    let mut out = String::new();
    for seg in init.iter().filter(|s| !s.trim().is_empty()) {
        out.push_str(seg);
        out.push('\n');
    }
    if !last.trim().is_empty() {
        out.push_str(last);
    }
    out.push_str("\n\n");
    out
}

/// VB6 `PrintPara` for HTML: `PARA` removed, wrapped in a paragraph.
fn para_html(text: &str) -> String {
    format!("<p>{}</p>\n", crate::output::classical_html::html_escape(&text.replace("PARA", "")))
}

/// Text of the "Cautionary Note" section body (after the numbered header) VB6
/// prints from `SummarizeRankerResults` when an input has several winners.
const CAUTION_BASIC: &str = "assumes that for each input, PARAthere is only one winning candidate.  However, your input file included PARAmultiple winners. PARAFor purposes of ranking, OTSoft adopted the highest frequency candidate as PARAthe single \"winner\".";
const CAUTION_TIE: &str = "Moreover, in at least one case, two candidate were tied for the highest PARAfrequency. OTSoft selected the first of these as the winner for purposes PARAof computation.";
const CAUTION_CLOSING: &str = "Unless this is actually what you want to have happen, you may find it PARAbetter to use a stochastic algorithm (GLA, MaxEnt, NHG) instead.";

fn cautionary_paragraphs(algorithm_name: &str, global_tie: bool) -> Vec<String> {
    let mut paras = vec![format!("The {algorithm_name} algorithm {CAUTION_BASIC}")];
    if global_tie {
        paras.push(CAUTION_TIE.to_string());
    }
    paras.push(CAUTION_CLOSING.to_string());
    paras
}

/// Plain-text "Cautionary Note" section body (VB6 `SummarizeRankerResults`).
pub fn cautionary_note_text(algorithm_name: &str, global_tie: bool) -> String {
    cautionary_paragraphs(algorithm_name, global_tie).iter().map(|p| para_text(p)).collect()
}

/// HTML "Cautionary Note" section body.
pub fn cautionary_note_html(algorithm_name: &str, global_tie: bool) -> String {
    cautionary_paragraphs(algorithm_name, global_tie).iter().map(|p| para_html(p)).collect()
}

const PROBLEM_TITLE: &str = "There's a problem with the constraint set.";
const PROBLEM_CLOSING: &str = "Therefore, a grammar with just these constraints won't work.";

fn problem_relation(kind: SubsetProblemKind) -> &'static str {
    match kind {
        SubsetProblemKind::SameViolations => "has exactly the same violations as",
        SubsetProblemKind::Bounds => "harmonically bounds",
    }
}

/// Text VB6 prints to the plain-text file from `CheckSubsetRelations` when it
/// fires (problems non-empty). Starts with a blank line, as VB6 does.
pub fn subset_problems_text(tableau: &Tableau, problems: &[SubsetProblem]) -> String {
    let mut out = String::new();
    for (i, p) in problems.iter().enumerate() {
        let form = &tableau.forms[p.form_index];
        let winner = &form.candidates[form.winner_index()];
        let rival = &form.candidates[p.rival_index];
        if i == 0 {
            // The header already ends with the blank lines VB6 prints before the title.
            out.push_str(&format!("{PROBLEM_TITLE}\n\nF"));
        } else {
            out.push('\n');
            out.push_str("Moreover, f");
        }
        // VB6 ends the line after the rival, then prints the relation on the next line.
        out.push_str(&format!(
            "or input #{}, /{}/, losing candidate [{}]\n{} winning candidate [{}].\n",
            p.form_index + 1,
            form.input,
            rival.form,
            problem_relation(p.kind),
            winner.form,
        ));
    }
    out.push_str(&para_text(""));
    out.push_str(&para_text(PROBLEM_CLOSING));
    out
}

/// HTML counterpart of [`subset_problems_text`].
pub fn subset_problems_html(tableau: &Tableau, problems: &[SubsetProblem]) -> String {
    use crate::output::classical_html::html_escape;
    let mut out = String::new();
    out.push_str(&format!("<p class=\"failure\">{PROBLEM_TITLE}</p>\n"));
    for (i, p) in problems.iter().enumerate() {
        let form = &tableau.forms[p.form_index];
        let winner = &form.candidates[form.winner_index()];
        let rival = &form.candidates[p.rival_index];
        out.push_str(&format!(
            "<p>{}or input #{}, /{}/, losing candidate [{}] {} winning candidate [{}].</p>\n",
            if i == 0 { "F" } else { "Moreover, f" },
            p.form_index + 1,
            html_escape(&form.input),
            html_escape(&rival.form),
            problem_relation(p.kind),
            html_escape(&winner.form),
        ));
    }
    out.push_str(&para_html(PROBLEM_CLOSING));
    out
}

/// Port of the second half of `CheckSubsetRelations`: the content of
/// `StringencyRelationsAmongContraintsFor<file>.txt`. VB6 writes this file on
/// every RCD/BCD/LFCD ranking run, whether or not the subset check fires.
pub fn format_stringency_relations(tableau: &Tableau) -> String {
    let nc = tableau.constraints.len();
    let abbrev = |c: usize| tableau.constraints[c].abbrev();
    let views: Vec<FormWinner> = tableau.forms.iter().map(deduce_form_winner).collect();

    // Total violations per constraint over winners and rivals (i.e. all candidates).
    let total: Vec<i64> = (0..nc)
        .map(|c| {
            tableau.forms.iter().flat_map(|f| &f.candidates).map(|cand| i64::from(cand.violations[c])).sum()
        })
        .collect();
    let vacuous_present = total.contains(&0);

    #[derive(PartialEq)]
    enum Rel {
        Same,
        Superset,
        Subset,
    }
    let mut relations: Vec<(usize, usize, Rel)> = Vec::new();
    for outer in (0..nc).filter(|&c| total[c] > 0) {
        for inner in (outer + 1..nc).filter(|&c| total[c] > 0) {
            let mut inner_superset = true;
            let mut outer_superset = true;
            let mut found_nothing = false;
            'forms: for (form, view) in tableau.forms.iter().zip(&views) {
                let diff = |cand: &crate::tableau::Candidate| cand.violations[outer] - cand.violations[inner];
                (inner_superset, outer_superset) = narrow((inner_superset, outer_superset), diff(&form.candidates[view.winner]));
                for &r in &view.rivals {
                    (inner_superset, outer_superset) = narrow((inner_superset, outer_superset), diff(&form.candidates[r]));
                    // VB6 only exits early from inside the rival loop.
                    if !inner_superset && !outer_superset {
                        found_nothing = true;
                        break 'forms;
                    }
                }
            }
            if found_nothing {
                continue;
            }
            let rel = match (inner_superset, outer_superset) {
                (true, true) => Rel::Same,
                (false, true) => Rel::Superset,
                _ => Rel::Subset,
            };
            relations.push((outer, inner, rel));
        }
    }

    let mut out = String::new();
    out.push_str("The following constraints show a stringency relationship -- not necessarily a logical one, but in the data given.\n\n");
    if vacuous_present {
        out.push_str("The following constraints are never violated (and are ignored in the listing below).\n");
        for c in (0..nc).filter(|&c| total[c] == 0) {
            out.push_str(&format!("{}\n", abbrev(c)));
        }
        out.push('\n');
    }
    if relations.is_empty() {
        out.push_str(if vacuous_present {
            "(No such constraint pairs were found, other than vacuous ones.)\n"
        } else {
            "(No such constraint pairs were found.)\n"
        });
    } else {
        for (outer, inner, rel) in &relations {
            match rel {
                Rel::Subset => out.push_str(&format!("{}\t has a strict subset of the violations of \t{}\n", abbrev(*outer), abbrev(*inner))),
                Rel::Superset => out.push_str(&format!("{}\t has a strict subset of the violations of \t{}\n", abbrev(*inner), abbrev(*outer))),
                Rel::Same => {}
            }
        }
        out.push('\n');
        for (outer, inner, rel) in &relations {
            if *rel == Rel::Same {
                out.push_str(&format!("{}\t has exactly the same violations as  \t{}\n", abbrev(*outer), abbrev(*inner)));
            }
        }
    }
    out
}

/// One step of the superset bookkeeping in `CheckSubsetRelations`:
/// a positive difference falsifies "inner is a superset of outer", a negative
/// one falsifies "outer is a superset of inner". Flags are `(inner, outer)`.
fn narrow((inner, outer): (bool, bool), diff: i32) -> (bool, bool) {
    match diff.cmp(&0) {
        std::cmp::Ordering::Greater => (false, outer),
        std::cmp::Ordering::Less => (inner, false),
        std::cmp::Ordering::Equal => (inner, outer),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Build a two-constraint tableau from `(input, [(candidate, freq, [viols])])`.
    fn tableau(rows: &[(&str, &[(&str, f64, [i32; 2])])]) -> Tableau {
        let mut text = String::from("\t\t\tC1\tC2\n");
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
        let t = tableau(&[("a", &[("x", 1.0, [0, 1]), ("y", 3.0, [1, 0]), ("z", 3.0, [1, 1])])]);
        let view = deduce_winners(&t);
        assert_eq!(view.forms[0].winner, 1);
        assert_eq!(view.forms[0].rivals, vec![0, 2]);
        assert!(view.more_than_one_winner);
        assert!(view.global_tie);
        let text = cautionary_note_text("Recursive Constraint Demotion", true);
        assert!(text.contains("Moreover, in at least one case"));
    }

    #[test]
    fn all_zero_form_uses_first_candidate() {
        let t = tableau(&[("a", &[("x", 0.0, [0, 1]), ("y", 0.0, [1, 0])])]);
        let view = deduce_winners(&t);
        assert_eq!(view.forms[0].winner, 0);
        assert!(!view.more_than_one_winner);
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
        assert!(subset_problems_text(&t, &problems).contains("harmonically bounds winning candidate [x]."));
    }

    #[test]
    fn stringency_report_lists_subset_relations() {
        let t = tableau(&[("a", &[("x", 1.0, [0, 0]), ("y", 0.0, [1, 1]), ("z", 0.0, [0, 1])])]);
        let report = format_stringency_relations(&t);
        assert!(report.contains("C1\t has a strict subset of the violations of \tC2"));
    }
}
