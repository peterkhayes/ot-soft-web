//! Notes the classical algorithms print around the ranking: the Cautionary
//! Note about multiple winners, the "problem with the constraint set" report,
//! and the stringency-relations file. Mirrors VB6 `Main.frm`
//! (`DeduceWinnersFromFrequencies`, `CheckSubsetRelations`, `PrintPara`).

use crate::tableau::Tableau;
use crate::winners::{FormWinner, SubsetProblem, SubsetProblemKind, deduce_form_winner};

/// VB6 `PrintPara` for the text file: `PARA` splits the paragraph into lines,
/// whitespace-only lines are dropped, and a blank line follows.
fn para_text(text: &str) -> String {
    let segments: Vec<&str> = text.split("PARA").collect();
    let (last, init) = segments
        .split_last()
        .expect("split yields at least one segment");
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
    format!(
        "<p>{}</p>\n",
        crate::output::classical_html::html_escape(&text.replace("PARA", ""))
    )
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
    cautionary_paragraphs(algorithm_name, global_tie)
        .iter()
        .map(|p| para_text(p))
        .collect()
}

/// HTML "Cautionary Note" section body.
pub fn cautionary_note_html(algorithm_name: &str, global_tie: bool) -> String {
    cautionary_paragraphs(algorithm_name, global_tie)
        .iter()
        .map(|p| para_html(p))
        .collect()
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
            out.push_str(&format!("\n{PROBLEM_TITLE}\n\nF"));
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
            tableau
                .forms
                .iter()
                .flat_map(|f| &f.candidates)
                .map(|cand| i64::from(cand.violations[c]))
                .sum()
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
                let diff = |cand: &crate::tableau::Candidate| {
                    cand.violations[outer] - cand.violations[inner]
                };
                (inner_superset, outer_superset) = narrow(
                    (inner_superset, outer_superset),
                    diff(&form.candidates[view.winner]),
                );
                for &r in &view.rivals {
                    (inner_superset, outer_superset) =
                        narrow((inner_superset, outer_superset), diff(&form.candidates[r]));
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
                Rel::Subset => out.push_str(&format!(
                    "{}\t has a strict subset of the violations of \t{}\n",
                    abbrev(*outer),
                    abbrev(*inner)
                )),
                Rel::Superset => out.push_str(&format!(
                    "{}\t has a strict subset of the violations of \t{}\n",
                    abbrev(*inner),
                    abbrev(*outer)
                )),
                Rel::Same => {}
            }
        }
        out.push('\n');
        for (outer, inner, rel) in &relations {
            if *rel == Rel::Same {
                out.push_str(&format!(
                    "{}\t has exactly the same violations as  \t{}\n",
                    abbrev(*outer),
                    abbrev(*inner)
                ));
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

const FAILURE_RESULT: &str = "There is no ranking of the proposed constraints which yields the correct outputs.  PARAYou can learn more about why the constraints fail by selecting Show How Ranking Was Done from the View menu.";
const FAILURE_HINT_DIAGNOSTICS: &str = "To obtain diagnostic tableaux, try running the program again, first checking the PARADiagnostics if Ranking Fails box.";
const FAILURE_HINT_HOW_RANKED: &str =
    "You can also diagnose by selecting Show How Ranking Was Done from the View menu.";
const DIAGNOSTIC_TABLEAUX_INTRO: &str = "The following tables are provided for diagnosis.  They omit all constraints PARAthat were ranked before the algorithm crashed, and all data that are explained PARAby rankable constraints.  They also exclude all constraints that prefer neither winners nor losers in the remaining data.";

/// Paragraphs of the failure "Result" section body (VB6 `SummarizeRankerResults`,
/// Main.frm:5589-5598); the hints about diagnostics appear only when they are off.
fn ranking_failure_paragraphs(diagnostics: bool) -> Vec<&'static str> {
    let mut paras = vec![FAILURE_RESULT];
    if !diagnostics {
        paras.extend([FAILURE_HINT_DIAGNOSTICS, FAILURE_HINT_HOW_RANKED]);
    }
    paras
}

/// Plain-text body of the "Result" section when no ranking exists. VB6 prints an extra
/// blank line (`Print #mTmpFile,`) before the hints.
pub fn ranking_failure_text(diagnostics: bool) -> String {
    let paras = ranking_failure_paragraphs(diagnostics);
    let mut out = para_text(paras[0]);
    if !diagnostics {
        out.push('\n');
    }
    out.extend(paras[1..].iter().map(|p| para_text(p)));
    out
}

/// HTML body of the "Result" section when no ranking exists.
pub fn ranking_failure_html(diagnostics: bool) -> String {
    ranking_failure_paragraphs(diagnostics)
        .iter()
        .map(|p| para_html(p))
        .collect()
}

/// Intro paragraph of the "Diagnostic Tableaux" section (text).
pub fn diagnostic_tableaux_intro_text() -> String {
    para_text(DIAGNOSTIC_TABLEAUX_INTRO)
}

/// Intro paragraph of the "Diagnostic Tableaux" section (HTML).
pub fn diagnostic_tableaux_intro_html() -> String {
    para_html(DIAGNOSTIC_TABLEAUX_INTRO)
}

/// `PrepareMiniTableaux`: the paragraph under the "Mini-Tableaux" heading.
pub(crate) const MINI_TABLEAUX_INTRO: &str = "The following small tableaux may be useful in presenting ranking arguments. \
     PARAThey include all winner-rival comparisons in which there is just one \
     PARAwinner-preferring constraint and at least one loser-preferring constraint.  \
     PARAConstraints not violated by either candidate are omitted.";

/// `PrepareMiniTableaux` (Fred.bas:604) when no winner-rival pair qualifies; `PARA` marks line
/// breaks for `text_print::para`.
pub(crate) const NO_MINI_TABLEAUX_MESSAGE: &str = "No such tableaux could be created.  You may wish to remedy this \
     PARAby adding more candidates to your input file.";

/// `FindUnnecessaryConstraints` (Main.frm:6150-6156), for `para`. In the HTML file `PARA` just
/// vanishes, which runs two pairs of words together ("theremoval"); reproduced.
pub(crate) const MASS_DELETION_POSSIBLE: &str = "A check has determined that the grammar will still work even if the \
     PARAconstraints marked above as unnecessary are removed en masse.";
pub(crate) const MASS_DELETION_IMPOSSIBLE: &str = "A check has determined that, although the grammar will still work with the\
     PARAremoval of ANY ONE of the constraints marked above as unnecessary, the\
     PARAgrammar will NOT work if they are removed en masse.";
