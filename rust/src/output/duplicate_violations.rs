//! The "Candidates with duplicate violations" section (VB6 `HuntForDuplicateViolations`),
//! printed alike by factorial typology and the GLA.

use super::text_print::{SectionCounter, para};
use crate::duplicates::find_duplicate_violations;
use crate::options::DuplicateHandling;
use crate::tableau::Tableau;

/// What VB6 prints after the Yes answer to the duplicate-violations prompt.
const MERGE_ANSWER_TEXT: &str = "User elected to address this problem by amalgamating candidates with a single violation profile PARAinto a single virtual candidate.";
/// What VB6 prints after the No answer.
const IGNORE_ANSWER_TEXT: &str = "User elected to ignore this.";

/// The section for `tableau` as read from the file (empty without duplicates). VB6 asks the
/// user (merge / ignore / exit); the port takes the answer given in `handling` and says so,
/// as VB6 does.
pub(crate) fn duplicate_violations_section(
    tableau: &Tableau,
    handling: DuplicateHandling,
    sections: &mut SectionCounter,
) -> String {
    let duplicates = find_duplicate_violations(tableau);
    let mut out = String::new();
    for (n, dup) in duplicates.iter().enumerate() {
        let form = &tableau.forms[dup.form];
        let lead = if n == 0 {
            out.push_str(&sections.next_header("Candidates with duplicate violations"));
            "There's a problem with the input file. F"
        } else {
            "Moreover, f"
        };
        out.push_str(&para(&format!(
            "{lead}or input #{}, /{}/, this candidate: PARA   [{}] PARAviolates the same constraints, the same number of times, as this candidate:PARA   [{}]",
            dup.form + 1,
            form.input,
            form.candidates[dup.second].form,
            form.candidates[dup.first].form,
        )));
    }
    if !duplicates.is_empty() {
        out.push_str(&para(match handling {
            DuplicateHandling::Merge => MERGE_ANSWER_TEXT,
            DuplicateHandling::Ignore => IGNORE_ANSWER_TEXT,
        }));
    }
    out
}
