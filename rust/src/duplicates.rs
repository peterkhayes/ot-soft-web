//! Candidates of one input with identical violations: VB6 `HuntForDuplicateViolations` and
//! `AmalgamateCandidates`, shared by factorial typology (`FactorialTypology.bas:575`, `:643`)
//! and the GLA (`boersma.frm:1731`, `:1799`). The report section is in
//! `output/duplicate_violations.rs`.

use crate::tableau::{Candidate, Tableau};

/// Two candidates of one input with identical violation profiles. Indices are 0-based;
/// `first < second`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct DuplicateViolations {
    pub form: usize,
    pub first: usize,
    pub second: usize,
}

/// The MsgBox of `HuntForDuplicateViolations`. VB6 asks Yes (merge), No (ignore) or Cancel
/// (exit); the port takes the answer from the options, so the text is a warning.
const DUPLICATE_VIOLATIONS_PROMPT: &str = "There are candidates for the same input that have exactly the same violations.  This usually produces unreliable results. \
     Pick Yes to deal with this by merging the duplicates into a single virtual candidate, No to proceed without merging, and Cancel to exit OTSoft.";

/// Separator `AmalgamateCandidates` puts between the names of merged candidates.
const AMALGAMATION_SEPARATOR: &str = " & ";

/// What a merged candidate's frequency is (the two VB6 `AmalgamateCandidates` differ).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum MergedFrequency {
    /// Factorial typology: the first duplicate's; the others' are lost.
    KeepFirst,
    /// GLA: the sum over the duplicates.
    Sum,
}

/// The prompt VB6 shows if the tableau has duplicates, as a list of warnings.
pub(crate) fn duplicate_violations_warning(tableau: &Tableau) -> Vec<String> {
    if find_duplicate_violations(tableau).is_empty() {
        Vec::new()
    } else {
        vec![DUPLICATE_VIOLATIONS_PROMPT.to_string()]
    }
}

/// All duplicate-violation pairs, in the order VB6 reports them.
pub(crate) fn find_duplicate_violations(tableau: &Tableau) -> Vec<DuplicateViolations> {
    tableau
        .forms
        .iter()
        .enumerate()
        .flat_map(|(form, f)| {
            let n = f.candidates.len();
            (0..n).flat_map(move |first| {
                (first + 1..n)
                    .filter(move |&second| {
                        f.candidates[first].violations == f.candidates[second].violations
                    })
                    .map(move |second| DuplicateViolations {
                        form,
                        first,
                        second,
                    })
            })
        })
        .collect()
}

impl Tableau {
    /// `AmalgamateCandidates`: for each input, a candidate whose violations equal those of
    /// an earlier kept candidate is folded into it, extending its name with ` & <name>`.
    /// Unlike VB6, which runs this only after `HuntForDuplicateViolations` found a duplicate,
    /// it is a no-op when there are none.
    pub(crate) fn amalgamated(&self, frequency: MergedFrequency) -> Tableau {
        let mut merged = self.clone();
        for form in &mut merged.forms {
            let mut kept: Vec<Candidate> = Vec::new();
            for candidate in std::mem::take(&mut form.candidates) {
                match kept
                    .iter_mut()
                    .find(|k| k.violations == candidate.violations)
                {
                    Some(existing) => {
                        existing.form.push_str(AMALGAMATION_SEPARATOR);
                        existing.form.push_str(&candidate.form);
                        match frequency {
                            MergedFrequency::KeepFirst => {}
                            MergedFrequency::Sum => existing.frequency += candidate.frequency,
                        }
                    }
                    None => kept.push(candidate),
                }
            }
            // VB6 sums in Double, then stores the total in a Single array.
            for candidate in &mut kept {
                candidate.frequency = f64::from(candidate.frequency as f32);
            }
            form.candidates = kept;
        }
        merged
    }
}
