//! MaxEnt text report. Mirrors VB6 `MyMaxEnt.frm` output
//! (PrintAHeader, QuickiePrintout, PrintMaxentResults, PrintFinalDetails)
//! plus the `PrintTableaux` routine of the same file, and the progress box
//! (`MaxEntReportProgress`).

use super::text_print::{
    LEARNING, PROGRESS_NAME_GAP, PROGRESS_VALUE_WIDTH, SectionCounter, centered_text_table,
    nice_date_time_now, para,
};
use crate::maxent::{MaxEntProgress, MaxEntResult, harmony};
use crate::tableau::{Constraint, InputForm, Tableau};
use crate::vb6::num::{cstr_single, format_fixed, print_long, str_single};
use wasm_bindgen::prelude::*;

/// Largest `txtDecimalPlaces` value `NDecimalPlaces` formats with `Format`.
const MAX_FORMAT_DECIMAL_PLACES: i32 = 10;
/// `RightJustifiedFill` width of the weights in section 1.
const SECTION1_WEIGHT_WIDTH: usize = 8;
/// `FillStringTo` width of the weights in section 3.
const SECTION3_WEIGHT_WIDTH: usize = 10;
/// `RightJustifiedFill` width of the input proportions in section 2.
const PROPORTION_WIDTH: usize = 10;
/// Gap between the weight and the constraint name in section 3.
const SECTION3_NAME_GAP: &str = "   ";

/// VB6 `NDecimalPlaces`: `Format(x, "##,##0.000")` with `places` decimals, or `Str` when the
/// setting is outside 0..=10; trimmed.
fn nd(value: f32, decimal_places: i32) -> String {
    if (0..=MAX_FORMAT_DECIMAL_PLACES).contains(&decimal_places) {
        format_fixed(value, decimal_places as usize)
    } else {
        str_single(value).trim().to_string()
    }
}

/// VB6 `RightJustifiedFill`: pad on the left to `width`.
fn right_justified(text: &str, width: usize) -> String {
    format!("{text:>width$}")
}

/// VB6 `FillStringTo`: pad on the right to `width`.
fn fill_to(text: &str, width: usize) -> String {
    format!("{text:<width$}")
}

fn row<const N: usize>(cells: [String; N]) -> Vec<String> {
    cells.into_iter().collect()
}

impl MaxEntResult {
    fn nd(&self, value: f64) -> String {
        nd(value as f32, self.decimal_places)
    }

    /// `PrintAHeader` (the draft-output part).
    fn format_header(filename: &str) -> String {
        let file_stem = filename.rsplit_once('.').map_or(filename, |(s, _)| s);
        let mut out = format!("Result of Applying Maximum Entropy to {filename}\n\n\n");
        out.push_str(&para(crate::VERSION_STRING));
        out.push_str(&para(&nice_date_time_now()));
        out.push('\n');
        out.push_str(&para(&format!(
            "For more detailed examination of results, please use a spreadsheet program to open the file \
             PARATabbedOutput.txt, located in the folder FilesFor{file_stem}."
        )));
        out
    }

    /// `QuickiePrintout`, first part: constraints and weights.
    fn format_constraints_and_weights(
        &self,
        tableau: &Tableau,
        sections: &mut SectionCounter,
    ) -> String {
        let mut out = sections.next_header("Constraints and weights");
        out.push('\n');
        for (c_idx, constraint) in tableau.constraints.iter().enumerate() {
            out.push_str(&format!(
                "{}\t{}\n",
                right_justified(&self.nd(self.weights[c_idx]), SECTION1_WEIGHT_WIDTH),
                constraint.full_name()
            ));
        }
        out.push('\n');
        out
    }

    /// `QuickiePrintout`, second part: one table per input. VB6 prints the "winner" slot
    /// (`RivalIndex = 0`, which the file reader leaves empty) as the input's first row.
    fn format_candidate_table(&self, tableau: &Tableau, sections: &mut SectionCounter) -> String {
        let mut out = sections.next_header(
            "Inputs, candidates, input frequencies, input proportions, predicted probabilities",
        );
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            let total_frequency = form
                .candidates
                .iter()
                .fold(0.0f32, |t, c| (f64::from(t) + c.frequency) as f32);
            let mut rows = vec![row([
                "Inputs".to_string(),
                "Candidates".to_string(),
                "Input frequencies".to_string(),
                "Input proportions".to_string(),
                "Predicted probabilities".to_string(),
            ])];
            rows.push(row([
                form.input.clone(),
                String::new(),
                cstr_single(0.0),
                right_justified(&self.nd(0.0), PROPORTION_WIDTH),
                self.nd(0.0),
            ]));
            for (cand_idx, cand) in form.candidates.iter().enumerate() {
                let observed = if total_frequency == 0.0 {
                    0.0
                } else {
                    (cand.frequency / f64::from(total_frequency)) as f32
                };
                rows.push(row([
                    String::new(),
                    cand.form.clone(),
                    cstr_single(cand.frequency as f32),
                    right_justified(&self.nd(f64::from(observed)), PROPORTION_WIDTH),
                    self.nd(self.predicted_probs[form_idx][cand_idx]),
                ]));
            }
            out.push_str(&centered_text_table(&rows));
            out.push('\n');
        }
        out.push_str(&para(&format!(
            "Probability of data = {}",
            str_single(self.log_prob as f32)
        )));
        out
    }

    /// `PrintMaxentResults` (text file part).
    fn format_weights_found(
        &self,
        tableau: &Tableau,
        order: &[usize],
        sections: &mut SectionCounter,
    ) -> String {
        let mut out = sections.next_header("Weights Found");
        for &c_idx in order {
            let weight = self.nd(self.weights[c_idx]);
            out.push_str(&format!(
                "{}{weight}{SECTION3_NAME_GAP}{}\n",
                fill_to(&weight, SECTION3_WEIGHT_WIDTH),
                tableau.constraints[c_idx].full_name()
            ));
        }
        out
    }

    /// The `PrintTableaux` routine of `MyMaxEnt.frm`.
    fn format_tableaux(
        &self,
        tableau: &Tableau,
        order: &[usize],
        sections: &mut SectionCounter,
    ) -> String {
        let mut out = sections.next_header("Tableaux");
        let weights: Vec<f32> = self.weights.iter().map(|&w| w as f32).collect();
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            out.push_str(&self.format_tableau(
                form_idx,
                form,
                &tableau.constraints,
                order,
                &weights,
            ));
        }
        out
    }

    fn format_tableau(
        &self,
        form_idx: usize,
        form: &InputForm,
        constraints: &[Constraint],
        order: &[usize],
        weights: &[f32],
    ) -> String {
        let total_frequency = form
            .candidates
            .iter()
            .fold(0.0f32, |t, c| (f64::from(t) + c.frequency) as f32);
        let mut header: Vec<String> = [
            "Input",
            "Candidate",
            "Harmony",
            "exp(-H)",
            "Predicted",
            "Observed",
        ]
        .map(String::from)
        .into();
        header.extend(order.iter().map(|&c| constraints[c].abbrev()));
        let mut weight_row = vec![String::new(); 6];
        weight_row.extend(order.iter().map(|&c| self.nd(self.weights[c])));
        let mut rows = vec![header, weight_row];

        for (cand_idx, cand) in form.candidates.iter().enumerate() {
            let observed = if total_frequency == 0.0 {
                0.0
            } else {
                (cand.frequency / f64::from(total_frequency)) as f32
            };
            let mut cells = vec![
                String::new(),
                cand.form.clone(),
                nd(harmony(weights, &cand.violations), self.decimal_places),
                self.nd(self.e_harmony[form_idx][cand_idx]),
                self.nd(self.predicted_probs[form_idx][cand_idx]),
                nd(observed, self.decimal_places),
            ];
            cells.extend(
                order
                    .iter()
                    .map(|&c| "*".repeat(cand.violations[c].max(0) as usize)),
            );
            rows.push(cells);
        }
        centered_text_table(&rows)
    }
}

#[wasm_bindgen]
impl MaxEntResult {
    /// Format results as text output for download.
    ///
    /// Reproduces VB6 OTSoft's MaxEnt DraftOutput.txt: PrintAHeader, QuickiePrintout
    /// (sections 1-2), PrintMaxentResults (section 3), PrintTableaux (section 4),
    /// PrintFinalDetails. VB6 never sorts constraints (the code is commented out);
    /// `sort_by_weight` is a non-VB6 option that orders sections 3 and 4 by weight.
    pub fn format_output(&self, tableau: &Tableau, filename: &str, sort_by_weight: bool) -> String {
        let order: Vec<usize> = if sort_by_weight {
            crate::tableau::sorted_indices_descending(&self.weights)
        } else {
            (0..self.weights.len()).collect()
        };
        let mut sections = SectionCounter::default();
        let mut out = Self::format_header(filename);
        out.push_str(&self.format_constraints_and_weights(tableau, &mut sections));
        out.push_str(&self.format_candidate_table(tableau, &mut sections));
        out.push_str(&self.format_weights_found(tableau, &order, &mut sections));
        out.push_str(&self.format_tableaux(tableau, &order, &mut sections));
        // PrintFinalDetails
        out.push_str(&para(&format!(
            "Learning time:  {} minutes",
            self.nd(self.learning_time_secs / 60.0)
        )));
        out.push('\n');
        out
    }
}

/// VB6 `MaxEntReportProgress` (`MyMaxEnt.frm:1326`): the progress box as of the last report,
/// or "Learning..." before the first (VB6 reports every `mReportInterval` iterations).
pub(crate) fn progress_text(
    progress: Option<&MaxEntProgress>,
    decimal_places: i32,
    tableau: &Tableau,
) -> String {
    let Some(progress) = progress else {
        return format!("{LEARNING}\n");
    };
    let objective_label = if progress.using_prior {
        "Objective function:  "
    } else {
        "Log probability of data:  "
    };
    let mut out = format!(
        "Completed learning cycle #{}\n\n{objective_label}{}\n\nSlope of gradient:  {}\n\nCurrent weights:\n",
        print_long(progress.iteration as i64),
        nd(progress.objective, decimal_places),
        str_single(progress.slope).trim(),
    );
    for (&weight, constraint) in progress.weights.iter().zip(&tableau.constraints) {
        out.push_str(&format!(
            "{}{PROGRESS_NAME_GAP}{}\n",
            right_justified(&nd(weight, decimal_places), PROGRESS_VALUE_WIDTH),
            constraint.abbrev()
        ));
    }
    // Five more bare `Print`s.
    out.push_str("\n\n\n\n\n");
    out
}
