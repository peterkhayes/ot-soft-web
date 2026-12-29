//! MaxEnt text report. Mirrors VB6 `MyMaxEnt.frm` output
//! (PrintAHeader, PrintMaxentResults, PrintFinalDetails) plus `PrintTableaux.bas`.

use wasm_bindgen::prelude::*;
use crate::maxent::MaxEntResult;
use crate::tableau::Tableau;
use crate::vb6::num::format_single;

#[wasm_bindgen]
impl MaxEntResult {
    /// Format results as text output for download.
    ///
    /// Reproduces the structure of VB6 OTSoft's MaxEnt text output
    /// (DraftOutput.txt), matching the section ordering and formatting of
    /// MyMaxEnt.frm: PrintAHeader, MaxEntCore (sections 1–2), PrintMaxentResults
    /// (section 3), PrintTableaux (section 4), PrintFinalDetails.
    pub fn format_output(&self, tableau: &Tableau, filename: &str, sort_by_weight: bool) -> String {
        let nc = tableau.constraints.len();
        let mut out = String::new();

        // ── Header ──────────────────────────────────────────────────────────
        // Reproduces MyMaxEnt.frm:PrintAHeader → mTmpFile output.
        out.push_str(&format!(
            "Result of Applying Maximum Entropy to {}\n\n\n",
            filename
        ));

        out.push_str(crate::VERSION_STRING);
        out.push_str("\n\n");
        let now = chrono::Local::now();
        out.push_str(&format!(
            "{}\n\n\n",
            now.format("%-m-%-d-%Y, %-I:%M %p")
                .to_string()
                .to_lowercase()
        ));

        // VB6: "For more detailed examination..." note referencing TabbedOutput.txt.
        let file_stem = filename.rsplit_once('.').map_or(filename, |(s, _)| s);
        out.push_str("For more detailed examination of results, please use a spreadsheet program to open the file \n");
        out.push_str(&format!(
            "TabbedOutput.txt, located in the folder FilesFor{}.\n\n\n",
            file_stem
        ));

        // ── Section 1: Constraints and weights ──────────────────────────────
        // Reproduces MaxEntCore → PrintLevel1Header("Constraints and weights").
        // Format: weight right-justified in 8 chars, tab, constraint full name.
        out.push_str("\n1. Constraints and weights\n\n\n");
        for (c_idx, constraint) in tableau.constraints.iter().enumerate() {
            out.push_str(&format!(
                "{:>8}\t{}\n",
                format!("{:.3}", self.weights[c_idx]),
                constraint.full_name()
            ));
        }
        out.push('\n');

        // ── Section 2: Inputs, candidates, frequencies, proportions, probs ──
        // Reproduces MaxEntCore frequency/proportion table via s.PrintTable.
        // Each form produces a sub-table with a header row, a dummy "input" row
        // (VB6 RivalIndex=0), and one row per candidate.
        out.push_str("\n2. Inputs, candidates, input frequencies, input proportions, predicted probabilities\n\n");
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            // Header row
            out.push_str("Inputs  Candidates  Input frequencies  Input proportions  Predicted probabilities\n");

            // VB6 RivalIndex=0 row: input form name, blank candidate, zeros
            out.push_str(&format!(
                "{}  {}  0  0.000  0.000\n",
                form.input, ""
            ));

            // Candidate rows (VB6 RivalIndex=1..N)
            let total_freq: f64 = form.candidates.iter().map(|c| c.frequency).sum();
            for (cand_idx, cand) in form.candidates.iter().enumerate() {
                let obs_prop = if total_freq > 0.0 {
                    cand.frequency / total_freq
                } else {
                    0.0
                };
                let pred_prob = self.predicted_probs
                    .get(form_idx)
                    .and_then(|f| f.get(cand_idx))
                    .copied()
                    .unwrap_or(0.0);
                out.push_str(&format!(
                    "  {}  {}  {:.3}  {:.3}\n",
                    cand.form, format_single(cand.frequency), obs_prop, pred_prob
                ));
            }
            out.push_str("\n\n");
        }

        // Probability of data (VB6: PrintPara with Str(LogProbabilityOfData()))
        out.push_str(&format!("Probability of data = {}\n\n\n", self.log_prob));

        // ── Section 3: Weights Found ─────────────────────────────────────────
        // Reproduces PrintMaxentResults with ThingFound="Weights".
        // Format: weight padded to 10 chars, weight again, 3 spaces, constraint name.
        let constraint_order: Vec<usize> = if sort_by_weight {
            crate::tableau::sorted_indices_descending(&self.weights)
        } else {
            (0..self.weights.len()).collect()
        };

        out.push_str("\n3. Weights Found\n\n");
        for &c_idx in &constraint_order {
            let w = format!("{:.3}", self.weights[c_idx]);
            out.push_str(&format!(
                "{:<10}{w}   {}\n",
                w,
                tableau.constraints[c_idx].full_name()
            ));
        }

        // ── Section 4: Tableaux ──────────────────────────────────────────────
        // Reproduces PrintTableaux: per-form tableaux with harmony, exp(-H),
        // predicted, observed, and constraint violation columns.
        out.push_str("\n4. Tableaux\n\n");
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            let total_freq: f64 = form.candidates.iter().map(|c| c.frequency).sum();

            // Header row
            out.push_str("Input  Candidate  Harmony  exp(-H)  Predicted  Observed");
            for c_idx in 0..nc {
                out.push_str(&format!("  {}", tableau.constraints[c_idx].abbrev()));
            }
            out.push('\n');

            // Weights row (columns 1–6 empty, then weights in constraint columns)
            out.push_str("                                                        ");
            for c_idx in 0..nc {
                let col_w = tableau.constraints[c_idx].abbrev().len().max(5);
                out.push_str(&format!("  {:>width$}", format!("{:.3}", self.weights[c_idx]), width = col_w));
            }
            out.push('\n');

            // Candidate rows
            for (cand_idx, cand) in form.candidates.iter().enumerate() {
                let obs_prop = if total_freq > 0.0 {
                    cand.frequency / total_freq
                } else {
                    0.0
                };
                let pred_prob = self.predicted_probs
                    .get(form_idx)
                    .and_then(|f| f.get(cand_idx))
                    .copied()
                    .unwrap_or(0.0);

                // Compute harmony = dot product of weights and violations
                let harmony: f64 = (0..nc)
                    .map(|c| self.weights[c] * cand.violations[c] as f64)
                    .sum();
                let e_harmony = (-harmony).exp();

                // VB6: Input column only filled for first candidate (RivalIndex=1).
                // In VB6 v2.7 the loop starts at 1 and the If RivalIndex=0 check
                // never fires, so the Input column is always empty.
                out.push_str(&format!(
                    "  {}  {:.3}  {:.3}  {:.3}  {:.3}",
                    cand.form, harmony, e_harmony, pred_prob, obs_prop
                ));

                // Violation columns as asterisks
                for c_idx in 0..nc {
                    let col_w = tableau.constraints[c_idx].abbrev().len().max(5);
                    let v = cand.violations[c_idx];
                    let stars = if v > 0 {
                        "*".repeat(v as usize)
                    } else {
                        String::new()
                    };
                    out.push_str(&format!("  {:>width$}", stars, width = col_w));
                }
                out.push('\n');
            }
            out.push('\n');
        }

        // ── Learning time ────────────────────────────────────────────────────
        // Reproduces PrintFinalDetails.
        out.push_str(&format!(
            "Learning time:  {:.3} minutes\n\n\n",
            self.learning_time_secs / 60.0
        ));

        out
    }
}
