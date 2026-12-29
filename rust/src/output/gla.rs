//! GLA text reports: the main results file, pairwise ranking probability
//! tables, and `CollateRuns.txt` records. Mirrors VB6 `boersma.frm`
//! (output routines, `PrintPairwiseRankingProbabilities`, `MultipleRuns`).

use wasm_bindgen::prelude::*;
use crate::gla::GlaResult;
use crate::tableau::Tableau;
use crate::learning::likelihood::ZERO_PROBABILITY_CAUTION;
use crate::vb6::num::format_single;

#[wasm_bindgen]
impl GlaResult {
    /// Contents of the `MostRecentRankingValues.txt` VB6 saves after a run, for use as the
    /// next run's initial values (`boersma.frm:3623-3626`): abbreviation, tab, value.
    pub fn most_recent_ranking_values(&self, tableau: &Tableau) -> String {
        tableau.constraints.iter().enumerate()
            .map(|(c, constraint)| format!("{}\t{}\n", constraint.abbrev(), self.ranking_values[c]))
            .collect()
    }

    /// Format results as text output for download.
    /// Reproduces the structure of OTSoft's GLA text output.
    pub fn format_output(&self, tableau: &Tableau, filename: &str) -> String {
        let mut out = String::new();
        let mode_name = if self.maxent_mode {
            "GLA-MaxEnt"
        } else {
            "GLA-Stochastic OT"
        };
        let value_label = if self.maxent_mode { "Weights" } else { "Ranking Values" };

        // Header
        out.push_str(&format!(
            "Result of Applying {} to {}\n\n\n",
            mode_name, filename
        ));

        let now = chrono::Local::now();
        out.push_str(&format!(
            "{}\n\n",
            now.format("%-m-%-d-%Y, %-I:%M %p")
                .to_string()
                .to_lowercase()
        ));
        out.push_str(crate::VERSION_STRING);
        out.push_str("\n\n\n");

        // Parameters
        out.push_str("Parameters:\n");
        out.push_str(&self.schedule_description);
        out.push_str(&format!("   Times to test grammar: {}\n", self.test_trials));
        if self.maxent_mode && self.gaussian_prior {
            out.push_str("   A Gaussian prior for MaxEnt learning was in effect.\n");
            out.push_str("   Constraint\tMu\tSigma\n");
            for (c, constraint) in tableau.constraints.iter().enumerate() {
                out.push_str(&format!("   {}\t{}\t{}\n", constraint.abbrev(), self.prior_mu[c], self.prior_sigma[c]));
            }
        }
        if !self.maxent_mode && self.magri_update_rule {
            out.push_str("   The Magri update rule was employed.\n");
        }
        if !self.apriori.is_empty() {
            out.push_str(&format!(
                "   A priori rankings in effect (minimum gap: {}).\n",
                self.apriori_gap
            ));
        }
        out.push_str("\n\n");

        // Section 1: Ranking Values / Weights Found (original constraint order)
        // VB6 PrintGLAResults: uses FourDecPlaces (##,##0.0000)
        out.push_str(&format!("1. {} Found\n\n", value_label));
        for (c_idx, constraint) in tableau.constraints.iter().enumerate() {
            out.push_str(&format!(
                "   {:<42}{:.4}\n",
                constraint.full_name(),
                self.ranking_values[c_idx]
            ));
        }
        out.push('\n');
        out.push_str(&format!(
            "   Log likelihood of data: {:.6}\n",
            self.log_likelihood
        ));
        if self.zero_probability_warning {
            out.push_str(&format!("   {ZERO_PROBABILITY_CAUTION}\n"));
        }
        out.push_str("\n\n");

        // Section 2: Matchup to Input Frequencies
        // Reproduces VB6 GLATestGrammar print section.
        // VB6 shows proportions (0–1) with 4 decimal places, plus raw counts.
        out.push_str("2. Matchup to Input Frequencies\n\n");
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            let total_freq: f64 = form.candidates.iter().map(|c| c.frequency).sum();
            out.push_str(&format!("/{}/\n", form.input));

            let max_cand_width = form.candidates.iter()
                .map(|c| c.form.len())
                .max()
                .unwrap_or(0)
                .max(2);

            // Column headers depend on mode
            // VB6 StochasticOT: "Input Fr. Gen Fr.  Input #     Gen. #"
            // VB6 MaxEnt:       "Input Fr.  P     Input #"
            if self.maxent_mode {
                out.push_str(&format!(
                    "  {:<width$}  {:>10}  {:>10}  {:>8}\n",
                    "", "Input Fr.", "Prob", "Input #",
                    width = max_cand_width
                ));
            } else {
                out.push_str(&format!(
                    "  {:<width$}  {:>10}  {:>10}  {:>8}  {:>8}\n",
                    "", "Input Fr.", "Gen Fr.", "Input #", "Gen. #",
                    width = max_cand_width
                ));
            }

            for (cand_idx, cand) in form.candidates.iter().enumerate() {
                let obs_prop = if total_freq > 0.0 {
                    cand.frequency / total_freq
                } else {
                    0.0
                };
                let gen_prop = self.test_probs
                    .get(form_idx)
                    .and_then(|f| f.get(cand_idx))
                    .copied()
                    .unwrap_or(0.0);
                let actual_share = self.actual_frequency_share.get(form_idx).and_then(|f| f.get(cand_idx)).copied().unwrap_or(0);
                let actual_per_input: usize = self.actual_frequency_share.get(form_idx).map_or(0, |f| f.iter().sum());
                let marker = if cand.frequency > 0.0 { ">" } else { " " };

                if self.maxent_mode {
                    out.push_str(&format!(
                        "  {}{:<width$}  {:>10.4}  {:>10.4}  {:>8}\n",
                        marker, cand.form, obs_prop, gen_prop, actual_share,
                        width = max_cand_width
                    ));
                } else {
                    // Generated number = proportion × test_trials
                    let gen_count = (gen_prop * self.test_trials as f64).round() as usize;
                    // VB6 also prints actual share / actual per input (4 places) as a 5th column.
                    let share_col = if actual_per_input > 0 {
                        format!("  {:>10.4}", actual_share as f64 / actual_per_input as f64)
                    } else {
                        String::new()
                    };
                    out.push_str(&format!(
                        "  {}{:<width$}  {:>10.4}  {:>10.4}  {:>8}  {:>8}{}\n",
                        marker, cand.form, obs_prop, gen_prop, actual_share, gen_count, share_col,
                        width = max_cand_width
                    ));
                }
            }
            out.push('\n');
        }

        let mut section_num = 2;

        // Section 3 (Stochastic OT only): Testing the Grammar: Details
        // Reproduces VB6 boersma.frm:GLATestGrammar (lines 4167-4177).
        if !self.maxent_mode {
            section_num += 1;
            out.push_str(&format!("{}. Testing the Grammar: Details\n\n", section_num));
            out.push_str(&format!(
                "The grammar was tested for {} cycles.\n",
                self.test_trials
            ));
            if self.total_rivals > 0 {
                out.push_str(&format!(
                    "Average error per candidate: {:.3} percent\n",
                    100.0 * self.error_term / self.total_rivals as f64
                ));
            }
            out.push_str(&format!(
                "Learning time: {:.3} minutes\n",
                self.learning_time_secs / 60.0
            ));
            if self.negative_weights_ok {
                out.push_str("Negative weights were permitted.\n");
            } else {
                out.push_str("Negative weights were not permitted.\n");
            }
            out.push_str("\n\n");
        }

        // Sorted ranking values / weights
        // VB6 PrintGLAResults: uses FourDecPlaces (##,##0.0000)
        section_num += 1;
        out.push_str(&format!("{}. {} (sorted)\n\n", section_num, value_label));
        let sorted = crate::tableau::sorted_indices_descending(&self.ranking_values);
        for &c_idx in &sorted {
            out.push_str(&format!(
                "   {:<42}{:.4}\n",
                tableau.constraints[c_idx].full_name(),
                self.ranking_values[c_idx]
            ));
        }

        // Pairwise ranking probabilities (Stochastic OT only)
        if !self.maxent_mode {
            section_num += 1;
            out.push_str("\n\n");
            out.push_str(&self.format_pairwise_probabilities(tableau, section_num));
        }

        // Active Constraints
        // Reproduces VB6 boersma.frm:PrintActiveConstraints.
        // Lists constraints in sorted order with "Active" or "Inactive" status.
        {
            section_num += 1;
            let sorted = crate::tableau::sorted_indices_descending(&self.ranking_values);
            let name_width = tableau.constraints.iter()
                .map(|c| c.full_name().len())
                .max()
                .unwrap_or(10)
                .max(10);
            out.push_str(&format!("\n\n{section_num}. Active Constraints\n\n"));
            out.push_str("A constraint is active if it causes the winning candidate to defeat a rival\nin at least one competition.\n\n");
            out.push_str(&format!("   {:<width$}  Status\n", "Constraint", width = name_width));
            for &c_idx in &sorted {
                let status = if self.active_constraints.get(c_idx).copied().unwrap_or(false) {
                    "Active"
                } else {
                    "Inactive"
                };
                out.push_str(&format!(
                    "   {:<width$}  {}\n",
                    tableau.constraints[c_idx].full_name(),
                    status,
                    width = name_width
                ));
            }
        }

        // A priori rankings (if any)
        // Reproduces VB6 Main.frm:PrintOutTheAprioriRankings
        if !self.apriori.is_empty() {
            let nc = tableau.constraints.len();
            let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();

            section_num += 1;
            out.push_str(&format!("\n\n{section_num}. A Priori Rankings\n\n"));
            out.push_str("In the following table, \"yes\" means that the constraint of the indicated\n");
            out.push_str("row was marked a priori to dominate the constraint in the given column.\n\n");

            // Print the table: rows = dominators, columns = dominated
            // VB6 switches axes: table[i][j]=true → row=j, col=i shows "yes"
            let col_width = abbrevs.iter().map(|a| a.len()).max().unwrap_or(3).max(3);
            let row_label_width = col_width + 2;

            // Header row
            out.push_str(&format!("{:width$}", "", width = row_label_width));
            for abbrev in &abbrevs {
                out.push_str(&format!("  {:>width$}", abbrev, width = col_width));
            }
            out.push('\n');

            // Data rows
            for (row_i, row_abbrev) in abbrevs.iter().enumerate() {
                out.push_str(&format!("{:<width$}", row_abbrev, width = row_label_width));
                for col_j in 0..nc {
                    // VB6 switches axes: table[col_j][row_i] = true means col_j >> row_i
                    // so "yes" appears at (row=row_i, col=col_j) when col_j dominates row_i
                    let cell = if self.apriori[col_j][row_i] { "yes" } else { "" };
                    out.push_str(&format!("  {:>width$}", cell, width = col_width));
                }
                out.push('\n');
            }

            out.push_str(&format!(
                "\n   An a priori ranking was implemented as a minimal difference\n   in ranking values of {}.\n",
                self.apriori_gap
            ));
        }

        out
    }

    /// Format pairwise ranking probability matrix.
    ///
    /// Produces the table from VB6 `boersma.frm:PrintPairwiseRankingProbabilities()`:
    /// rows/columns are constraints sorted by descending ranking value, upper
    /// triangle shows P(row >> col) from the full 481-entry lookup table, lower
    /// triangle is empty (shaded in VB6).
    ///
    /// Only meaningful in Stochastic OT mode (not MaxEnt).
    pub fn pairwise_probabilities_json(&self, tableau: &Tableau) -> String {
        let sorted = crate::tableau::sorted_indices_descending(&self.ranking_values);
        let n = sorted.len();
        let headers: Vec<String> =
            sorted.iter().map(|&i| tableau.constraints[i].abbrev()).collect();

        let matrix: Vec<Vec<String>> = (0..n.saturating_sub(1))
            .map(|i| {
                (1..n)
                    .map(|j| {
                        if j <= i {
                            String::new()
                        } else {
                            let diff =
                                self.ranking_values[sorted[i]] - self.ranking_values[sorted[j]];
                            crate::output::hasse::lookup_gla_probability_full(diff).to_string()
                        }
                    })
                    .collect()
            })
            .collect();

        // Build JSON manually to avoid adding serde_json as a production dependency.
        let json_str = |s: &str| -> String { format!("\"{}\"", s.replace('\\', "\\\\").replace('"', "\\\"")) };
        let headers_json: Vec<String> = headers.iter().map(|h| json_str(h)).collect();
        let matrix_json: Vec<String> = matrix
            .iter()
            .map(|row| {
                let cells: Vec<String> = row.iter().map(|c| json_str(c)).collect();
                format!("[{}]", cells.join(","))
            })
            .collect();
        format!(
            "{{\"headers\":[{}],\"matrix\":[{}]}}",
            headers_json.join(","),
            matrix_json.join(",")
        )
    }

    /// Only meaningful in Stochastic OT mode (not MaxEnt).
    pub fn format_pairwise_probabilities(&self, tableau: &Tableau, section_num: usize) -> String {
        let sorted = crate::tableau::sorted_indices_descending(&self.ranking_values);
        let n = sorted.len();
        let abbrevs: Vec<String> = sorted.iter().map(|&i| tableau.constraints[i].abbrev()).collect();

        let mut out = String::new();
        out.push_str(&format!("{section_num}. Ranking Value to Ranking Probability Conversion\n\n"));
        out.push_str("The computed ranking values imply the pairwise ranking probabilities given below.\n");
        out.push_str("In the table, the probability given is that of the constraint in the row headings\n");
        out.push_str("outranking the constraint in the column headings.\n\n");

        // Determine column width: max abbreviation length, at least 8 for probability strings
        let col_width = abbrevs.iter().map(|a| a.len()).max().unwrap_or(4).max(8);

        // Column headers (skip first column since it's the row label area)
        let label_width = col_width + 2; // row label column
        out.push_str(&format!("{:width$}", "", width = label_width));
        for abbrev in &abbrevs[1..] {
            out.push_str(&format!("  {:>width$}", abbrev, width = col_width));
        }
        out.push('\n');

        // Data rows
        for (i, row_abbrev) in abbrevs[..n - 1].iter().enumerate() {
            out.push_str(&format!("{:<width$}", row_abbrev, width = label_width));
            for j in 1..n {
                if j <= i {
                    // Lower triangle: shaded/empty
                    out.push_str(&format!("  {:>width$}", "", width = col_width));
                } else {
                    let diff = self.ranking_values[sorted[i]] - self.ranking_values[sorted[j]];
                    let prob = crate::output::hasse::lookup_gla_probability_full(diff);
                    out.push_str(&format!("  {:>width$}", prob, width = col_width));
                }
            }
            out.push('\n');
        }

        out
    }

}

/// Append G and O records for one GLA run to `out` (VB6 `MultipleRuns`, `boersma.frm:1137-1156`).
///
/// G records: `G\t{run_idx}\t{constraint_full_name}\t{ranking_value}`
/// O records: `O\t{run_idx}\t{form_idx}\t{input}\t{rival_idx}\t{rival_form}\t{freq}\t{proportion_generated}`
/// VB6 loops `RivalIndex = 1 To NumberOfRivals`, so every candidate gets a record, numbered
/// from 1, and `mPercentageGenerated` is a proportion (0-1, a `Single`), not a percentage.
pub(crate) fn append_collate_run(tableau: &Tableau, run_idx: usize, result: &GlaResult, out: &mut String) {
    // G records: constraint ranking values / weights
    for (ci, constraint) in tableau.constraints.iter().enumerate() {
        out.push_str(&format!("G\t{}\t{}\t{:.3}\n", run_idx, constraint.full_name(), result.ranking_values[ci]));
    }

    // O records: every candidate with its generated proportion.
    for (fi, form) in tableau.forms.iter().enumerate() {
        for (ci, cand) in form.candidates.iter().enumerate() {
            let proportion = result.test_probs.get(fi).and_then(|f| f.get(ci)).copied().unwrap_or(0.0);
            out.push_str(&format!(
                "O\t{}\t{}\t{}\t{}\t{}\t{}\t{}\n",
                run_idx, fi + 1, form.input, ci + 1, cand.form,
                format_single(cand.frequency), format_single(proportion),
            ));
        }
    }
}
