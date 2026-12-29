//! NHG text report. Mirrors the output of VB6 `NoisyHarmonicGrammar.frm`
//! (header, weights, forms matchup, histories).

use wasm_bindgen::prelude::*;
use crate::nhg::NhgResult;
use crate::tableau::Tableau;
use crate::vb6::num::format_single;

#[wasm_bindgen]
impl NhgResult {
    /// Format results as text output for download.
    /// Reproduces the structure of OTSoft's NHG text output.
    pub fn format_output(&self, tableau: &Tableau, filename: &str) -> String {
        let mut out = String::new();

        // Header
        out.push_str(&format!(
            "Result of Applying Noisy Harmonic Grammar to {}\n\n\n",
            filename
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
        if self.exponential_nhg {
            out.push_str("   Exponential NHG: yes\n");
        }
        out.push_str("\n\n");

        // Section 1: Weights Found (in original constraint order, matching VB6)
        out.push_str("1. Weights Found\n\n");
        for (c_idx, constraint) in tableau.constraints.iter().enumerate() {
            let w = self.weights[c_idx];
            if self.exponential_nhg {
                out.push_str(&format!(
                    "   {:<42}{:.3}    exp: {:.3}\n",
                    constraint.full_name(),
                    w,
                    w.exp()
                ));
            } else {
                out.push_str(&format!(
                    "   {:<42}{:.3}\n",
                    constraint.full_name(),
                    w
                ));
            }
        }
        out.push('\n');
        out.push_str(&format!(
            "   Log likelihood of data: {:.6}\n",
            self.log_likelihood
        ));
        if self.zero_prediction_warning {
            out.push_str("   Caution:  at least one candidate with positive frequency was assigned zero probability; since zero has no log this was approximated as .001.\n");
        }
        if self.infinity_warning {
            out.push_str("\n   Caution: at some point in setting the weights, the program went into an endless loop of harmony ties and force-exited this loop.\n");
            out.push_str("   The results of this event on learning are unpredictable.\n");
        }
        out.push_str("\n\n");

        // Section 2: Matchup to Input Frequencies
        out.push_str("2. Matchup to Input Frequencies\n\n");

        for (form_idx, form) in tableau.forms.iter().enumerate() {
            let total_freq: f64 = form.candidates.iter().map(|c| c.frequency).sum();

            out.push_str(&format!("/{}/\n", form.input));

            // Header row
            let max_cand_width = form.candidates.iter()
                .map(|c| c.form.len())
                .max()
                .unwrap_or(0)
                .max(2);

            // VB6 format: "Input Fr. Gen Fr.  Input #     Gen. #"
            out.push_str(&format!(
                "  {:<width$}  {:>10}  {:>10}  {:>8}  {:>8}\n",
                "", "Input Fr.", "Gen Fr.", "Input #", "Gen. #",
                width = max_cand_width
            ));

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
                let gen_count = (gen_prop * self.test_trials as f64).round() as usize;

                let marker = if cand.frequency > 0.0 { ">" } else { " " };
                // VB6: blank Input # when candidate has zero input frequency
                let input_count_str = if cand.frequency > 0.0 {
                    format!("{:>8}", format_single(cand.frequency))
                } else {
                    "        ".to_string()
                };
                out.push_str(&format!(
                    "  {}{:<width$}  {:>10.3}  {:>10.3}  {}  {:>8}\n",
                    marker,
                    cand.form,
                    obs_prop,
                    gen_prop,
                    input_count_str,
                    gen_count,
                    width = max_cand_width
                ));
            }
            out.push('\n');
        }

        // Constraint violation tableaux (if desired — matches VB6 optional include)
        out.push_str("3. Constraint Weights (sorted)\n\n");
        let sorted = crate::tableau::sorted_indices_descending(&self.weights);
        for &c_idx in &sorted {
            out.push_str(&format!(
                "   {:<42}{:.3}\n",
                tableau.constraints[c_idx].full_name(),
                self.weights[c_idx]
            ));
        }

        out
    }
}
