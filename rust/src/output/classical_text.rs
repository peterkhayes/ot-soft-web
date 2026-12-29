//! Plain-text report for the classical algorithms (RCD, BCD, LFCD).
//!
//! Mirrors the text output of VB6 `PrintTableaux.bas` and `PrintMiniTableaux.bas`
//! (plus the diagnostic sections written by `RCD.bas`).

use super::{ClassicalReportOptions, BROKEN_BAR};
use crate::classical::{ConstraintNecessity, MiniTableau, RCDResult};
use crate::tableau::Tableau;
use crate::winners;


// ────────────────────────────────────────────────────────────────────────────

/// Format a violation value centered in a column, matching VB6's centering formula.
///
/// VB6 centering: `leading = floor(col_width/2) - digit_count`, value, then
/// `trailing = col_width - floor(col_width/2)` for non-fatal, or `-1` for fatal (to
/// accommodate the `!`).
pub(crate) fn format_violation(col_width: usize, viols: i32, is_fatal: bool) -> String {
    if viols == 0 {
        return " ".repeat(col_width);
    }
    let effective_width = col_width.max(2);
    let half = effective_width / 2;
    let viol_str = viols.to_string();
    let digit_count = viol_str.len();
    let leading = half.saturating_sub(digit_count);
    let content = if is_fatal {
        let trailing = effective_width.saturating_sub(half + 1);
        format!("{}{viol_str}!{}", " ".repeat(leading), " ".repeat(trailing))
    } else {
        let trailing = effective_width - half;
        format!("{}{viol_str}{}", " ".repeat(leading), " ".repeat(trailing))
    };
    // Ensure we hit exactly col_width (pad or truncate trailing if rounding differs)
    if content.len() < col_width {
        format!("{}{}", content, " ".repeat(col_width - content.len()))
    } else {
        content[..col_width].to_string()
    }
}
impl RCDResult {

    /// Generate formatted text output for the RCD analysis
    pub fn format_output(&self, tableau: &Tableau, filename: &str) -> String {
        self.format_output_with_options(
            tableau,
            filename,
            &ClassicalReportOptions { algorithm_name: "Recursive Constraint Demotion", apriori: &[], diagnostics: false },
            true,
        )
    }


    /// Generate formatted text output with a configurable algorithm name and a priori table.
    /// Does not include the A Priori Rankings section (used by BCD, which takes no a priori input).
    pub(crate) fn format_output_with_algorithm(&self, tableau: &Tableau, filename: &str, algorithm_name: &str, diagnostics: bool) -> String {
        self.format_output_with_options(
            tableau,
            filename,
            &ClassicalReportOptions { algorithm_name, apriori: &[], diagnostics },
            false,
        )
    }


    /// Generate formatted text output with full options.
    ///
    /// `show_apriori_section`: whether to include the "A Priori Rankings" section.
    /// RCD includes it; LFCD does not (VB6 behaviour).
    /// `diagnostics`: whether to include diagnostic output when ranking fails.
    pub(crate) fn format_output_with_options(
        &self,
        tableau: &Tableau,
        filename: &str,
        opts: &ClassicalReportOptions,
        show_apriori_section: bool,
    ) -> String {
        let ClassicalReportOptions { algorithm_name, apriori, diagnostics } = *opts;
        let mut output = String::new();
        let mut section = 0usize;

        self.fmt_text_header(&mut output, algorithm_name, filename);
        let problems = winners::find_subset_problems(tableau);
        if !problems.is_empty() {
            // VB6 `GoTo SkipHooeyPoint`: nothing but the problem report is printed.
            output.push_str(&super::classical_notes::subset_problems_text(tableau, &problems));
            let trimmed = output.trim_end_matches('\n');
            return format!("{}\n\n", trimmed);
        }
        let view = winners::deduce_winners(tableau);
        if view.more_than_one_winner {
            section += 1;
            output.push_str(&format!("{}. Cautionary Note\n\n", section));
            output.push_str(&super::classical_notes::cautionary_note_text(algorithm_name, view.global_tie));
        }
        self.fmt_text_result(&mut output, &mut section, tableau);

        if show_apriori_section && !apriori.is_empty() {
            Self::fmt_text_apriori(&mut output, &mut section, tableau, apriori);
        }

        self.fmt_text_tableaux(&mut output, &mut section, tableau);

        if !self.constraint_necessity.is_empty() {
            self.fmt_text_necessity(&mut output, &mut section, tableau, apriori);
        }

        if let Some(ref fred) = self.fred_result {
            section += 1;
            output.push_str(&fred.format_section_fred(section));
        }

        if !self.mini_tableaux.is_empty() {
            self.fmt_text_mini_tableaux(&mut output, &mut section, tableau);
        }

        if !self.success && diagnostics {
            self.fmt_text_diagnostics(&mut output, &mut section, tableau);
        }

        // Normalize trailing newlines to match VB6 output (exactly one trailing blank line)
        let trimmed = output.trim_end_matches('\n');
        format!("{}\n\n", trimmed)
    }


    pub(crate) fn fmt_text_header(&self, out: &mut String, algorithm_name: &str, filename: &str) {
        out.push_str(&format!("Results of Applying {} to {}\n", algorithm_name, filename));
        out.push_str("\n\n");

        let now = chrono::Local::now();
        out.push_str(&format!("{}\n\n", now.format("%-m-%-d-%Y, %-I:%M %p").to_string().to_lowercase()));
        out.push_str(crate::VERSION_STRING);
        out.push('\n');
        out.push_str("\n\n");

        if self.tie_warning {
            out.push_str("Caution: The BCD algorithm has selected arbitrarily among tied Faithfulness constraint subsets.\n");
            out.push_str("You may wish to try changing the order of the Faithfulness constraints in the input file,\n");
            out.push_str("to see whether this results in a different ranking.\n\n\n");
        }
    }


    pub(crate) fn fmt_text_result(&self, out: &mut String, section: &mut usize, tableau: &Tableau) {
        *section += 1;
        out.push_str(&format!("{}. Result\n\n", section));

        if self.success {
            out.push_str("A ranking was found that generates the correct outputs.\n\n");
        } else {
            out.push_str("No ranking was found.\n\n");
        }

        for stratum in 1..=self.num_strata {
            out.push_str(&format!("   Stratum #{}\n", stratum));
            for (c_idx, &c_stratum) in self.constraint_strata.iter().enumerate() {
                if c_stratum == stratum {
                    if let Some(constraint) = tableau.get_constraint(c_idx) {
                        out.push_str(&format!("      {:<42}{}\n", constraint.full_name(), constraint.abbrev()));
                    }
                }
            }
        }
        out.push('\n');
    }


    pub(crate) fn fmt_text_apriori(out: &mut String, section: &mut usize, tableau: &Tableau, apriori: &[Vec<bool>]) {
        *section += 1;
        out.push_str(&format!("{}. A Priori Rankings\n\n", section));
        out.push_str("In the following table, \"yes\" means that the constraint of the indicated row \n");
        out.push_str("was marked a priori to dominate the constraint in the given column.\n\n");

        let nc = tableau.constraints.len();
        let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
        let col_widths: Vec<usize> = abbrevs.iter().map(|a| a.len().max(3)).collect();
        let row_label_width = abbrevs.iter().map(|a| a.len()).max().unwrap_or(0);

        // Header row
        out.push_str(&format!("{:width$}", "", width = row_label_width));
        for (j, abbrev) in abbrevs.iter().enumerate() {
            out.push_str(&format!("  {:^width$}", abbrev, width = col_widths[j]));
        }
        out.push('\n');

        // Data rows
        for i in 0..nc {
            out.push_str(&format!("{:<width$}", abbrevs[i], width = row_label_width));
            for j in 0..nc {
                let cell = if apriori[i][j] { "yes" } else { "" };
                out.push_str(&format!("  {:^width$}", cell, width = col_widths[j]));
            }
            out.push('\n');
        }
        out.push_str("\n\n");
    }


    pub(crate) fn fmt_text_tableaux(&self, out: &mut String, section: &mut usize, tableau: &Tableau) {
        *section += 1;
        out.push_str(&format!("{}. Tableaux\n\n", section));

        let sorted = self.sorted_constraint_indices(tableau.constraints.len());

        for form in &tableau.forms {
            out.push('\n');
            out.push_str(&format!("/{}/: \n", form.input));

            let max_cand_width = form.candidates.iter()
                .map(|c| c.form.len())
                .max()
                .unwrap_or(0)
                .max(2);

            // Build constraint header with stratum separators
            let mut header = String::new();
            for _ in 0..max_cand_width + 2 {
                header.push(' ');
            }
            for (pos, &c_idx) in sorted.iter().enumerate() {
                if pos > 0 {
                    let prev_stratum = self.constraint_strata[sorted[pos - 1]];
                    if self.constraint_strata[c_idx] != prev_stratum {
                        header.push('|');
                    } else {
                        header.push(BROKEN_BAR);
                    }
                }
                header.push_str(&tableau.constraints[c_idx].abbrev());
            }
            out.push_str(&header);
            out.push('\n');

            let winner_idx = Some(form.winner_index());
            let sorted_cands = self.sorted_candidate_indices(form, &sorted);

            for &orig_cand_idx in &sorted_cands {
                let candidate = &form.candidates[orig_cand_idx];
                let is_winner = Some(orig_cand_idx) == winner_idx;
                let marker = if is_winner { ">" } else { " " };

                let first_fatal_idx = if !is_winner {
                    winner_idx.and_then(|wi| {
                        let winner = &form.candidates[wi];
                        sorted.iter().position(|&c_idx| candidate.violations[c_idx] > winner.violations[c_idx])
                    })
                } else {
                    None
                };

                out.push_str(&format!("{}{:<width$} ", marker, candidate.form, width = max_cand_width));

                for (pos, &c_idx) in sorted.iter().enumerate() {
                    let viols = candidate.violations[c_idx];
                    let col_width = tableau.constraints[c_idx].abbrev().len();

                    if pos > 0 {
                        let prev_stratum = self.constraint_strata[sorted[pos - 1]];
                        if self.constraint_strata[c_idx] != prev_stratum {
                            out.push('|');
                        } else {
                            out.push(BROKEN_BAR);
                        }
                    }

                    let is_fatal = first_fatal_idx == Some(pos);
                    out.push_str(&format_violation(col_width, viols, is_fatal));
                }
                out.push('\n');
            }
            out.push('\n');
        }
        out.push('\n');
    }


    pub(crate) fn fmt_text_necessity(&self, out: &mut String, section: &mut usize, tableau: &Tableau, apriori: &[Vec<bool>]) {
        *section += 1;
        out.push_str(&format!("{}. Status of Proposed Constraints:  Necessary or Unnecessary\n\n", section));

        let max_abbrev_width = tableau.constraints.iter()
            .map(|c| c.abbrev().len())
            .max()
            .unwrap_or(0);

        let category_order = [
            ConstraintNecessity::Necessary,
            ConstraintNecessity::UnnecessaryButShownForFaithfulness,
            ConstraintNecessity::CompletelyUnnecessary,
        ];
        for category in &category_order {
            for (c_idx, necessity) in self.constraint_necessity.iter().enumerate() {
                if necessity != category {
                    continue;
                }
                let constraint = &tableau.constraints[c_idx];
                let status = match necessity {
                    ConstraintNecessity::Necessary => "Necessary",
                    ConstraintNecessity::UnnecessaryButShownForFaithfulness =>
                        "Not necessary (but included to show Faithfulness violations\n              of a winning candidate)",
                    ConstraintNecessity::CompletelyUnnecessary => "Not necessary",
                };
                out.push_str(&format!(
                    "   {:<width$}  {}\n",
                    constraint.abbrev(),
                    status,
                    width = max_abbrev_width,
                ));
            }
        }

        let num_deletable = self.constraint_necessity.iter()
            .filter(|n| **n != ConstraintNecessity::Necessary)
            .count();
        if num_deletable >= 2 {
            let mass_deletion_possible = self.check_mass_deletion(tableau, apriori);
            if mass_deletion_possible {
                out.push_str("\nA check has determined that the grammar will still work even if the \n");
                out.push_str("constraints marked above as unnecessary are removed en masse.\n\n\n");
            } else {
                out.push_str("\n\nA check has determined that, although the grammar will still work with the\n");
                out.push_str("removal of ANY ONE of the constraints marked above as unnecessary, the\n");
                out.push_str("grammar will NOT work if they are removed en masse.\n\n\n");
            }
        } else {
            out.push_str("\n\n");
        }
    }


    pub(crate) fn fmt_text_mini_tableaux(&self, out: &mut String, section: &mut usize, tableau: &Tableau) {
        *section += 1;
        out.push_str(&format!("{}. Mini-Tableaux\n\n", section));
        out.push_str("The following small tableaux may be useful in presenting ranking arguments. \n");
        out.push_str("They include all winner-rival comparisons in which there is just one \n");
        out.push_str("winner-preferring constraint and at least one loser-preferring constraint.  \n");
        out.push_str("Constraints not violated by either candidate are omitted.\n\n");

        for mini in &self.mini_tableaux {
            self.format_mini_tableau(tableau, mini, out);
        }
    }


    /// Format a mini-tableau
    pub(crate) fn format_mini_tableau(&self, tableau: &Tableau, mini: &MiniTableau, output: &mut String) {
        let form = &tableau.forms[mini.form_index];
        let winner = &form.candidates[mini.winner_index];
        let loser = &form.candidates[mini.loser_index];

        output.push_str(&format!("\n/{}/: \n", form.input));

        // Sort included constraints by stratum using VB6's unstable selection sort,
        // matching VB6's PrepareMiniTableaux which collects in input order then calls SortTheConstraints.
        let mut sorted_constraints = mini.included_constraints.clone();
        self.vb6_sort_constraint_slice(&mut sorted_constraints);

        // Build header with only included constraints

        let max_cand_width = winner.form.len().max(loser.form.len()).max(2);

        let mut header = String::new();
        for _ in 0..max_cand_width + 2 {
            header.push(' ');
        }

        for (i, &c_idx) in sorted_constraints.iter().enumerate() {
            let constraint = &tableau.constraints[c_idx];
            let c_stratum = self.constraint_strata[c_idx];

            // Add separator before this constraint
            if i > 0 {
                let prev_c_idx = sorted_constraints[i - 1];
                let prev_stratum = self.constraint_strata[prev_c_idx];
                if c_stratum != prev_stratum {
                    header.push('|');
                } else {
                    header.push(BROKEN_BAR);
                }
            }

            header.push_str(&constraint.abbrev());
        }
        output.push_str(&header);
        output.push('\n');

        // Output winner
        output.push_str(&format!(">{:<width$} ", winner.form, width = max_cand_width));
        for (i, &c_idx) in sorted_constraints.iter().enumerate() {
            let constraint = &tableau.constraints[c_idx];
            let c_stratum = self.constraint_strata[c_idx];
            let col_width = constraint.abbrev().len();

            // Add separator
            if i > 0 {
                let prev_c_idx = sorted_constraints[i - 1];
                let prev_stratum = self.constraint_strata[prev_c_idx];
                if c_stratum != prev_stratum {
                    output.push('|');
                } else {
                    output.push(BROKEN_BAR);
                }
            }

            output.push_str(&format_violation(col_width, winner.violations[c_idx], false));
        }
        output.push('\n');

        // Output loser (without fatal violation markers in mini-tableaux)
        output.push_str(&format!(" {:<width$} ", loser.form, width = max_cand_width));

        for (i, &c_idx) in sorted_constraints.iter().enumerate() {
            let constraint = &tableau.constraints[c_idx];
            let c_stratum = self.constraint_strata[c_idx];
            let col_width = constraint.abbrev().len();

            // Add separator
            if i > 0 {
                let prev_c_idx = sorted_constraints[i - 1];
                let prev_stratum = self.constraint_strata[prev_c_idx];
                if c_stratum != prev_stratum {
                    output.push('|');
                } else {
                    output.push(BROKEN_BAR);
                }
            }

            output.push_str(&format_violation(col_width, loser.violations[c_idx], false));
        }
        output.push_str("\n\n");
    }


    // ── Diagnostics when ranking fails ───────────────────────────────────────

    /// Search for contradictory minimal pairs and format as text.
    /// Returns true if contradictions were found (matching VB6 `LookForMinimalPairs`).
    #[allow(clippy::needless_range_loop)] // bidirectional indexing: evidence[outer][inner] AND evidence[inner][outer]
    pub(crate) fn fmt_text_contradictions(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
    ) -> bool {
        let evidence = Self::find_minimal_pair_evidence(tableau);
        let nc = tableau.constraints.len();
        let mut found = false;

        for outer in 0..nc.saturating_sub(1) {
            for inner in (outer + 1)..nc {
                if evidence[outer][inner].is_empty() || evidence[inner][outer].is_empty() {
                    continue;
                }
                // First contradiction: print header
                if !found {
                    *section += 1;
                    out.push_str(&format!("\n\n{}. Contradiction Located\n\n", section));
                    out.push_str("The problem can be localized in the form of one or more minimal pairs that cannot be consistently ranked.\n\n");
                }
                found = true;

                out.push_str("The following is a contradiction:\n\n");

                // outer >> inner
                let c_outer = &tableau.constraints[outer];
                let c_inner = &tableau.constraints[inner];
                out.push_str(&format!(
                    "The ranking {} >> {} is needed, because ",
                    c_outer.full_name(), c_inner.full_name()
                ));
                for ev in &evidence[outer][inner] {
                    Self::fmt_text_derivation(out, tableau, ev.form_idx, ev.rival_idx);
                }

                // inner >> outer
                out.push_str(&format!(
                    "\nThe ranking {} >> {} is needed, because ",
                    c_inner.full_name(), c_outer.full_name()
                ));
                for ev in &evidence[inner][outer] {
                    Self::fmt_text_derivation(out, tableau, ev.form_idx, ev.rival_idx);
                }
                out.push('\n');
            }
        }
        found
    }


    /// Format a derivation line for text output:
    /// `/input/ --> [winner], not *[loser]`
    pub(crate) fn fmt_text_derivation(out: &mut String, tableau: &Tableau, form_idx: usize, rival_idx: usize) {
        let form = &tableau.forms[form_idx];
        let winner = form.candidates.get(form.winner_index());
        let rival = &form.candidates[rival_idx];
        if let Some(winner) = winner {
            out.push_str(&format!(
                "/{}/  -->  [{}], not *[{}]\n",
                form.input, winner.form, rival.form
            ));
        }
    }


    /// Format diagnostic tableaux for text output.
    ///
    /// Shows a filtered tableau containing only candidates that survive to the
    /// final (problematic) stratum, with only the constraints from that stratum
    /// that distinguish winners from losers. Matches VB6 `PrepareDiagnosticTableaux`.
    pub(crate) fn fmt_text_diagnostic_tableaux(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
    ) {
        let diag = self.compute_diagnostic_filter(tableau);
        if diag.is_empty() {
            return;
        }

        *section += 1;
        out.push_str(&format!("\n\n{}. Diagnostic Tableaux\n\n", section));
        out.push_str("The following tables are provided for diagnosis. They omit all constraints \
            that were ranked before the algorithm crashed, and all data that are explained \
            by rankable constraints. They also exclude all constraints that prefer neither \
            winners nor losers in the remaining data.\n\n");

        for entry in &diag {
            let form = &tableau.forms[entry.form_idx];
            let winner = &form.candidates[entry.winner_idx];

            // Header with constraint abbreviations
            let first_col_width = std::iter::once(winner.form.len())
                .chain(entry.rival_indices.iter().map(|&ri| form.candidates[ri].form.len()))
                .max()
                .unwrap_or(0)
                + 4; // padding for ">" prefix and spacing

            out.push_str(&format!("{:width$}", form.input, width = first_col_width));
            for &c_idx in &entry.constraint_indices {
                out.push_str(&format!("  {}", tableau.constraints[c_idx].abbrev()));
            }
            out.push('\n');

            // Winner row
            out.push_str(&format!(">{:<width$}", winner.form, width = first_col_width - 1));
            for &c_idx in &entry.constraint_indices {
                let v = winner.violations[c_idx];
                let col_w = tableau.constraints[c_idx].abbrev().len().max(2);
                if v == 0 {
                    out.push_str(&format!("  {:>width$}", "", width = col_w));
                } else {
                    out.push_str(&format!("  {:>width$}", v, width = col_w));
                }
            }
            out.push('\n');

            // Rival rows
            for &rival_idx in &entry.rival_indices {
                let rival = &form.candidates[rival_idx];
                out.push_str(&format!(" {:<width$}", rival.form, width = first_col_width - 1));
                for &c_idx in &entry.constraint_indices {
                    let v = rival.violations[c_idx];
                    let col_w = tableau.constraints[c_idx].abbrev().len().max(2);
                    if v == 0 {
                        out.push_str(&format!("  {:>width$}", "", width = col_w));
                    } else {
                        out.push_str(&format!("  {:>width$}", v, width = col_w));
                    }
                }
                out.push('\n');
            }
            out.push('\n');
        }
    }


    /// Top-level text diagnostics: try minimal pairs first, fall back to diagnostic tableaux.
    pub(crate) fn fmt_text_diagnostics(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
    ) {
        if !self.fmt_text_contradictions(out, section, tableau) {
            self.fmt_text_diagnostic_tableaux(out, section, tableau);
        }
    }

}
