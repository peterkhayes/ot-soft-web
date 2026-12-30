//! Plain-text report for the classical algorithms (RCD, BCD, LFCD).
//!
//! Mirrors the text output of VB6 `PrintTableaux.bas` and `PrintMiniTableaux.bas`
//! (plus the diagnostic sections written by `RCD.bas`).

use super::text_print::para;
use super::{ClassicalReportOptions, BROKEN_BAR, FATAL_MARK, NO_FATAL_MARK};
use crate::classical::{ConstraintNecessity, MiniTableau, MinimalPairEvidence, RCDResult};
use crate::tableau::{Candidate, Tableau};
use crate::winners;

// ────────────────────────────────────────────────────────────────────────────

/// Format a violation value centered in a column, matching VB6's centering formula.
///
/// VB6 centering: `leading = floor(col_width/2) - digit_count`, value, then
/// `trailing = col_width - floor(col_width/2)` for non-fatal, or `-1` for fatal (to
/// accommodate the `!`).
pub(crate) fn format_violation(
    col_width: usize,
    viols: i32,
    is_fatal: bool,
    fatal_mark: char,
) -> String {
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
        format!(
            "{}{viol_str}{fatal_mark}{}",
            " ".repeat(leading),
            " ".repeat(trailing)
        )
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
            &ClassicalReportOptions {
                algorithm_name: "Recursive Constraint Demotion",
                apriori: &[],
                diagnostics: false,
            },
            true,
        )
    }

    /// Generate formatted text output with a configurable algorithm name and a priori table.
    /// Does not include the A Priori Rankings section (used by BCD, which takes no a priori input).
    pub(crate) fn format_output_with_algorithm(
        &self,
        tableau: &Tableau,
        filename: &str,
        algorithm_name: &str,
        diagnostics: bool,
    ) -> String {
        self.format_output_with_options(
            tableau,
            filename,
            &ClassicalReportOptions {
                algorithm_name,
                apriori: &[],
                diagnostics,
            },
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
        let ClassicalReportOptions {
            algorithm_name,
            apriori,
            diagnostics,
        } = *opts;
        let mut output = String::new();
        let mut section = 0usize;

        self.fmt_text_header(&mut output, algorithm_name, filename);
        let problems = winners::find_subset_problems(tableau);
        if !problems.is_empty() {
            // VB6 `GoTo SkipHooeyPoint`: nothing but the problem report is printed.
            output.push_str(&super::classical_notes::subset_problems_text(
                tableau, &problems,
            ));
            let trimmed = output.trim_end_matches('\n');
            return format!("{}\n\n", trimmed);
        }
        let view = winners::deduce_winners(tableau);
        if view.more_than_one_winner {
            section += 1;
            output.push_str(&format!("{}. Cautionary Note\n\n", section));
            output.push_str(&super::classical_notes::cautionary_note_text(
                algorithm_name,
                view.global_tie,
            ));
        }
        self.fmt_text_result(&mut output, &mut section, tableau, diagnostics);

        if show_apriori_section && !apriori.is_empty() {
            Self::fmt_text_apriori(&mut output, &mut section, tableau, apriori);
        }

        if self.success {
            self.fmt_text_tableaux(&mut output, &mut section, tableau, FATAL_MARK);

            if !self.constraint_necessity.is_empty() {
                self.fmt_text_necessity(&mut output, &mut section, tableau, apriori);
            }

            if let Some(ref fred) = self.fred_result {
                output.push_str(&fred.format_section_fred(&mut section));
            }

            if let Some(minis) = self.mini_tableaux_to_print() {
                self.fmt_text_mini_tableaux(&mut output, &mut section, tableau, minis);
            }
        } else if diagnostics {
            // VB6 Main.frm:5370-5382: on failure only the optional diagnostics follow the Result.
            self.fmt_text_diagnostics(&mut output, &mut section, tableau);
        }

        // Normalize trailing newlines to match VB6 output (exactly one trailing blank line)
        let trimmed = output.trim_end_matches('\n');
        format!("{}\n\n", trimmed)
    }

    pub(crate) fn fmt_text_header(&self, out: &mut String, algorithm_name: &str, filename: &str) {
        out.push_str(&format!(
            "Results of Applying {} to {}\n",
            algorithm_name, filename
        ));
        out.push_str("\n\n");

        let now = chrono::Local::now();
        out.push_str(&format!(
            "{}\n\n",
            now.format("%-m-%-d-%Y, %-I:%M %p")
                .to_string()
                .to_lowercase()
        ));
        out.push_str(crate::VERSION_STRING);
        out.push('\n');
        out.push_str("\n\n");
    }

    pub(crate) fn fmt_text_result(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
        diagnostics: bool,
    ) {
        *section += 1;
        out.push_str(&format!("{}. Result\n\n", section));

        if !self.success {
            // VB6 SummarizeRankerResults (Main.frm:5589-5598): no strata are listed.
            out.push_str(&super::classical_notes::ranking_failure_text(diagnostics));
            // `PrintPara` ends with one blank line; the next `PrintLevel1Header` adds another.
            out.push('\n');
            return;
        }
        out.push_str("A ranking was found that generates the correct outputs.\n\n");

        for stratum in 1..=self.num_strata {
            out.push_str(&format!("   Stratum #{}\n", stratum));
            for (c_idx, &c_stratum) in self.constraint_strata.iter().enumerate() {
                if c_stratum == stratum {
                    if let Some(constraint) = tableau.get_constraint(c_idx) {
                        out.push_str(&format!(
                            "      {:<42}{}\n",
                            constraint.full_name(),
                            constraint.abbrev()
                        ));
                    }
                }
            }
        }
        out.push('\n');
    }

    pub(crate) fn fmt_text_apriori(
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
        apriori: &[Vec<bool>],
    ) {
        *section += 1;
        out.push_str(&format!("{}. A Priori Rankings\n\n", section));
        out.push_str(
            "In the following table, \"yes\" means that the constraint of the indicated row \n",
        );
        out.push_str("was marked a priori to dominate the constraint in the given column.\n\n");

        let nc = tableau.constraints.len();
        let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
        let col_widths: Vec<usize> = abbrevs
            .iter()
            .map(|a| crate::vb6::text::char_len(a).max(3))
            .collect();
        let row_label_width = abbrevs
            .iter()
            .map(|a| crate::vb6::text::char_len(a))
            .max()
            .unwrap_or(0);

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

    pub(crate) fn fmt_text_tableaux(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
        fatal_mark: char,
    ) {
        *section += 1;
        out.push_str(&format!("{}. Tableaux\n\n", section));

        let sorted = self.sorted_constraint_indices(tableau.constraints.len());

        for form in &tableau.forms {
            out.push('\n');
            out.push_str(&format!("/{}/: \n", form.input));

            let max_cand_width = form
                .candidates
                .iter()
                .map(|c| crate::vb6::text::char_len(&c.form))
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
                        sorted.iter().position(|&c_idx| {
                            candidate.violations[c_idx] > winner.violations[c_idx]
                        })
                    })
                } else {
                    None
                };

                out.push_str(&format!(
                    "{}{:<width$} ",
                    marker,
                    candidate.form,
                    width = max_cand_width
                ));

                for (pos, &c_idx) in sorted.iter().enumerate() {
                    let viols = candidate.violations[c_idx];
                    let col_width =
                        crate::vb6::text::char_len(&tableau.constraints[c_idx].abbrev());

                    if pos > 0 {
                        let prev_stratum = self.constraint_strata[sorted[pos - 1]];
                        if self.constraint_strata[c_idx] != prev_stratum {
                            out.push('|');
                        } else {
                            out.push(BROKEN_BAR);
                        }
                    }

                    let is_fatal = first_fatal_idx == Some(pos);
                    out.push_str(&format_violation(col_width, viols, is_fatal, fatal_mark));
                }
                out.push('\n');
            }
            out.push('\n');
        }
        out.push('\n');
    }

    pub(crate) fn fmt_text_necessity(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
        apriori: &[Vec<bool>],
    ) {
        *section += 1;
        out.push_str(&format!(
            "{}. Status of Proposed Constraints:  Necessary or Unnecessary\n\n",
            section
        ));

        let max_abbrev_width = tableau
            .constraints
            .iter()
            .map(|c| crate::vb6::text::char_len(&c.abbrev()))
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
                // Main.frm:6113-6116: the continuation line is indented by the longest
                // abbreviation + 8 spaces.
                let status = match necessity {
                    ConstraintNecessity::Necessary => "Necessary".to_string(),
                    ConstraintNecessity::UnnecessaryButShownForFaithfulness => format!(
                        "Not necessary (but included to show Faithfulness violations\n{}of a winning candidate)",
                        " ".repeat(max_abbrev_width + 8)
                    ),
                    ConstraintNecessity::CompletelyUnnecessary => "Not necessary".to_string(),
                };
                out.push_str(&format!(
                    "   {:<width$}  {}\n",
                    constraint.abbrev(),
                    status,
                    width = max_abbrev_width,
                ));
            }
        }

        let num_deletable = self
            .constraint_necessity
            .iter()
            .filter(|n| **n != ConstraintNecessity::Necessary)
            .count();
        if num_deletable >= 2 {
            let mass_deletion_possible = self.check_mass_deletion(tableau, apriori);
            if mass_deletion_possible {
                out.push_str(
                    "\nA check has determined that the grammar will still work even if the \n",
                );
                out.push_str("constraints marked above as unnecessary are removed en masse.\n\n\n");
            } else {
                out.push_str("\n\nA check has determined that, although the grammar will still work with the\n");
                out.push_str(
                    "removal of ANY ONE of the constraints marked above as unnecessary, the\n",
                );
                out.push_str("grammar will NOT work if they are removed en masse.\n\n\n");
            }
        } else {
            out.push_str("\n\n");
        }
    }

    pub(crate) fn fmt_text_mini_tableaux(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
        minis: &[MiniTableau],
    ) {
        *section += 1;
        out.push_str(&format!("{}. Mini-Tableaux\n\n", section));
        out.push_str(
            "The following small tableaux may be useful in presenting ranking arguments. \n",
        );
        out.push_str("They include all winner-rival comparisons in which there is just one \n");
        out.push_str(
            "winner-preferring constraint and at least one loser-preferring constraint.  \n",
        );
        out.push_str("Constraints not violated by either candidate are omitted.\n\n");

        for mini in minis {
            self.format_mini_tableau(tableau, mini, out);
        }
        if minis.is_empty() {
            out.push_str(&para(super::classical_notes::NO_MINI_TABLEAUX_MESSAGE));
        }
    }

    /// Format a mini-tableau
    pub(crate) fn format_mini_tableau(
        &self,
        tableau: &Tableau,
        mini: &MiniTableau,
        output: &mut String,
    ) {
        let form = &tableau.forms[mini.form_index];
        let winner = &form.candidates[mini.winner_index];
        let loser = &form.candidates[mini.loser_index];

        output.push_str(&format!("\n/{}/: \n", form.input));

        // Sort included constraints by stratum using VB6's unstable selection sort,
        // matching VB6's PrepareMiniTableaux which collects in input order then calls SortTheConstraints.
        let mut sorted_constraints = mini.included_constraints.clone();
        self.vb6_sort_constraint_slice(&mut sorted_constraints);

        // Build header with only included constraints

        let max_cand_width = crate::vb6::text::char_len(&winner.form)
            .max(crate::vb6::text::char_len(&loser.form))
            .max(2);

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
        output.push_str(&format!(
            ">{:<width$} ",
            winner.form,
            width = max_cand_width
        ));
        for (i, &c_idx) in sorted_constraints.iter().enumerate() {
            let constraint = &tableau.constraints[c_idx];
            let c_stratum = self.constraint_strata[c_idx];
            let col_width = crate::vb6::text::char_len(&constraint.abbrev());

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

            output.push_str(&format_violation(
                col_width,
                winner.violations[c_idx],
                false,
                FATAL_MARK,
            ));
        }
        output.push('\n');

        // Output loser (without fatal violation markers in mini-tableaux)
        output.push_str(&format!(" {:<width$} ", loser.form, width = max_cand_width));

        for (i, &c_idx) in sorted_constraints.iter().enumerate() {
            let constraint = &tableau.constraints[c_idx];
            let c_stratum = self.constraint_strata[c_idx];
            let col_width = crate::vb6::text::char_len(&constraint.abbrev());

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

            output.push_str(&format_violation(
                col_width,
                loser.violations[c_idx],
                false,
                FATAL_MARK,
            ));
        }
        output.push_str("\n\n");
    }

    // ── Diagnostics when ranking fails ───────────────────────────────────────

    /// Search for contradictory minimal pairs and format as text (VB6 `LookForMinimalPairs`,
    /// `Main.frm:6481`). Returns true if contradictions were found.
    pub(crate) fn fmt_text_contradictions(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
    ) -> bool {
        let pairs = Self::find_minimal_pair_evidence(tableau);
        let contradictions = pairs.contradictions();
        if contradictions.is_empty() {
            return false;
        }
        *section += 1;
        out.push_str(&format!("{}. Contradiction Located\n\n", section));
        out.push_str(&para("The problem can be localized in the form of one or more minimal pairs that cannot be consistently ranked."));

        for (outer, inner) in contradictions {
            out.push_str(&para("The following is a contradiction:"));
            for (higher, lower, first_direction) in [(outer, inner, true), (inner, outer, false)] {
                out.push_str(&format!(
                    "\nThe ranking {} >> {} is needed, because ",
                    tableau.constraints[higher].full_name(),
                    tableau.constraints[lower].full_name()
                ));
                for argument in pairs.arguments(higher, lower, first_direction) {
                    if argument.show_derivation {
                        Self::fmt_text_derivation(out, tableau, argument.evidence);
                    }
                    out.push_str(&contradiction_mini_tableau_text(
                        tableau,
                        argument.evidence,
                        higher,
                        lower,
                    ));
                }
            }
        }
        true
    }

    /// Format a derivation line for text output (`PrintContradictoryDerivation`):
    /// `/input/  -->  [winner], not *[loser]`. An unfilled evidence slot reads form 0: all empty.
    pub(crate) fn fmt_text_derivation(
        out: &mut String,
        tableau: &Tableau,
        evidence: Option<MinimalPairEvidence>,
    ) {
        let (input, winner, rival) = match evidence {
            Some(MinimalPairEvidence {
                form_idx,
                rival_idx,
            }) => {
                let form = &tableau.forms[form_idx];
                (
                    form.input.as_str(),
                    form.candidates[form.winner_index()].form.as_str(),
                    form.candidates[rival_idx].form.as_str(),
                )
            }
            None => ("", "", ""),
        };
        out.push_str(&format!("/{input}/  -->  [{winner}], not *[{rival}]\n"));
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
        // VB6 always prints both headers, even when nothing survives the filter, and then uses
        // the standard tableau printer on the filtered data (Main.frm:7019-7097).
        *section += 1;
        out.push_str(&format!("{}. Diagnostic Tableaux\n\n", section));
        out.push_str(&super::classical_notes::diagnostic_tableaux_intro_text());
        // The leading blank line of the "Tableaux" `PrintLevel1Header`.
        out.push('\n');
        let (sub_tableau, sub_result) = self.diagnostic_subtableau(tableau);
        sub_result.fmt_text_tableaux(out, section, &sub_tableau, NO_FATAL_MARK);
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

/// Text of one cell of `PrintMiniTableaux.Main` (`MiniPrintTheWinnersViolations` /
/// `MiniPrintTheRivalViolations`): the count centered under the abbreviation. Quirks kept: a
/// zero fills `Len(Abbrev)` spaces even for a one-letter abbreviation (whose header cell is two
/// wide), and a fatal violation is marked `!`.
fn mini_cell_text(abbrev_len: usize, violations: i32, fatal: bool) -> String {
    if violations == 0 {
        return " ".repeat(abbrev_len);
    }
    let available = abbrev_len.max(2);
    let digits = violations.to_string();
    let leading = (available / 2).saturating_sub(digits.len());
    let trailing = available - available / 2;
    if fatal {
        format!(
            "{}{digits}!{}",
            " ".repeat(leading),
            " ".repeat(trailing - 1)
        )
    } else {
        format!("{}{digits}{}", " ".repeat(leading), " ".repeat(trailing))
    }
}

/// The 2 x 2 tableau VB6 prints after each minimal pair of a contradiction
/// (`PrintMiniTableaux.Main`, text file): `higher` in stratum 1, `lower` in stratum 2.
/// `None` is the unfilled evidence slot (form 0: no columns, empty candidates).
fn contradiction_mini_tableau_text(
    tableau: &Tableau,
    evidence: Option<MinimalPairEvidence>,
    higher: usize,
    lower: usize,
) -> String {
    let (winner, rival, columns) = match evidence {
        Some(MinimalPairEvidence {
            form_idx,
            rival_idx,
        }) => {
            let form = &tableau.forms[form_idx];
            (
                &form.candidates[form.winner_index()],
                Some(&form.candidates[rival_idx]),
                vec![higher, lower],
            )
        }
        None => return empty_mini_tableau_text(),
    };
    let rival = rival.expect("rival of a stored minimal pair");
    let first_column_width = winner.form.chars().count().max(rival.form.chars().count());
    // Constraints are separated by a solid line: the two sit in different strata.
    let separator = |position: usize| {
        if position + 1 < columns.len() {
            "|"
        } else {
            ""
        }
    };

    let mut out = String::from("\n");
    out.push_str(&" ".repeat(first_column_width + 2));
    for (position, &c) in columns.iter().enumerate() {
        let abbrev = tableau.constraints[c].abbrev();
        out.push_str(&abbrev);
        if abbrev.chars().count() == 1 {
            out.push(' ');
        }
        out.push_str(separator(position));
    }
    out.push('\n');

    let candidate_line = |marker: &str, candidate: &Candidate, is_rival: bool| {
        let name_width = candidate.form.chars().count();
        let mut line = format!(
            "{marker}{}{}",
            candidate.form,
            " ".repeat(first_column_width - name_width + 1)
        );
        let mut fatal_found = false;
        for (position, &c) in columns.iter().enumerate() {
            let abbrev_len = tableau.constraints[c].abbrev().chars().count();
            let count = candidate.violations[c];
            let fatal = is_rival && !fatal_found && count != 0 && count > winner.violations[c];
            fatal_found |= fatal;
            line.push_str(&mini_cell_text(abbrev_len, count, fatal));
            line.push_str(separator(position));
        }
        line.push('\n');
        line
    };
    out.push_str(&candidate_line(">", winner, false));
    out.push_str(&candidate_line("*", rival, true));
    out
}

/// `PrintMiniTableaux.Main` for form 0: nothing but the markers and two spaces.
fn empty_mini_tableau_text() -> String {
    "\n  \n> \n* \n".to_string()
}
