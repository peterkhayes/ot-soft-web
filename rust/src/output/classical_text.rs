//! Plain-text report for the classical algorithms (RCD, BCD, LFCD).
//!
//! Mirrors the text output of VB6 `PrintTableaux.bas` and `PrintMiniTableaux.bas`
//! (plus the diagnostic sections written by `RCD.bas`).

use super::ClassicalReportOptions;
use super::text_print::{SectionCounter, format_a_priori_rankings, nice_date_time_now, para};
use super::vb6_tableaux::{
    AxisPicker, TableauStyle, TableauxForm, TableauxInput, TableauxOptions, print_tableaux,
};
use crate::classical::{ConstraintNecessity, MiniTableau, MinimalPairEvidence, RCDResult};
use crate::options::TableauLayout;
use crate::tableau::{Candidate, Tableau};
use crate::winners;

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
                layout: TableauLayout::default(),
            },
        )
    }

    /// Generate formatted text output with full options.
    pub(crate) fn format_output_with_options(
        &self,
        tableau: &Tableau,
        filename: &str,
        opts: &ClassicalReportOptions,
    ) -> String {
        let ClassicalReportOptions {
            algorithm_name,
            apriori,
            diagnostics,
            layout,
        } = *opts;
        let mut output = String::new();
        let mut sections = SectionCounter::default();
        let mut axes = AxisPicker::default();

        self.fmt_text_header(&mut output, algorithm_name, filename);
        let problems = winners::find_subset_problems(tableau);
        if !problems.is_empty() {
            // VB6 `GoTo SkipHooeyPoint`: nothing but the problem report is printed.
            output.push_str(&super::classical_notes::subset_problems_text(
                tableau, &problems,
            ));
            return output;
        }
        let view = winners::deduce_winners(tableau);
        if view.more_than_one_winner {
            output.push_str(&sections.next_header("Cautionary Note"));
            output.push_str(&super::classical_notes::cautionary_note_text(
                algorithm_name,
                view.global_tie,
            ));
        }
        self.fmt_text_result(&mut output, &mut sections, tableau, diagnostics);

        if !apriori.is_empty() {
            output.push_str(&format_a_priori_rankings(tableau, apriori, &mut sections));
        }

        if self.success {
            output.push_str(&sections.next_header("Tableaux"));
            output.push_str(&self.tableaux_text(tableau, layout, true, &mut axes));

            if !self.constraint_necessity.is_empty() {
                self.fmt_text_necessity(&mut output, &mut sections, tableau, apriori);
            }

            if let Some(ref fred) = self.fred_result {
                output.push_str(&fred.format_section_fred(&mut sections));
            }

            if let Some(minis) = self.mini_tableaux_to_print() {
                output.push_str(&self.mini_tableaux_text(
                    tableau,
                    minis,
                    layout,
                    &mut sections,
                    &mut axes,
                ));
            }
        } else if diagnostics {
            // VB6 Main.frm:5370-5382: on failure only the optional diagnostics follow the Result.
            self.fmt_text_diagnostics(&mut output, &mut sections, tableau, layout, &mut axes);
        }
        output
    }

    pub(crate) fn fmt_text_header(&self, out: &mut String, algorithm_name: &str, filename: &str) {
        out.push_str(&format!(
            "Results of Applying {} to {}\n",
            algorithm_name, filename
        ));
        out.push_str("\n\n");

        out.push_str(&para(&nice_date_time_now()));
        out.push_str(crate::VERSION_STRING);
        out.push_str("\n\n");
    }

    pub(crate) fn fmt_text_result(
        &self,
        out: &mut String,
        sections: &mut SectionCounter,
        tableau: &Tableau,
        diagnostics: bool,
    ) {
        out.push_str(&sections.next_header("Result"));

        if !self.success {
            // VB6 SummarizeRankerResults (Main.frm:5589-5598): no strata are listed.
            out.push_str(&super::classical_notes::ranking_failure_text(diagnostics));
            return;
        }
        out.push_str("A ranking was found that generates the correct outputs.\n\n");

        for stratum in 1..=self.num_strata {
            out.push_str(&format!("   Stratum #{}\n", stratum));
            for (c_idx, &c_stratum) in self.constraint_strata.iter().enumerate() {
                if c_stratum == stratum
                    && let Some(constraint) = tableau.get_constraint(c_idx)
                {
                    out.push_str(&format!(
                        "      {:<42}{}\n",
                        constraint.full_name(),
                        constraint.abbrev()
                    ));
                }
            }
        }
    }

    /// The tableaux of every form (`PrintTableaux.Main`, text file), without a heading.
    pub(crate) fn tableaux_text(
        &self,
        tableau: &Tableau,
        layout: TableauLayout,
        exclamation_points: bool,
        axes: &mut AxisPicker,
    ) -> String {
        let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
        let forms: Vec<TableauxForm> = tableau.forms.iter().map(TableauxForm::from).collect();
        print_tableaux(
            TableauxInput {
                abbrevs: &abbrevs,
                strata: &self.constraint_strata,
                forms: &forms,
            },
            TableauxOptions {
                style: TableauStyle::Other,
                axis_mode: layout.axis_mode,
                sort_candidates_by_harmony: layout.sort_candidates_by_harmony,
                exclamation_points,
            },
            &mut SectionCounter::default(),
            axes,
        )
    }

    pub(crate) fn fmt_text_necessity(
        &self,
        out: &mut String,
        sections: &mut SectionCounter,
        tableau: &Tableau,
        apriori: &[Vec<bool>],
    ) {
        out.push_str(
            &sections.next_header("Status of Proposed Constraints:  Necessary or Unnecessary"),
        );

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
        out.push('\n');
        if num_deletable >= 2 {
            if self.check_mass_deletion(tableau, apriori) {
                out.push_str(&para(super::classical_notes::MASS_DELETION_POSSIBLE));
            } else {
                out.push('\n');
                out.push_str(&para(super::classical_notes::MASS_DELETION_IMPOSSIBLE));
            }
        }
    }

    /// The "Mini-Tableaux" section (`Fred.bas:PrepareMiniTableaux`): each winner-rival pair goes
    /// through `PrintTableaux.Main` on its own.
    pub(crate) fn mini_tableaux_text(
        &self,
        tableau: &Tableau,
        minis: &[MiniTableau],
        layout: TableauLayout,
        sections: &mut SectionCounter,
        axes: &mut AxisPicker,
    ) -> String {
        let mut out = sections.next_header("Mini-Tableaux");
        out.push_str(&para(super::classical_notes::MINI_TABLEAUX_INTRO));
        for mini in minis {
            let (sub_tableau, sub_result) = self.mini_subtableau(tableau, mini);
            out.push_str(&sub_result.tableaux_text(&sub_tableau, layout, false, axes));
        }
        if minis.is_empty() {
            out.push_str(&para(super::classical_notes::NO_MINI_TABLEAUX_MESSAGE));
        }
        out
    }

    // ── Diagnostics when ranking fails ───────────────────────────────────────

    /// Search for contradictory minimal pairs and format as text (VB6 `LookForMinimalPairs`,
    /// `Main.frm:6481`). Returns true if contradictions were found.
    pub(crate) fn fmt_text_contradictions(
        &self,
        out: &mut String,
        sections: &mut SectionCounter,
        tableau: &Tableau,
    ) -> bool {
        let pairs = Self::find_minimal_pair_evidence(tableau);
        let contradictions = pairs.contradictions();
        if contradictions.is_empty() {
            return false;
        }
        out.push_str(&sections.next_header("Contradiction Located"));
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
        sections: &mut SectionCounter,
        tableau: &Tableau,
        layout: TableauLayout,
        axes: &mut AxisPicker,
    ) {
        // VB6 always prints both headers, even when nothing survives the filter, and then uses
        // the standard tableau printer on the filtered data (Main.frm:7019-7097).
        out.push_str(&sections.next_header("Diagnostic Tableaux"));
        out.push_str(&super::classical_notes::diagnostic_tableaux_intro_text());
        out.push_str(&sections.next_header("Tableaux"));
        let (sub_tableau, sub_result) = self.diagnostic_subtableau(tableau);
        out.push_str(&sub_result.tableaux_text(&sub_tableau, layout, false, axes));
    }

    /// Top-level text diagnostics: try minimal pairs first, fall back to diagnostic tableaux.
    pub(crate) fn fmt_text_diagnostics(
        &self,
        out: &mut String,
        sections: &mut SectionCounter,
        tableau: &Tableau,
        layout: TableauLayout,
        axes: &mut AxisPicker,
    ) {
        if !self.fmt_text_contradictions(out, sections, tableau) {
            self.fmt_text_diagnostic_tableaux(out, sections, tableau, layout, axes);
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
