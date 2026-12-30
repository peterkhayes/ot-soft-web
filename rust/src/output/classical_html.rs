//! HTML report for the classical algorithms (RCD, BCD, LFCD).
//!
//! Mirrors the HTML output of VB6 `PrintTableaux.bas` / `PrintMiniTableaux.bas`.

use super::text_print::nice_date_time_now;
use super::vb6_tableaux::AxisPicker;
use super::{ClassicalReportOptions, FATAL_MARK, NO_FATAL_MARK};
use crate::classical::{ConstraintNecessity, MiniTableau, MinimalPairEvidence, RCDResult};
use crate::fred::FRedResult;
use crate::options::TableauLayout;
use crate::tableau::{InputForm, Tableau};
use crate::winners;

/// Embedded CSS for the HTML tableau document.
const HTML_STYLE: &str = r#"<style>
body { font-family: sans-serif; padding: 1.5em; max-width: 1200px; margin: 0 auto; }
h1 { font-size: 1.1em; font-weight: bold; }
h2 { font-size: 1em; font-weight: bold; margin-top: 1.5em; }
pre { font-family: monospace; white-space: pre-wrap; font-size: 0.9em; }
table { border-collapse: collapse; margin: 1em 0; }
td, th { padding: 3px 10px; border: 1px solid #ddd; text-align: center;
         font-family: monospace; white-space: nowrap; }
th { font-weight: bold; background-color: #f5f5f5; }
td:first-child, th:first-child { text-align: left; border: 1px solid #ddd; }
.necessity-table td { border: none; padding: 1px 12px 1px 0; }
.cl4 { border-right: 2px solid #888; background-color: #CCCCCC; }
.cl8 { border-right: 2px solid #888; }
.cl9 { background-color: #CCCCCC; }
.cl10 { }
.stratum-break { border-top: 2px solid #888; }
.success { color: #2d7a2d; }
.failure { color: #cc0000; }
.warning { background: #fff8dc; border-left: 4px solid #f0c040; padding: 0.5em 1em; }
</style>"#;

/// Escape a string for safe inclusion in HTML content.
/// A table of plain text cells, as `s.PrintHTMTable` prints them (s.bas:266-327): empty cells
/// become `&nbsp;` so that they get borders.
/// `bold_top_row` is `PrintHTMTable`'s `BoldTopRow`.
pub(crate) fn html_text_table(rows: &[Vec<String>], bold_top_row: bool) -> String {
    let mut out = String::from("<table>\n");
    for (row_idx, row) in rows.iter().enumerate() {
        out.push_str("<tr>\n");
        for cell in row {
            let cell = if cell.is_empty() {
                "&nbsp;".to_string()
            } else {
                html_escape(cell)
            };
            let cell = if bold_top_row && row_idx == 0 {
                format!("<b>{cell}</b>")
            } else {
                cell
            };
            out.push_str(&format!("<td>\n{cell}\n</td>\n"));
        }
        out.push_str("</tr>\n");
    }
    out.push_str("</table>\n");
    out
}

pub(crate) fn html_escape(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

/// Choose the CSS class for a violation cell based on position and shading state.
///
/// Mirrors VB6 classes cl4/cl8/cl9/cl10:
/// - cl4: shaded + right border (stratum separator)
/// - cl8: unshaded + right border (stratum separator)
/// - cl9: shaded, no right border
/// - cl10: unshaded, no right border
pub(crate) fn html_cell_class(
    is_shaded: bool,
    is_last_col: bool,
    has_right_border: bool,
) -> &'static str {
    match (is_last_col, is_shaded, has_right_border) {
        (true, true, _) => "cl9",
        (true, false, _) => "cl10",
        (false, true, true) => "cl4",
        (false, false, true) => "cl8",
        (false, true, false) => "cl9",
        (false, false, false) => "cl10",
    }
}

/// Header cell of a tableau (VB6 `PrintTableaux.Main`, `<TD ALIGN=Center>`): the cell carries a
/// class only when a solid stratum line follows it (`<p class="test cl8">`); otherwise none.
fn html_header_cell(label: &str, has_border: bool) -> String {
    let class = if has_border { " class=\"cl8\"" } else { "" };
    format!("    <th{class}>{}</th>\n", html_escape(label))
}

/// Whether VB6 prints a count as a number instead of asterisks (a minus sign counts as a digit).
fn has_several_digits(violations: i32) -> bool {
    !(0..10).contains(&violations)
}

/// Format a violation count as HTML content using VB6's asterisk notation.
///
/// - 0 violations → `&nbsp;`
/// - 1–9 violations → repeated asterisks (e.g., `**` for 2)
/// - ≥10 violations → the number
/// - Fatal violations → asterisks up to `winner_viols + 1`, then `!`, then remaining
pub(crate) fn format_html_viol(
    viols: i32,
    winner_viols: i32,
    is_fatal: bool,
    fatal_mark: char,
) -> String {
    if viols == 0 {
        return "&nbsp;".to_string();
    }
    if has_several_digits(viols) {
        return if is_fatal {
            format!("{viols}{fatal_mark}")
        } else {
            viols.to_string()
        };
    }
    // Safe: we already returned for viols < 0 above
    let v = viols as usize;
    if is_fatal {
        let before = (winner_viols + 1).max(0) as usize;
        let after = v.saturating_sub(before);
        format!("{}{fatal_mark}{}", "*".repeat(before), "*".repeat(after))
    } else {
        "*".repeat(v)
    }
}

/// Second column of the ERC table (Fred.bas:866).
const MUST_DOMINATE_HEADER: &str = "Must dominate these constraints";

/// What `PrintTableaux` needs to draw one form: indices are in printing order, the winner first.
struct FormTable<'a> {
    form: &'a InputForm,
    constraints: &'a [usize],
    candidates: &'a [usize],
    /// `mEx`, printed after a rival's fatal violation.
    fatal_mark: char,
}

impl RCDResult {
    // ── HTML output ──────────────────────────────────────────────────────────

    /// Generate an HTML document containing styled tableaux for this RCD result.
    pub fn format_html_output(&self, tableau: &Tableau, filename: &str) -> String {
        self.format_html_output_full(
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

    /// Generate an HTML document with full options including a priori data.
    pub(crate) fn format_html_output_full(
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
        let mut axes = AxisPicker::default();
        let mut out = String::new();
        let mut section = 0usize;

        self.fmt_html_header(&mut out, algorithm_name, filename);
        let problems = winners::find_subset_problems(tableau);
        if !problems.is_empty() {
            out.push_str(&super::classical_notes::subset_problems_html(
                tableau, &problems,
            ));
            out.push_str("</body>\n</html>\n");
            return out;
        }
        let view = winners::deduce_winners(tableau);
        if view.more_than_one_winner {
            section += 1;
            out.push_str(&format!("<h2>{}. Cautionary Note</h2>\n", section));
            out.push_str(&super::classical_notes::cautionary_note_html(
                algorithm_name,
                view.global_tie,
            ));
        }
        self.fmt_html_result(&mut out, &mut section, tableau, diagnostics);

        if !apriori.is_empty() {
            Self::fmt_html_apriori(&mut out, &mut section, tableau, apriori);
        }

        if self.success {
            section += 1;
            out.push_str(&format!("<h2>{section}. Tableaux</h2>\n"));
            out.push_str(&self.html_tableaux(tableau, layout, FATAL_MARK, &mut axes));

            if !self.constraint_necessity.is_empty() {
                self.fmt_html_necessity(&mut out, &mut section, tableau, apriori);
            }

            if let Some(ref fred) = self.fred_result {
                Self::fmt_html_fred(&mut out, &mut section, fred);
            }

            if let Some(minis) = self.mini_tableaux_to_print() {
                self.fmt_html_mini_tableaux(
                    &mut out,
                    &mut section,
                    tableau,
                    minis,
                    layout,
                    &mut axes,
                );
            }
        } else if diagnostics {
            // VB6 Main.frm:5370-5382: on failure only the optional diagnostics follow the Result.
            self.fmt_html_diagnostics(&mut out, &mut section, tableau, layout, &mut axes);
        }

        out.push_str("</body>\n</html>\n");
        out
    }

    pub(crate) fn fmt_html_header(&self, out: &mut String, algorithm_name: &str, filename: &str) {
        // Title: VB6 `InitiateHTML` (PrintTableaux.bas:72), without the release date.
        out.push_str("<!DOCTYPE html>\n<html>\n<head>\n");
        out.push_str(crate::vb6::text::HTML_META_CHARSET_UTF8);
        out.push('\n');
        out.push_str(&format!(
            "<title>OTSoft {} {}</title>\n",
            crate::VERSION_NUMBER,
            html_escape(filename)
        ));
        out.push_str(HTML_STYLE);
        out.push_str("\n</head>\n<body>\n");

        out.push_str(&format!(
            "<h1>Results of Applying {} to {}</h1>\n",
            html_escape(algorithm_name),
            html_escape(filename),
        ));
        out.push_str(&format!("<p>{}</p>\n", nice_date_time_now()));
        out.push_str(&format!("<p>{}</p>\n", crate::VERSION_STRING));
    }

    pub(crate) fn fmt_html_result(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
        diagnostics: bool,
    ) {
        *section += 1;
        out.push_str(&format!("<h2>{}. Result</h2>\n", section));
        if !self.success {
            // VB6 SummarizeRankerResults (Main.frm:5589-5598): no strata are listed.
            out.push_str(&super::classical_notes::ranking_failure_html(diagnostics));
            return;
        }
        out.push_str(
            "<p class=\"success\">A ranking was found that generates the correct outputs.</p>\n",
        );
        out.push_str("<table>\n");
        out.push_str("  <tr><td><b>Stratum</b></td><td><b>Constraint Name</b></td><td><b>Abbreviation</b></td></tr>\n");
        for stratum in 1..=self.num_strata {
            let mut first_in_stratum = true;
            for (c_idx, &c_stratum) in self.constraint_strata.iter().enumerate() {
                if c_stratum == stratum
                    && let Some(constraint) = tableau.get_constraint(c_idx)
                {
                    let stratum_label = if first_in_stratum {
                        format!("Stratum #{stratum}")
                    } else {
                        "&nbsp;".to_string()
                    };
                    out.push_str(&format!(
                        "  <tr><td>{}</td><td>{}</td><td>{}</td></tr>\n",
                        stratum_label,
                        html_escape(&constraint.full_name()),
                        html_escape(&constraint.abbrev()),
                    ));
                    first_in_stratum = false;
                }
            }
        }
        out.push_str("</table>\n");
    }

    pub(crate) fn fmt_html_apriori(
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
        apriori: &[Vec<bool>],
    ) {
        *section += 1;
        out.push_str(&format!("<h2>{}. A Priori Rankings</h2>\n", section));
        out.push_str(
            "<p>In the following table, &quot;yes&quot; means that the constraint of the indicated row \
             was marked a priori to dominate the constraint in the given column.</p>\n",
        );
        let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
        out.push_str("<table>\n  <tr>\n    <th></th>\n");
        for abbrev in &abbrevs {
            out.push_str(&format!("    <th>{}</th>\n", html_escape(abbrev)));
        }
        out.push_str("  </tr>\n");
        for (i, row) in apriori.iter().enumerate() {
            out.push_str(&format!(
                "  <tr>\n    <th>{}</th>\n",
                html_escape(&abbrevs[i])
            ));
            for &dominates in row {
                let cell = if dominates { "yes" } else { "" };
                out.push_str(&format!("    <td>{}</td>\n", cell));
            }
            out.push_str("  </tr>\n");
        }
        out.push_str("</table>\n");
    }

    /// The tableaux of every form (`PrintTableaux.Main`, HTML file), without a heading.
    pub(crate) fn html_tableaux(
        &self,
        tableau: &Tableau,
        layout: TableauLayout,
        fatal_mark: char,
        axes: &mut AxisPicker,
    ) -> String {
        let sorted = self.sorted_constraint_indices(tableau.constraints.len());
        let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
        let names: Vec<Vec<&str>> = tableau
            .forms
            .iter()
            .map(|form| form.candidates.iter().map(|c| c.form.as_str()).collect())
            .collect();
        let reversal = axes.pick(abbrevs.iter().map(String::as_str), &names, layout.axis_mode);
        tableau
            .forms
            .iter()
            .zip(reversal)
            .map(|(form, reversed)| {
                let candidates =
                    self.sorted_candidate_indices(form, &sorted, layout.sort_candidates_by_harmony);
                let table = FormTable {
                    form,
                    constraints: &sorted,
                    candidates: &candidates,
                    fatal_mark,
                };
                if reversed {
                    self.format_html_reversed_form_table(tableau, &table)
                } else {
                    self.format_html_form_table(tableau, &table)
                }
            })
            .collect()
    }

    pub(crate) fn fmt_html_necessity(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
        apriori: &[Vec<bool>],
    ) {
        *section += 1;
        out.push_str(&format!(
            "<h2>{}. Status of Proposed Constraints: Necessary or Unnecessary</h2>\n",
            section,
        ));
        out.push_str("<table class=\"necessity-table\">\n<tbody>\n");
        out.push_str("  <tr><td><b>Constraint</b></td><td><b>Status</b></td></tr>\n");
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
                    ConstraintNecessity::UnnecessaryButShownForFaithfulness => {
                        "Not necessary (but included to show Faithfulness violations of a winning candidate)"
                    }
                    ConstraintNecessity::CompletelyUnnecessary => "Not necessary",
                };
                out.push_str(&format!(
                    "  <tr><td>{}</td><td>{}</td></tr>\n",
                    html_escape(&constraint.full_name()),
                    html_escape(status),
                ));
            }
        }
        out.push_str("</tbody>\n</table>\n");
        let num_deletable = self
            .constraint_necessity
            .iter()
            .filter(|n| **n != ConstraintNecessity::Necessary)
            .count();
        if num_deletable >= 2 {
            let note = if self.check_mass_deletion(tableau, apriori) {
                super::classical_notes::MASS_DELETION_POSSIBLE
            } else {
                super::classical_notes::MASS_DELETION_IMPOSSIBLE
            };
            out.push_str(&format!("<p>{}</p>\n", note.replace("PARA", "")));
        }
    }

    pub(crate) fn fmt_html_fred(out: &mut String, section: &mut usize, fred: &FRedResult) {
        *section += 1;
        out.push_str(&format!(
            "<h2>{}. Ranking Arguments, based on the Fusional Reduction Algorithm</h2>\n",
            section,
        ));

        let basis_name = if fred.use_skeletal_basis {
            "Skeletal Basis"
        } else {
            "Most Informative Basis"
        };
        let purpose = if fred.use_skeletal_basis {
            "keep each final ranking argument as pithy as possible"
        } else {
            "minimize the set of final ranking arguments"
        };
        out.push_str(&format!(
            "<p>This run sought to obtain the {basis_name}, intended to {purpose}.</p>\n"
        ));

        // `FormTheOriginalERCs` gave up: only its warning follows (Fred.bas:188-259).
        if let Some(abort) = &fred.abort {
            out.push_str(&format!(
                "<p>{}</p>\n",
                html_escape(&abort.message().replace("PARA", ""))
            ));
            return;
        }

        if fred.verbose {
            out.push_str("<p>Original set of ERCs</p>\n");
            out.push_str(&html_text_table(&fred.original_ercs_rows(), true));
            out.push_str("<p>Recursive ranking search</p>\n");
            out.push_str(&fred.trace_html());
            *section += 1;
            out.push_str(&format!(
                "<h2>{}. Ranking argumentation:  Final result</h2>\n",
                section
            ));
            if !fred.failure {
                out.push_str(&format!(
                    "<p>The following set of ERCs forms the {} for the ERC set as a whole, \
                     and thus encapsulates the available ranking information.</p>\n",
                    html_escape(fred.basis_name()),
                ));
            }
        } else if fred.failure_kind == Some(crate::fred::FredFailure::NoL) {
            out.push_str("<p>The fused ERC set has no L.  This means that any ranking will work; there are no ranking arguments here.</p>\n");
        }
        if fred.failure {
            out.push_str(
                "<p>The constraints cannot be ranked to yield the desired outcomes.</p>\n",
            );
            if fred.verbose {
                out.push_str("<p>Here are the ERCs found up to the point of failure.</p>\n");
            }
        }

        // Verbose: the bare ERCs in a two-column table (Fred.bas:862-898).
        if fred.verbose {
            let mut rows = vec![vec![
                "This constraint".to_string(),
                MUST_DOMINATE_HEADER.to_string(),
            ]];
            // VB6 forgets to count the header row, so the first ERC replaces "This constraint".
            for (row, erc) in fred.ercs_in_report_order().into_iter().enumerate() {
                match rows.get_mut(row) {
                    Some(header) => header[0] = erc,
                    None => rows.push(vec![erc, String::new()]),
                }
            }
            out.push_str(&html_text_table(&rows, false));
        }

        out.push_str("<p>The final rankings obtained are as follows:</p>\n");
        let mut rankings: Vec<Vec<String>> = fred
            .ranking_strings()
            .into_iter()
            .map(|ranking| vec![ranking, String::new()])
            .collect();
        // VB6 reuses the ERC table, header included.
        if fred.verbose
            && let Some(first) = rankings.first_mut()
        {
            first[1] = MUST_DOMINATE_HEADER.to_string();
        }
        out.push_str(&html_text_table(&rankings, false));
    }

    pub(crate) fn fmt_html_mini_tableaux(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
        minis: &[MiniTableau],
        layout: TableauLayout,
        axes: &mut AxisPicker,
    ) {
        *section += 1;
        out.push_str(&format!("<h2>{}. Mini-Tableaux</h2>\n", section));
        out.push_str(&format!(
            "<p>{}</p>\n",
            super::classical_notes::MINI_TABLEAUX_INTRO.replace("PARA", "")
        ));
        for mini in minis {
            let (sub_tableau, sub_result) = self.mini_subtableau(tableau, mini);
            out.push_str(&sub_result.html_tableaux(&sub_tableau, layout, NO_FATAL_MARK, axes));
        }
        if minis.is_empty() {
            out.push_str(&format!(
                "<p>{}</p>\n",
                super::classical_notes::NO_MINI_TABLEAUX_MESSAGE.replace("PARA", "")
            ));
        }
    }

    /// Render a single input form as an HTML tableau table.
    ///
    /// `sorted` is the list of constraint indices sorted by stratum (from
    /// `sorted_constraint_indices`), matching VB6's `SortTheConstraints`.
    fn format_html_form_table(&self, tableau: &Tableau, table: &FormTable) -> String {
        let FormTable {
            form,
            constraints: sorted,
            candidates: sorted_cands,
            fatal_mark,
        } = *table;
        let winner_idx = Some(form.winner_index());
        let num_constraints = sorted.len();
        let mut out = String::new();

        out.push_str("<table>\n");

        // Header row: input form + constraint abbreviations (in sorted stratum order)
        out.push_str("  <tr>\n");
        out.push_str(&format!("    <th>/{}/:</th>\n", html_escape(&form.input)));
        for (pos, &c_idx) in sorted.iter().enumerate() {
            let is_last = pos + 1 == num_constraints;
            let next_stratum = if is_last {
                usize::MAX
            } else {
                self.constraint_strata[sorted[pos + 1]]
            };
            let has_border = !is_last && self.constraint_strata[c_idx] != next_stratum;
            out.push_str(&html_header_cell(
                &tableau.constraints[c_idx].abbrev(),
                has_border,
            ));
        }
        out.push_str("  </tr>\n");

        // Compute winner shading point (sorted position where all losers are dead).
        // Cells strictly after this position are shaded in the winner row.
        let winner_shading_point: usize = if let Some(wi) = winner_idx {
            let winner = &form.candidates[wi];
            let losers: Vec<usize> = sorted_cands.iter().copied().filter(|&i| i != wi).collect();
            if losers.is_empty() {
                usize::MAX
            } else {
                let mut dead = vec![false; losers.len()];
                let mut found = usize::MAX;
                for (pos, &c_idx) in sorted.iter().enumerate() {
                    for (l_pos, &l_idx) in losers.iter().enumerate() {
                        if form.candidates[l_idx].violations[c_idx] > winner.violations[c_idx] {
                            dead[l_pos] = true;
                        }
                    }
                    if dead.iter().all(|&d| d) {
                        found = pos;
                        break;
                    }
                }
                found
            }
        } else {
            usize::MAX
        };

        // Candidate rows (in sorted order: winner first, rivals by harmony)
        for &orig_cand_idx in sorted_cands {
            let candidate = &form.candidates[orig_cand_idx];
            let is_winner = Some(orig_cand_idx) == winner_idx;
            out.push_str("  <tr>\n");

            // Candidate label cell
            let label = if is_winner {
                format!("&#x261E;&nbsp;{}", html_escape(&candidate.form))
            } else {
                format!("&nbsp;&nbsp;&nbsp;{}", html_escape(&candidate.form))
            };
            out.push_str(&format!("    <td>{label}</td>\n"));

            if is_winner {
                // Winner row: shade cells strictly after the winner shading point
                for (pos, &c_idx) in sorted.iter().enumerate() {
                    let is_shaded = pos > winner_shading_point;
                    let is_last = pos + 1 == num_constraints;
                    let next_stratum = if is_last {
                        usize::MAX
                    } else {
                        self.constraint_strata[sorted[pos + 1]]
                    };
                    let has_border = !is_last && self.constraint_strata[c_idx] != next_stratum;
                    let class = html_cell_class(is_shaded, is_last, has_border);
                    let content =
                        format_html_viol(candidate.violations[c_idx], 0, false, FATAL_MARK);
                    out.push_str(&format!("    <td class=\"{class}\">{content}</td>\n"));
                }
            } else {
                // Loser row: find first fatal violation (in sorted order), shade cells after it.
                // The fatal cell itself is NOT shaded (style chosen before flag is set).
                let first_fatal = if let Some(wi) = winner_idx {
                    let winner = &form.candidates[wi];
                    sorted
                        .iter()
                        .position(|&c_idx| candidate.violations[c_idx] > winner.violations[c_idx])
                } else {
                    None
                };

                let mut fatal_seen = false;
                for (pos, &c_idx) in sorted.iter().enumerate() {
                    let is_fatal = first_fatal == Some(pos);
                    // Shade based on fatal_seen BEFORE updating it (matches VB6 behavior)
                    let is_shaded = fatal_seen;
                    let is_last = pos + 1 == num_constraints;
                    let next_stratum = if is_last {
                        usize::MAX
                    } else {
                        self.constraint_strata[sorted[pos + 1]]
                    };
                    let has_border = !is_last && self.constraint_strata[c_idx] != next_stratum;
                    let class = html_cell_class(is_shaded, is_last, has_border);
                    let winner_viols = winner_idx
                        .map(|wi| form.candidates[wi].violations[c_idx])
                        .unwrap_or(0);
                    let violations = candidate.violations[c_idx];
                    let content = if is_fatal && has_several_digits(violations) {
                        // VB6 forgets the number here (`PrintTableaux.bas:762-766`), though not
                        // in the reversed and mini-tableaux.
                        fatal_mark.to_string()
                    } else {
                        format_html_viol(violations, winner_viols, is_fatal, fatal_mark)
                    };
                    out.push_str(&format!("    <td class=\"{class}\">{content}</td>\n"));
                    if is_fatal {
                        fatal_seen = true;
                    }
                }
            }

            out.push_str("  </tr>\n");
        }

        out.push_str("</table>\n\n");
        out
    }

    /// Render a single input form as a transposed HTML tableau table.
    ///
    /// In this layout, the first row shows the input + candidate names as columns,
    /// and each subsequent row shows one constraint with violations per candidate.
    /// `sorted` is the list of constraint indices sorted by stratum (from
    /// `sorted_constraint_indices`), matching VB6's `SortTheConstraints`.
    fn format_html_reversed_form_table(&self, tableau: &Tableau, table: &FormTable) -> String {
        let FormTable {
            form,
            constraints: sorted,
            candidates: sorted_cands,
            fatal_mark,
        } = *table;
        let winner_idx = form.winner_index();
        let winner = &form.candidates[winner_idx];
        let first_fatal = |cand: usize| {
            sorted
                .iter()
                .copied()
                .find(|&c| form.candidates[cand].violations[c] > winner.violations[c])
        };
        let mut out = String::new();

        out.push_str("<table>\n");

        // Header row: input form + candidate names as columns (sorted)
        out.push_str("  <tr>\n");
        out.push_str(&format!("    <th>{}</th>\n", html_escape(&form.input)));
        for &orig_cand_idx in sorted_cands {
            let candidate = &form.candidates[orig_cand_idx];
            let is_winner = orig_cand_idx == winner_idx;
            let label = if is_winner {
                format!("&#x261E;&nbsp;{}", html_escape(&candidate.form))
            } else {
                html_escape(&candidate.form)
            };
            out.push_str(&format!("    <th>{label}</th>\n"));
        }
        out.push_str("  </tr>\n");

        // One row per constraint (in sorted stratum order)
        for (pos, &c_idx) in sorted.iter().enumerate() {
            // Stratum separator: add a visual break between strata via a class
            let stratum_break =
                pos > 0 && self.constraint_strata[c_idx] != self.constraint_strata[sorted[pos - 1]];

            out.push_str("  <tr>\n");
            let th_class = if stratum_break {
                " class=\"stratum-break\""
            } else {
                ""
            };
            out.push_str(&format!(
                "    <th{}>{}</th>\n",
                th_class,
                html_escape(&tableau.constraints[c_idx].abbrev()),
            ));

            for &orig_cand_idx in sorted_cands {
                let viols = form.candidates[orig_cand_idx].violations[c_idx];
                let is_fatal = first_fatal(orig_cand_idx) == Some(c_idx);
                let content =
                    format_html_viol(viols, winner.violations[c_idx], is_fatal, fatal_mark);
                let td_class = if stratum_break {
                    " class=\"stratum-break\""
                } else {
                    ""
                };
                out.push_str(&format!("    <td{td_class}>{content}</td>\n"));
            }
            out.push_str("  </tr>\n");
        }

        out.push_str("</table>\n\n");
        out
    }

    /// Search for contradictory minimal pairs and format as HTML.
    /// Returns true if contradictions were found.
    pub(crate) fn fmt_html_contradictions(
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
        out.push_str(&format!("<h2>{}. Contradiction Located</h2>\n", section));
        out.push_str("<p>The problem can be localized in the form of one or more minimal pairs that cannot be consistently ranked.</p>\n");

        for (outer, inner) in contradictions {
            out.push_str("<p>The following is a contradiction:</p>\n");
            for (higher, lower, first_direction) in [(outer, inner, true), (inner, outer, false)] {
                out.push_str(&format!(
                    "<p>The ranking {} &gt;&gt; {} is needed, because ",
                    html_escape(&tableau.constraints[higher].full_name()),
                    html_escape(&tableau.constraints[lower].full_name()),
                ));
                for argument in pairs.arguments(higher, lower, first_direction) {
                    if argument.show_derivation {
                        Self::fmt_html_derivation(out, tableau, argument.evidence);
                    }
                    // VB6 prints a mini-tableau for every slot, filled or not.
                    match argument.evidence {
                        Some(evidence) => self.fmt_html_contradiction_mini_tableau(
                            out, tableau, &evidence, higher, lower,
                        ),
                        None => Self::fmt_html_empty_contradiction_mini_tableau(out),
                    }
                }
                out.push_str("</p>\n");
            }
        }
        true
    }

    /// Format a derivation line for HTML output. An unfilled evidence slot reads form 0: all empty.
    pub(crate) fn fmt_html_derivation(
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
        out.push_str(&format!(
            "/{}/  --&gt;  [{}], not *[{}]",
            html_escape(input),
            html_escape(winner),
            html_escape(rival),
        ));
    }

    /// The mini-tableau of an unfilled evidence slot (form 0, `PrintMiniTableaux.Main`): the
    /// same 3 x 3 layout as a real one (`ReDim Table(3, 3)`) with every cell empty, apart from
    /// the winner's pointing finger.
    fn fmt_html_empty_contradiction_mini_tableau(out: &mut String) {
        out.push_str("<table>\n  <tr>\n");
        for _ in 0..3 {
            out.push_str("    <th></th>\n");
        }
        out.push_str("  </tr>\n  <tr>\n    <td>&#x261E;&nbsp;</td>\n");
        out.push_str(&"    <td></td>\n".repeat(2));
        out.push_str("  </tr>\n  <tr>\n    <td>&nbsp;&nbsp;&nbsp;</td>\n");
        out.push_str(&"    <td></td>\n".repeat(2));
        out.push_str("  </tr>\n</table>\n");
    }

    /// Format a 2-constraint mini-tableau for a contradiction in HTML.
    ///
    /// Shows only the two constraints involved, with the winner and rival.
    /// `higher` is assigned stratum 1, `lower` stratum 2 (matching VB6 FakeStrata).
    pub(crate) fn fmt_html_contradiction_mini_tableau(
        &self,
        out: &mut String,
        tableau: &Tableau,
        evidence: &MinimalPairEvidence,
        higher: usize,
        lower: usize,
    ) {
        let MinimalPairEvidence {
            form_idx,
            rival_idx,
        } = *evidence;
        let form = &tableau.forms[form_idx];
        let winner_idx = form.winner_index();
        let winner = &form.candidates[winner_idx];
        let rival = &form.candidates[rival_idx];
        let constraints = [higher, lower];

        out.push_str("<table>\n  <tr>\n");
        out.push_str(&format!("    <th>{}</th>\n", html_escape(&form.input)));
        for &c_idx in &constraints {
            out.push_str(&format!(
                "    <th>{}</th>\n",
                html_escape(&tableau.constraints[c_idx].abbrev())
            ));
        }
        out.push_str("  </tr>\n");

        // Winner row
        out.push_str("  <tr>\n");
        out.push_str(&format!(
            "    <td>&#x261E;&nbsp;{}</td>\n",
            html_escape(&winner.form)
        ));
        for &c_idx in &constraints {
            let content = format_html_viol(winner.violations[c_idx], 0, false, FATAL_MARK);
            out.push_str(&format!("    <td>{content}</td>\n"));
        }
        out.push_str("  </tr>\n");

        // Rival row
        out.push_str("  <tr>\n");
        out.push_str(&format!(
            "    <td>&nbsp;&nbsp;&nbsp;{}</td>\n",
            html_escape(&rival.form)
        ));
        let winner_higher_viols = winner.violations[higher];
        for &c_idx in &constraints {
            let is_fatal = rival.violations[c_idx] > winner.violations[c_idx];
            let content = format_html_viol(
                rival.violations[c_idx],
                if c_idx == higher {
                    winner_higher_viols
                } else {
                    0
                },
                is_fatal,
                FATAL_MARK,
            );
            out.push_str(&format!("    <td>{content}</td>\n"));
        }
        out.push_str("  </tr>\n</table>\n");
    }

    /// Format diagnostic tableaux for HTML output.
    pub(crate) fn fmt_html_diagnostic_tableaux(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
        layout: TableauLayout,
        axes: &mut AxisPicker,
    ) {
        // VB6 always prints both headers, even when nothing survives the filter, and then uses
        // the standard tableau printer on the filtered data (Main.frm:7019-7097).
        *section += 1;
        out.push_str(&format!("<h2>{}. Diagnostic Tableaux</h2>\n", section));
        out.push_str(&super::classical_notes::diagnostic_tableaux_intro_html());
        let (sub_tableau, sub_result) = self.diagnostic_subtableau(tableau);
        *section += 1;
        out.push_str(&format!("<h2>{section}. Tableaux</h2>\n"));
        out.push_str(&sub_result.html_tableaux(&sub_tableau, layout, NO_FATAL_MARK, axes));
    }

    /// Top-level HTML diagnostics: try minimal pairs first, fall back to diagnostic tableaux.
    pub(crate) fn fmt_html_diagnostics(
        &self,
        out: &mut String,
        section: &mut usize,
        tableau: &Tableau,
        layout: TableauLayout,
        axes: &mut AxisPicker,
    ) {
        if !self.fmt_html_contradictions(out, section, tableau) {
            self.fmt_html_diagnostic_tableaux(out, section, tableau, layout, axes);
        }
    }
}
