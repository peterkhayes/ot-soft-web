//! GLA text reports, mirroring VB6 `boersma.frm`: the draft results file (`RunGLA`,
//! `PrintAHeader`, `PrintGLAResults`, `GLATestGrammar`'s matchup, `PrepareApproximateTableaux`,
//! `PrintPairwiseRankingProbabilities`, `PrintActiveConstraints`, `PrintFinalDetails`), the
//! auxiliary files (`TabbedOutput.txt`, `MostRecentRankingValues.txt`), the `CollateRuns.txt`
//! records of `MultipleRuns`, and the progress box (`GLAReportProgress`). Section order and
//! wording follow VB6 exactly, including its quirks.

use super::duplicate_violations::duplicate_violations_section;
use super::hasse::lookup_gla_probability_481;
use super::text_print::{
    SectionCounter, TestProgressCadence, centered_text_table, fill_string_to, four_dec_places,
    int8, learning_cycle_line, nice_date_time, para, progress_value_lines, test_progress_text,
    text_table, three_dec_places, three_dec_places_double,
};
use super::vb6_tableaux::{
    ApproximateCandidate, AxisPicker, TableauStyle, TableauxForm, TableauxInput, TableauxOptions,
    approximate_form, print_tableaux, pseudostrata,
};
use crate::gla::GlaResult;
use crate::learning::likelihood::ZERO_PROBABILITY_CAUTION;
use crate::learning::schedule::LearningStage;
use crate::tableau::Tableau;
use crate::vb6::num::{print_double, print_long, print_single, str_long, str_single};
use crate::vb6::sort::descending_slot_order;
use wasm_bindgen::prelude::*;

const TAB: &str = "\t";
/// `FillStringTo` padding after the longest abbreviation in "Ranking Values Found".
const VALUE_NAME_PADDING: usize = 2;
/// Gap between the abbreviation and the value in "Ranking Values Found".
const VALUE_GAP: &str = "   ";
/// Gap between the columns of the matchup table.
const MATCHUP_GAP: &str = "   ";
/// Extra width VB6 reserves for the rival's `   ` indent when lining up the matchup.
const MATCHUP_RIVAL_INDENT: usize = 3;
/// `PrepareApproximateTableaux`: amplification of the constraint ranked above a near-certain one.
const CERTAIN_AMPLIFICATION: &str = "(1)";
/// Column headings of `TabbedOutput.txt`'s matchup section.
const TABBED_HEADINGS: [&str; 9] = [
    "Input#",
    "Input",
    "Cand#",
    "Cand",
    "Freq. from input file",
    "Learning tokens",
    "Output of grammar test",
    "Target proportion",
    "Predicted proportion",
];
/// `GLATestGrammar` heading for the lined-up columns.
const SOT_MATCHUP_HEADINGS: &str = "Input Fr. Gen Fr.  Input #     Gen. #";
const MAXENT_MATCHUP_HEADINGS: &str = "Input Fr.  P     Input #";

impl GlaResult {
    fn framework_name(&self) -> &'static str {
        if self.maxent_mode {
            "MaxEnt"
        } else {
            "Stochastic OT"
        }
    }

    fn value_label(&self) -> &'static str {
        if self.maxent_mode {
            "Weights"
        } else {
            "Ranking Values"
        }
    }

    /// `PrintAHeader`.
    fn format_header(&self, filename: &str, now: chrono::NaiveDateTime) -> String {
        let mut out = format!(
            "Result of Applying Gradual Learning Algorithm -- {} to {filename}\n\n",
            self.framework_name()
        );
        out.push_str(&para(&nice_date_time(now)));
        out.push_str(&para(crate::VERSION_STRING));
        out.push_str(&para(if self.maxent_mode {
            "The GLA was used to find best-fit MaxEnt weights in gradual fashion, as in J\u{e4}ger (2004)."
        } else {
            "The GLA was used to find best-fit ranking values for a Stochastic OT grammar (Boersma 1998)."
        }));
        out
    }

    /// `PrintGLAResults` (draft part): unsorted, in file order.
    fn format_values_found(&self, tableau: &Tableau, sections: &mut SectionCounter) -> String {
        let mut out = sections.next_header(&format!("{} Found", self.value_label()));
        let longest = tableau
            .constraints
            .iter()
            .map(|c| c.abbrev().chars().count())
            .max()
            .unwrap_or(0);
        for (constraint, &value) in tableau.constraints.iter().zip(&self.ranking_values) {
            out.push_str(&fill_string_to(
                &constraint.abbrev(),
                longest + VALUE_NAME_PADDING,
            ));
            out.push_str(VALUE_GAP);
            out.push_str(&four_dec_places(value));
            out.push('\n');
        }
        out
    }

    /// `PercentageInInput`: each candidate's share of its form's input frequency.
    fn input_proportions(form: &crate::tableau::InputForm) -> Vec<f64> {
        let total: f64 = form.candidates.iter().map(|c| c.frequency).sum();
        form.candidates
            .iter()
            .map(|c| {
                if total > 0.0 {
                    c.frequency / total
                } else {
                    0.0
                }
            })
            .collect()
    }

    /// `mActualFrequencyPerInput`: learning tokens drawn for a form.
    fn tokens_for_form(&self, form_index: usize) -> usize {
        self.actual_frequency_share
            .get(form_index)
            .map_or(0, |tokens| tokens.iter().sum())
    }

    /// One candidate row of "Matchup to Input Frequencies".
    fn format_matchup_row(
        &self,
        indices: (usize, usize),
        candidate: &str,
        input_proportion: f64,
        line_up: usize,
    ) -> String {
        let (form_idx, cand_idx) = indices;
        let generated = self.test_probs[form_idx][cand_idx];
        let tokens = self.actual_frequency_share[form_idx][cand_idx];
        let mut out = String::from("   ");
        out.push_str(&fill_string_to(candidate, line_up + 2));
        out.push_str(&four_dec_places(input_proportion));
        out.push_str(MATCHUP_GAP);
        out.push_str(&four_dec_places(generated));
        out.push_str(MATCHUP_GAP);
        if self.maxent_mode {
            out.push_str(&str_long(tokens as i64));
            out.push_str(MATCHUP_GAP);
        } else {
            out.push_str(&int8(tokens as i64));
            out.push_str(MATCHUP_GAP);
            out.push_str(&str_long(self.test_counts[form_idx][cand_idx] as i64));
            out.push_str(MATCHUP_GAP);
            let per_input = self.tokens_for_form(form_idx);
            if per_input > 0 {
                out.push_str(MATCHUP_GAP);
                out.push_str(&four_dec_places(tokens as f64 / per_input as f64));
            }
        }
        out.push('\n');
        out
    }

    /// The matchup of `GLATestGrammar`.
    fn format_matchup(&self, tableau: &Tableau, sections: &mut SectionCounter) -> String {
        // For line-up VB6 needs the longest input and the longest rival (plus the indent).
        let longest = tableau
            .forms
            .iter()
            .flat_map(|form| {
                std::iter::once(form.input.chars().count()).chain(
                    form.candidates
                        .iter()
                        .map(|c| MATCHUP_RIVAL_INDENT + c.form.chars().count()),
                )
            })
            .max()
            .unwrap_or(0);
        let mut out = String::from("\n");
        out.push_str(&sections.next_header("Matchup to Input Frequencies"));
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            if form_idx > 0 {
                out.push('\n');
            }
            out.push_str(&format!("   /{}/ ", form.input));
            out.push_str(
                &" ".repeat(
                    longest.saturating_sub(form.input.chars().count() + MATCHUP_RIVAL_INDENT),
                ),
            );
            out.push_str(if self.maxent_mode {
                MAXENT_MATCHUP_HEADINGS
            } else {
                SOT_MATCHUP_HEADINGS
            });
            out.push('\n');
            let proportions = Self::input_proportions(form);
            for (cand_idx, cand) in form.candidates.iter().enumerate() {
                out.push_str(&self.format_matchup_row(
                    (form_idx, cand_idx),
                    &cand.form,
                    proportions[cand_idx],
                    longest,
                ));
            }
        }
        out
    }

    /// `SlotFiller` of `PrepareApproximateTableaux` and the pairwise/active reports: constraint
    /// indices from highest to lowest ranking value, in VB6's slot-exchange order.
    fn ranking_order(&self) -> Vec<usize> {
        descending_slot_order(&self.ranking_values)
    }

    /// `LocalAbbrev`: each abbreviation amplified by the probability that it outranks the next
    /// constraint down.
    fn amplified_abbrevs(&self, tableau: &Tableau, order: &[usize]) -> Vec<String> {
        let mut abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
        for pair in order.windows(2) {
            let difference = self.ranking_values[pair[0]] - self.ranking_values[pair[1]];
            let amplification = match lookup_gla_probability_481(difference) {
                Some(probability) => format!(" ({})", probability.trim()),
                None => CERTAIN_AMPLIFICATION.to_string(),
            };
            abbrevs[pair[0]].push_str(&amplification);
        }
        abbrevs
    }

    /// The arrays `PrepareApproximateTableaux` hands to `PrintTableaux.Main`.
    fn approximate_tableaux_forms(&self, tableau: &Tableau, order: &[usize]) -> Vec<TableauxForm> {
        let nc = tableau.constraints.len();
        tableau
            .forms
            .iter()
            .enumerate()
            .map(|(form_idx, form)| {
                let candidates: Vec<ApproximateCandidate> = form
                    .candidates
                    .iter()
                    .enumerate()
                    .map(|(cand_idx, cand)| ApproximateCandidate {
                        form: &cand.form,
                        violations: &cand.violations,
                        generated_proportion: self.test_probs[form_idx][cand_idx] as f32,
                    })
                    .collect();
                approximate_form(&form.input, &candidates, order, nc)
            })
            .collect()
    }

    /// The tableaux part of `PrepareApproximateTableaux`.
    fn format_approximate_tableaux(
        &self,
        tableau: &Tableau,
        sections: &mut SectionCounter,
    ) -> String {
        let order = self.ranking_order();
        let abbrevs = self.amplified_abbrevs(tableau, &order);
        let strata = pseudostrata(&self.ranking_values);
        let forms = self.approximate_tableaux_forms(tableau, &order);
        print_tableaux(
            TableauxInput {
                abbrevs: &abbrevs,
                strata: &strata,
                forms: &forms,
            },
            TableauxOptions {
                style: TableauStyle::Gla,
                axis_mode: self.axis_mode,
                sort_candidates_by_harmony: self.sort_candidates_by_harmony,
                exclamation_points: false,
            },
            sections,
            &mut AxisPicker::default(),
        )
    }

    /// `PrintPairwiseRankingProbabilities` (draft file): the table of P(row >> column).
    pub(crate) fn format_pairwise_section(
        &self,
        tableau: &Tableau,
        sections: &mut SectionCounter,
    ) -> String {
        let order = self.ranking_order();
        let abbrevs: Vec<String> = order
            .iter()
            .map(|&c| tableau.constraints[c].abbrev())
            .collect();
        let n = order.len();
        let mut out = sections.next_header("Ranking Value to Ranking Probability Conversion");
        out.push_str(&para(
            "The computed ranking values imply the pairwise ranking probabilities given below.  PARAIn the table, the probability given is that of the constraint in the row headings outranking the PARAconstraint in the column headings.",
        ));
        let mut rows: Vec<Vec<String>> = vec![
            std::iter::once(String::new())
                .chain(abbrevs.iter().skip(1).cloned())
                .collect(),
        ];
        for r in 0..n.saturating_sub(1) {
            let cells = (1..n).map(|k| {
                if k <= r {
                    String::new()
                } else {
                    let difference = self.ranking_values[order[r]] - self.ranking_values[order[k]];
                    super::hasse::lookup_gla_probability_full(difference)
                        .trim()
                        .to_string()
                }
            });
            rows.push(std::iter::once(abbrevs[r].clone()).chain(cells).collect());
        }
        out.push_str(&centered_text_table(&rows));
        out
    }

    /// `PrintActiveConstraints` (draft file).
    fn format_active_constraints(
        &self,
        tableau: &Tableau,
        sections: &mut SectionCounter,
    ) -> String {
        let mut out = String::from("\n");
        out.push_str(&sections.next_header("Active Constraints"));
        out.push_str(&para(
            "A constraint is active if it causes the winning candidate to defeat a rival PARAin at least one competition.",
        ));
        let rows: Vec<Vec<String>> = self
            .ranking_order()
            .into_iter()
            .map(|c| {
                let status = if self.active_constraints.get(c).copied().unwrap_or(false) {
                    "Active"
                } else {
                    "Inactive"
                };
                vec![tableau.constraints[c].full_name(), status.to_string()]
            })
            .collect();
        out.push_str(&text_table(&rows));
        out.push('\n');
        out
    }

    /// "Testing the Grammar:  Details" (Stochastic OT only).
    fn format_testing_details(&self, sections: &mut SectionCounter) -> String {
        let average_error = 100.0 * self.error_term / self.total_rivals as f64;
        let mut out = sections.next_header("Testing the Grammar:  Details");
        out.push_str(&para(&format!(
            "The grammar was tested for {} cycles.",
            self.test_trials
        )));
        out.push_str(&para(&format!(
            "Average error per candidate:  {} percent",
            three_dec_places_double(average_error)
        )));
        out.push_str(&para(&format!(
            "Learning time:  {} minutes",
            three_dec_places(self.learning_time_secs as f32 / 60.0)
        )));
        out.push_str(&para(if self.negative_weights_ok {
            "Negative weights were permitted."
        } else {
            "Negative weights were not permitted."
        }));
        out
    }

    /// The initial-values part of "Parameter Values Used by the GLA".
    fn format_initial_values(&self, tableau: &Tableau) -> String {
        if self.initial_values_all_same {
            let (heading, note) = if self.maxent_mode {
                (
                    "Initial Weights",
                    "All weights started out at the default value of 0.",
                )
            } else {
                (
                    "Initial Rankings",
                    "All constraints started out at the default value of 100.",
                )
            };
            return format!("{}{}", para(heading), para(note));
        }
        let mut rows = vec![vec![
            "Constraint)".to_string(),
            "Initial Ranking".to_string(),
            "Final Ranking".to_string(),
        ]];
        for c in descending_slot_order(&self.initial_values) {
            rows.push(vec![
                tableau.constraints[c].full_name(),
                three_dec_places_double(self.initial_values[c]),
                three_dec_places_double(self.ranking_values[c]),
            ]);
        }
        format!(
            "{}{}",
            para("Initial Rankings (final rankings also shown)"),
            centered_text_table(&rows)
        )
    }

    /// The schedule table: noise columns exist in the table for MaxEnt too, but stay empty.
    fn format_schedule(&self) -> String {
        let mut rows = vec![
            ["Stage", "Trials", "PlastMark", "PlastFaith", "", ""]
                .map(str::to_string)
                .to_vec(),
        ];
        if !self.maxent_mode {
            rows[0][4] = "NoiseMark".to_string();
            rows[0][5] = "NoiseFaith".to_string();
        }
        for (i, stage) in self.schedule.stages.iter().enumerate() {
            let mut row = vec![
                (i + 1).to_string(),
                stage.trials.to_string(),
                four_dec_places(stage.plast_mark),
                four_dec_places(stage.plast_faith),
                String::new(),
                String::new(),
            ];
            if !self.maxent_mode {
                row[4] = four_dec_places(stage.noise_mark);
                row[5] = four_dec_places(stage.noise_faith);
            }
            rows.push(row);
        }
        format!(
            "{}{}",
            para("Schedule for GLA Parameters"),
            centered_text_table(&rows)
        )
    }

    /// The Gaussian-prior notes at the end of "Parameter Values Used by the GLA".
    fn format_gaussian_prior(&self, tableau: &Tableau) -> String {
        let mut out = String::new();
        out.push_str(&para(""));
        out.push_str(&para("A Gaussian prior for MaxEnt learning was in effect."));
        out.push_str(&para(""));
        out.push_str(&para("Constraint\tMu\tSigma"));
        for (c, constraint) in tableau.constraints.iter().enumerate() {
            out.push_str(&constraint.abbrev());
            out.push_str(TAB);
            out.push_str(&print_double(self.prior_mu[c]));
            out.push_str(TAB);
            out.push_str(&print_double(self.prior_sigma[c]));
            out.push('\n');
        }
        out
    }

    /// `PrintFinalDetails`, after "Testing the Grammar".
    fn format_parameter_values(&self, tableau: &Tableau, sections: &mut SectionCounter) -> String {
        let mut out = String::from("\n");
        out.push_str(&sections.next_header("Parameter Values Used by the GLA"));
        out.push_str(&self.format_initial_values(tableau));
        out.push_str(&self.format_schedule());
        out.push('\n');
        out.push_str(&para(&format!(
            "There were a total of {} learning trials.",
            self.reported_learning_trials
        )));
        if self.exact_proportions {
            out.push_str(&para(
                "Data were presented non-stochastically, in exact proportions to their PARAfrequencies in the input file.",
            ));
        }
        if self.magri_update_rule {
            out.push_str(&para("The Magri update rule was employed."));
        }
        if self.gaussian_prior {
            out.push_str(&self.format_gaussian_prior(tableau));
        }
        out.push('\n');
        out.push_str(&format!(
            "Log likelihood of the data:  {}\n",
            str_single(self.log_likelihood as f32).trim()
        ));
        if self.zero_probability_warning {
            out.push_str(ZERO_PROBABILITY_CAUTION);
            out.push('\n');
        }
        out
    }

    /// The whole draft file, for `tableau` as parsed.
    fn format_report(
        &self,
        tableau: &Tableau,
        filename: &str,
        now: chrono::NaiveDateTime,
    ) -> String {
        let mut sections = SectionCounter::default();
        let mut out = self.format_header(filename, now);
        out.push_str(&duplicate_violations_section(
            tableau,
            self.duplicates,
            &mut sections,
        ));
        // Everything else describes the tableau after any merging.
        let tableau = &self.effective_tableau(tableau);
        out.push_str(&self.format_values_found(tableau, &mut sections));
        // VB6 means to print any a priori rankings here, but tests a menu heading that is never
        // checked (`boersma.frm:1267`), so it never does.
        out.push_str(&self.format_matchup(tableau, &mut sections));
        if !self.maxent_mode {
            if self.include_tableaux {
                out.push_str(&self.format_approximate_tableaux(tableau, &mut sections));
            }
            out.push_str(&self.format_pairwise_section(tableau, &mut sections));
            out.push_str(&self.format_active_constraints(tableau, &mut sections));
            out.push_str(&self.format_testing_details(&mut sections));
        }
        out.push_str(&self.format_parameter_values(tableau, &mut sections));
        out
    }

    /// `TabbedOutput.txt`: abbreviations with ranking values, then one tab-separated line per
    /// candidate (VB6 writes the headings in `GLATestGrammar`). `tableau` is as parsed.
    fn format_tabbed_output(&self, tableau: &Tableau) -> String {
        let mut out = String::new();
        for (constraint, &value) in tableau.constraints.iter().zip(&self.ranking_values) {
            out.push_str(&format!(
                "{}{TAB}{}\n",
                constraint.abbrev(),
                print_double(value)
            ));
        }
        out.push('\n');
        out.push_str(&TABBED_HEADINGS.join(TAB));
        out.push('\n');
        for (form_idx, form) in self.effective_tableau(tableau).forms.iter().enumerate() {
            let proportions = Self::input_proportions(form);
            for (cand_idx, cand) in form.candidates.iter().enumerate() {
                let cells = [
                    print_long(form_idx as i64 + 1),
                    form.input.clone(),
                    print_long(cand_idx as i64 + 1),
                    cand.form.clone(),
                    print_single(unmerged_frequency(tableau, form_idx, cand_idx)),
                    print_long(self.actual_frequency_share[form_idx][cand_idx] as i64),
                    print_long(self.test_counts[form_idx][cand_idx] as i64),
                    print_double(proportions[cand_idx]),
                    print_single(self.test_probs[form_idx][cand_idx] as f32),
                ];
                out.push_str(&cells.join(TAB));
                out.push('\n');
            }
        }
        out
    }
}

#[wasm_bindgen]
impl GlaResult {
    /// Contents of `MostRecentRankingValues.txt` (`boersma.frm:3623-3626`) for use as the next
    /// run's initial values: abbreviation, tab, the value as VB6 `Print` writes a `Double`.
    pub fn most_recent_ranking_values(&self, tableau: &Tableau) -> String {
        tableau
            .constraints
            .iter()
            .zip(&self.ranking_values)
            .map(|(constraint, &value)| {
                format!("{}{TAB}{}\n", constraint.abbrev(), print_double(value))
            })
            .collect()
    }

    /// VB6 `TabbedOutput.txt`, a spreadsheet-friendly listing of ranking values and the matchup.
    pub fn tabbed_output(&self, tableau: &Tableau) -> String {
        self.format_tabbed_output(tableau)
    }

    /// Format results as the text file VB6 OTSoft's GLA writes (`...DraftOutput.txt`).
    pub fn format_output(&self, tableau: &Tableau, filename: &str) -> String {
        self.format_report(tableau, filename, chrono::Local::now().naive_local())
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
        let sorted = self.ranking_order();
        let n = sorted.len();
        let headers: Vec<String> = sorted
            .iter()
            .map(|&i| tableau.constraints[i].abbrev())
            .collect();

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
        let json_str =
            |s: &str| -> String { format!("\"{}\"", s.replace('\\', "\\\\").replace('"', "\\\"")) };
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
}

/// `mRivalFrequency(FormIndex, RivalIndex)`, printed by the side files. VB6 bug, reproduced:
/// `AmalgamateCandidates` (`boersma.frm:1866-1870`) updates `mFrequency` but not this array, so
/// after a merge a slot shows the frequency of the candidate that had that position in the
/// file, neither summed nor moved. `tableau` is as parsed.
fn unmerged_frequency(tableau: &Tableau, form_idx: usize, cand_idx: usize) -> f32 {
    tableau.forms[form_idx].candidates[cand_idx].frequency as f32
}

/// Append G and O records for one GLA run to `out` (VB6 `MultipleRuns`, `boersma.frm:1137-1156`).
///
/// G records: `G<TAB>{run}<TAB>{constraint_full_name}<TAB>{ranking_value}`
/// O records: `O<TAB>{run}<TAB>{form}<TAB>{input}<TAB>{rival}<TAB>{rival_form}<TAB>{freq}<TAB>{proportion}`
/// The run number is `Trim(Str())`; the other numbers go through `Print`, so each carries a sign
/// slot and trailing space (` 1 `). VB6 loops `RivalIndex = 1 To NumberOfRivals`, so every
/// candidate gets a record, and `mPercentageGenerated` is a proportion (0-1, a `Single`).
/// `tableau` is as parsed; the records list candidates after any merging.
pub(crate) fn append_collate_run(
    tableau: &Tableau,
    run_idx: usize,
    result: &GlaResult,
    out: &mut String,
) {
    for (ci, constraint) in tableau.constraints.iter().enumerate() {
        out.push_str(&format!(
            "G{TAB}{run_idx}{TAB}{}{TAB}{}\n",
            constraint.full_name(),
            print_double(result.ranking_values[ci])
        ));
    }
    for (fi, form) in result.effective_tableau(tableau).forms.iter().enumerate() {
        for (ci, cand) in form.candidates.iter().enumerate() {
            let proportion = result
                .test_probs
                .get(fi)
                .and_then(|f| f.get(ci))
                .copied()
                .unwrap_or(0.0);
            out.push_str(&format!(
                "O{TAB}{run_idx}{TAB}{}{TAB}{}{TAB}{}{TAB}{}{TAB}{}{TAB}{}\n",
                print_long(fi as i64 + 1),
                form.input,
                print_long(ci as i64 + 1),
                cand.form,
                print_single(unmerged_frequency(tableau, fi, ci)),
                print_single(proportion as f32),
            ));
        }
    }
}

/// A learning run's state, as `GLAReportProgress` prints it.
pub(crate) struct GlaProgress<'a> {
    /// `mLearningTrial`: learning trials completed.
    pub cycle: usize,
    /// `mReportedNumberOfDataPresentations`.
    pub reported_total: usize,
    /// The current stage's plasticity and noise (VB6 shows zeros without one).
    pub stage: Option<&'a LearningStage>,
    pub custom_schedule: bool,
    pub maxent: bool,
    pub ranking_values: &'a [f64],
}

/// VB6 `GLAReportProgress` (`boersma.frm:3000`): the learning progress box. Constraints stay
/// in input order (VB6 jumps over its sort, `GoTo NoSortPoint`).
pub(crate) fn learning_progress_text(progress: &GlaProgress, tableau: &Tableau) -> String {
    let (plast_mark, plast_faith, noise_mark, noise_faith) =
        progress.stage.map_or((0.0, 0.0, 0.0, 0.0), |s| {
            (s.plast_mark, s.plast_faith, s.noise_mark, s.noise_faith)
        });
    let mut out = learning_cycle_line(progress.cycle as i64, progress.reported_total as i64);
    if progress.custom_schedule {
        out.push('\n');
        out.push_str(&format!(
            "Plasticity for faithfulness is currently:  {}\n",
            four_dec_places(plast_faith)
        ));
        out.push_str(&format!(
            "Plasticity for markedness is currently:    {}\n",
            four_dec_places(plast_mark)
        ));
        if !progress.maxent {
            out.push_str(&format!(
                "Noise for faithfulness is currently:       {}\n",
                four_dec_places(noise_faith)
            ));
            out.push_str(&format!(
                "Noise for markedness is currently:         {}\n",
                four_dec_places(noise_mark)
            ));
        }
        out.push('\n');
    } else {
        out.push_str(&format!(
            "Plasticity is currently {}.\n",
            four_dec_places(plast_faith)
        ));
        if !progress.maxent {
            out.push_str(&format!(
                "Noise is currently {}.\n",
                four_dec_places(noise_faith)
            ));
        }
    }
    out.push_str(if progress.maxent {
        "Current weights:\n"
    } else {
        "Current ranking values:\n"
    });
    let values: Vec<String> = progress
        .ranking_values
        .iter()
        .map(|&v| three_dec_places_double(v))
        .collect();
    out.push_str(&progress_value_lines(&values, tableau));
    out
}

/// The progress box while `GLATestGrammar` tests a Stochastic OT grammar.
pub(crate) fn testing_progress_text(completed: usize, total: usize) -> String {
    test_progress_text(completed, total, TestProgressCadence::AtMultiples)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{DuplicateHandling, GlaOptions, InitialRankings};

    const TABLEAU_TEXT: &str =
        "\t\t\t*Coda\tMax(t)\n\t\t\t*Coda\tMax\ntat\tta\t3\t\t1\n\ttat\t1\t1\t\n";

    /// A run with no learning and one test trial, so ranking values are the initial ones
    /// (*Coda 120, Max 100) and the outcome is deterministic: *Coda outranks Max by far more
    /// than the noise can overcome, so the one generated output is `ta`.
    fn untrained(tweak: impl FnOnce(&mut GlaOptions)) -> (Tableau, GlaResult) {
        let tableau = Tableau::parse(TABLEAU_TEXT).unwrap();
        let mut opts = GlaOptions {
            cycles: 0,
            test_trials: 1,
            initial_rankings: InitialRankings::MarkednessFaithfulness,
            custom_rank_mark: 120.0,
            custom_rank_faith: 100.0,
            ..Default::default()
        };
        tweak(&mut opts);
        let result = tableau.run_gla(&opts).unwrap();
        (tableau, result)
    }

    fn fixed_time() -> chrono::NaiveDateTime {
        chrono::NaiveDate::from_ymd_opt(2026, 1, 5)
            .unwrap()
            .and_hms_opt(9, 5, 0)
            .unwrap()
    }

    #[test]
    fn header_and_ranking_values_in_file_order() {
        let (tableau, result) = untrained(|_| {});
        assert_eq!(
            result.format_header("x.txt", fixed_time()),
            "Result of Applying Gradual Learning Algorithm -- Stochastic OT to x.txt\n\n\
             1-05-2026, 9:05 a.m.\n\n\
             OTSoft 2.7, release date 2/1/2026\n\n\
             The GLA was used to find best-fit ranking values for a Stochastic OT grammar (Boersma 1998).\n\n"
        );
        // Abbreviations are padded to the longest plus two, then three spaces, then FourDecPlaces.
        assert_eq!(
            result.format_values_found(&tableau, &mut SectionCounter::default()),
            "\n1. Ranking Values Found\n\n*Coda     120.0000\nMax       100.0000\n"
        );
    }

    #[test]
    fn matchup_lines_up_columns_and_blanks_zero_token_counts() {
        let (tableau, result) = untrained(|_| {});
        let mut sections = SectionCounter::default();
        sections.next_header("Ranking Values Found");
        // No learning, so no tokens (Int8 of zero is blank); one test trial generated `ta`.
        assert_eq!(
            result.format_matchup(&tableau, &mut sections),
            format!(
                "\n\n2. Matchup to Input Frequencies\n\n\
                 \x20  /tat/ Input Fr. Gen Fr.  Input #     Gen. #\n\
                 \x20  ta      0.7500   1.0000   {blank}    1   \n\
                 \x20  tat     0.2500   0.0000   {blank}    0   \n",
                blank = " ".repeat(8)
            )
        );
    }

    #[test]
    fn approximate_tableaux_label_constraints_and_candidates() {
        let (tableau, result) = untrained(|o| o.include_tableaux = true);
        let report = result.format_report(&tableau, "x.txt", fixed_time());
        // *Coda outranks Max by 20, beyond the table: VB6 amplifies with "(1)" and no space.
        assert!(report.contains("\n3. Tableaux\n"), "{report}");
        assert!(report.contains("*Coda(1)"), "{report}");
        // Generated proportions are appended to the candidates.
        assert!(report.contains("ta (1.000)"), "{report}");
        assert!(!report.contains("tat (0.000)"), "{report}");
    }

    #[test]
    fn pairwise_and_active_sections() {
        let (tableau, result) = untrained(|_| {});
        let mut sections = SectionCounter::default();
        assert_eq!(
            result.format_pairwise_section(&tableau, &mut sections),
            "\n1. Ranking Value to Ranking Probability Conversion\n\n\
             The computed ranking values imply the pairwise ranking probabilities given below.  \n\
             In the table, the probability given is that of the constraint in the row headings outranking the \n\
             constraint in the column headings.\n\n\
             \x20        Max   \n\
             *Coda  >.999999\n\n"
        );
        assert_eq!(
            result.format_active_constraints(&tableau, &mut sections),
            "\n\n2. Active Constraints\n\n\
             A constraint is active if it causes the winning candidate to defeat a rival \n\
             in at least one competition.\n\n\
             *Coda   Active  \n\
             Max(t)  Inactive\n\n\n"
        );
    }

    #[test]
    fn parameter_values_report_initial_values_schedule_and_likelihood() {
        let (tableau, result) = untrained(|_| {});
        let text = result.format_parameter_values(&tableau, &mut SectionCounter::starting_after(5));
        assert_eq!(
            text,
            "\n\n6. Parameter Values Used by the GLA\n\n\
             Initial Rankings (final rankings also shown)\n\n\
             Constraint)  Initial Ranking  Final Ranking\n\
             *Coda            120.000         120.000   \n\
             Max(t)           100.000         100.000   \n\n\
             Schedule for GLA Parameters\n\n\
             Stage  Trials  PlastMark  PlastFaith  NoiseMark  NoiseFaith\n\
             1        0      2.0000      2.0000     2.0000      2.0000  \n\
             2        0      0.1587      0.1587     2.0000      2.0000  \n\
             3        0      0.0126      0.0126     2.0000      2.0000  \n\
             4        0      0.0010      0.0010     2.0000      2.0000  \n\n\n\
             There were a total of 0 learning trials.\n\n\n\
             Log likelihood of the data:  -6.907755\n\
             Caution:  there were attested values assigned zero probability. To enable likelihood calculation, these were assigned the probability 0.001 by convention.\n"
        );
    }

    #[test]
    fn default_initial_values_get_a_one_line_note() {
        let (tableau, result) = untrained(|o| o.initial_rankings = InitialRankings::AllSame);
        assert_eq!(
            result.format_initial_values(&tableau),
            "Initial Rankings\n\nAll constraints started out at the default value of 100.\n\n"
        );
    }

    #[test]
    fn sections_follow_the_vb6_order() {
        let (tableau, result) = untrained(|o| o.include_tableaux = true);
        let report = result.format_report(&tableau, "x.txt", fixed_time());
        let headings: Vec<&str> = report
            .lines()
            .filter(|l| {
                l.split_once(". ")
                    .is_some_and(|(n, _)| n.parse::<u8>().is_ok())
            })
            .collect();
        assert_eq!(
            headings,
            [
                "1. Ranking Values Found",
                "2. Matchup to Input Frequencies",
                "3. Tableaux",
                "4. Ranking Value to Ranking Probability Conversion",
                "5. Active Constraints",
                "6. Testing the Grammar:  Details",
                "7. Parameter Values Used by the GLA",
            ]
        );
    }

    #[test]
    fn collate_tabbed_and_most_recent_files_use_print_formatting() {
        let (tableau, result) = untrained(|_| {});
        let mut collate = String::new();
        append_collate_run(&tableau, 2, &result, &mut collate);
        assert_eq!(
            collate,
            "G\t2\t*Coda\t 120 \nG\t2\tMax(t)\t 100 \n\
             O\t2\t 1 \ttat\t 1 \tta\t 3 \t 1 \n\
             O\t2\t 1 \ttat\t 2 \ttat\t 1 \t 0 \n"
        );
        assert_eq!(
            result.most_recent_ranking_values(&tableau),
            "*Coda\t 120 \nMax\t 100 \n"
        );
        assert_eq!(
            result.tabbed_output(&tableau),
            "*Coda\t 120 \nMax\t 100 \n\n\
             Input#\tInput\tCand#\tCand\tFreq. from input file\tLearning tokens\tOutput of grammar test\tTarget proportion\tPredicted proportion\n\
             \x201 \ttat\t 1 \tta\t 3 \t 0 \t 1 \t 0.75 \t 1 \n\
             \x201 \ttat\t 2 \ttat\t 1 \t 0 \t 0 \t 0.25 \t 0 \n"
        );
    }

    /// `ta` and `da` have the same violations.
    const DUPLICATES_TEXT: &str =
        "\t\t\t*Coda\tMax(t)\n\t\t\t*Coda\tMax\ntat\tta\t3\t\t1\n\tda\t2\t\t1\n\ttat\t1\t1\t\n";

    fn duplicates_run(duplicates: DuplicateHandling, maxent_mode: bool) -> (Tableau, GlaResult) {
        let tableau = Tableau::parse(DUPLICATES_TEXT).unwrap();
        let result = tableau
            .run_gla(&GlaOptions {
                cycles: 0,
                test_trials: 1,
                maxent_mode,
                duplicates,
                ..Default::default()
            })
            .unwrap();
        (tableau, result)
    }

    #[test]
    fn duplicates_are_reported_first_even_when_ignored() {
        for maxent_mode in [false, true] {
            let (tableau, result) = duplicates_run(DuplicateHandling::Ignore, maxent_mode);
            let report = result.format_report(&tableau, "x.txt", fixed_time());
            let section = report
                .find("\n1. Candidates with duplicate violations\n")
                .expect("duplicates section");
            assert!(section < report.find("\n2. ").unwrap(), "{report}");
            assert!(report.contains("User elected to ignore this."), "{report}");
            assert_eq!(result.warnings().len(), 1);
            assert_eq!(result.test_probs[0].len(), 3);
        }
    }

    #[test]
    fn merged_duplicates_sum_frequencies_except_in_the_side_files() {
        let (tableau, result) = duplicates_run(DuplicateHandling::Merge, true);
        let report = result.format_report(&tableau, "x.txt", fixed_time());
        assert!(report.contains("amalgamating candidates"), "{report}");
        // 5 of 6 tokens.
        assert!(report.contains("ta & da     0.8333"), "{report}");
        // Side files keep the frequencies of the original slots (VB6 `mRivalFrequency`).
        let tabbed = result.tabbed_output(&tableau);
        assert!(tabbed.contains("\t 1 \tta & da\t 3 \t"), "{tabbed}");
        assert!(tabbed.contains("\t 2 \ttat\t 2 \t"), "{tabbed}");
        let mut collate = String::new();
        append_collate_run(&tableau, 1, &result, &mut collate);
        assert!(
            collate.ends_with(
                "O\t1\t 1 \ttat\t 1 \tta & da\t 3 \t 0.5 \nO\t1\t 1 \ttat\t 2 \ttat\t 2 \t 0.5 \n"
            ),
            "{collate}"
        );
    }
}
