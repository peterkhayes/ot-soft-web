//! NHG text report. Mirrors the draft output of VB6 `NoisyHarmonicGrammar.frm`
//! (`PrintAHeader`, `PrintNHGResults`, `NHGTestGrammar`, `PrintFinalDetails`) and the two
//! auxiliary files it writes (`TabbedOutput.txt`, `MostRecentWeights.txt`), and the progress box
//! (`NoisyHarmonicGrammarReportProgress`).
//!
//! `PrepareApproximateTableaux` is printed between the matchup and the final details when the
//! user ticks "include tableaux"; the shared printer is `vb6_tableaux.rs`.

use super::text_print::{
    SectionCounter, TestProgressCadence, fill_string_to, format_a_priori_rankings, int8,
    learning_cycle_line, nice_date_time, para, progress_value_lines, test_progress_text,
    three_dec_places,
};
use super::vb6_tableaux::{
    ApproximateCandidate, AxisPicker, TableauStyle, TableauxForm, TableauxInput, TableauxOptions,
    approximate_form, print_tableaux, pseudostrata,
};
use crate::learning::schedule::LearningStage;
use crate::nhg::{NhgResult, input_proportions};
use crate::tableau::Tableau;
use crate::vb6::num::{print_double, print_long, print_single, str_double, str_single};
use crate::vb6::sort::descending_slot_order;
use wasm_bindgen::prelude::*;

/// `FillStringTo` width of the weights (and of the exponentiated weights) in section 1.
const WEIGHT_WIDTH: usize = 10;
/// Gap between the weights and the constraint name in section 1.
const WEIGHT_NAME_GAP: &str = "   ";
/// `FillStringTo` widths in the initial-weights table of "Parameter Values Used".
const INITIAL_WEIGHT_WIDTH: usize = 13;
const FINAL_WEIGHT_WIDTH: usize = 6;
/// `FillStringTo` widths in the schedule table.
const STAGE_WIDTH: usize = 9;
const STAGE_COLUMN_WIDTH: usize = 11;
/// Indent of the "Parameter Values Used" statements.
const STATEMENT_INDENT: &str = "   ";
/// Indent of the initial-weights and schedule subsections.
const SUBSECTION_INDENT: &str = "      ";
const TAB: &str = "\t";

/// `Trim(Str(x))` for a `Single`.
fn trim_str(value: f64) -> String {
    str_single(value as f32).trim().to_string()
}

/// VB6 `Print #file, <Long>` text, trimmed: just the decimal digits.
fn count_text(value: usize) -> String {
    value.to_string()
}

impl NhgResult {
    /// `PrintAHeader` for the draft file.
    fn format_header(filename: &str, now: chrono::NaiveDateTime) -> String {
        format!(
            "Result of Applying Noisy Harmonic Grammar to {filename}\n\n{}\n\n{}\n",
            nice_date_time(now),
            crate::VERSION_STRING
        )
    }

    fn exponential(&self) -> bool {
        self.params.config.exponential_nhg
    }

    /// `PrintNHGResults`, draft part: weights in constraint order, each line led by the weight
    /// (and its exponential in Exponential NHG).
    fn format_weights_found(&self, tableau: &Tableau, sections: &mut SectionCounter) -> String {
        let mut out = sections.next_header("Weights Found");
        for (constraint, &weight) in tableau.constraints.iter().zip(&self.weights) {
            let weight = weight as f32;
            out.push_str(&fill_string_to(&three_dec_places(weight), WEIGHT_WIDTH));
            if self.exponential() {
                let exponentiated = f64::from(weight).exp() as f32;
                out.push_str(&fill_string_to(
                    &three_dec_places(exponentiated),
                    WEIGHT_WIDTH,
                ));
            }
            out.push_str(WEIGHT_NAME_GAP);
            out.push_str(&constraint.full_name());
            out.push('\n');
        }
        out
    }

    /// The draft output of `NHGTestGrammar`: "Matchup to Input Frequencies".
    fn format_matchup(&self, tableau: &Tableau, sections: &mut SectionCounter) -> String {
        // For line-up, VB6 needs the longest input and the longest rival (plus 3).
        let longest = tableau
            .forms
            .iter()
            .flat_map(|form| {
                std::iter::once(form.input.chars().count())
                    .chain(form.candidates.iter().map(|c| 3 + c.form.chars().count()))
            })
            .max()
            .unwrap_or(0);
        let mut out = sections.next_header("Matchup to Input Frequencies");
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            out.push('\n');
            out.push_str(&format!("   /{}/ ", form.input));
            out.push_str(&" ".repeat(longest.saturating_sub(form.input.chars().count() + 3)));
            out.push_str("Input Fr. Gen Fr.  Input #     Gen. #\n");
            let input_share = input_proportions(form);
            for (cand_idx, cand) in form.candidates.iter().enumerate() {
                out.push_str("   ");
                out.push_str(&cand.form);
                out.push_str(&" ".repeat((longest + 2).saturating_sub(cand.form.chars().count())));
                out.push_str(&three_dec_places(input_share[cand_idx]));
                out.push_str("   ");
                out.push_str(&three_dec_places(
                    self.test_probs[form_idx][cand_idx] as f32,
                ));
                out.push_str("   ");
                out.push_str(&int8(self.training_counts[form_idx][cand_idx] as i64));
                out.push_str("   ");
                out.push_str(&int8(self.test_counts[form_idx][cand_idx] as i64));
                out.push('\n');
            }
        }
        out
    }

    /// `Str(ThreeDecPlaces(weight))` of `PrepareApproximateTableaux`, trimmed. `ThreeDecPlaces`
    /// returns a string, which `Str` reads back as a number, so the weight loses its trailing
    /// zeros (`3.000` becomes `3`) and any thousands separator.
    fn weight_label(weight: f32) -> String {
        let rounded: f64 = three_dec_places(weight)
            .replace(',', "")
            .parse()
            .unwrap_or(0.0);
        // A weight that rounds to negative zero reads back as plain zero.
        str_double(rounded + 0.0).trim().to_string()
    }

    /// `LocalAbbrev`: each abbreviation amplified by its weight, `abbrev (weight)`.
    fn weight_amplified_abbrevs(&self, tableau: &Tableau) -> Vec<String> {
        tableau
            .constraints
            .iter()
            .zip(&self.weights)
            .map(|(c, &w)| format!("{} ({})", c.abbrev(), Self::weight_label(w as f32)))
            .collect()
    }

    /// `PrepareApproximateTableaux` ending in its `PrintTableaux.Main` call (draft file only),
    /// when the user asked for tableaux. VB6 prints no "Tableaux" header for NHG.
    fn format_approximate_tableaux(&self, tableau: &Tableau) -> String {
        if !self.params.include_tableaux {
            return String::new();
        }
        // Weights are `Single`s in VB6; the strata and the slot order come from them.
        let weights: Vec<f64> = self.weights.iter().map(|&w| f64::from(w as f32)).collect();
        let order = descending_slot_order(&weights);
        let strata = pseudostrata(&weights);
        let abbrevs = self.weight_amplified_abbrevs(tableau);
        let constraint_count = tableau.constraints.len();
        let forms: Vec<TableauxForm> = tableau
            .forms
            .iter()
            .zip(&self.test_probs)
            .map(|(form, probs)| {
                let candidates: Vec<ApproximateCandidate> = form
                    .candidates
                    .iter()
                    .zip(probs)
                    .map(|(cand, &generated)| ApproximateCandidate {
                        form: &cand.form,
                        violations: &cand.violations,
                        generated_proportion: generated as f32,
                    })
                    .collect();
                approximate_form(&form.input, &candidates, &order, constraint_count)
            })
            .collect();
        print_tableaux(
            TableauxInput {
                abbrevs: &abbrevs,
                strata: &strata,
                forms: &forms,
            },
            TableauxOptions {
                style: TableauStyle::Other,
                axis_mode: self.params.axis_mode,
                sort_candidates_by_harmony: self.params.sort_candidates_by_harmony,
                exclamation_points: false,
            },
            &mut SectionCounter::default(),
            &mut AxisPicker::default(),
        )
    }

    /// Cautions at the top of `PrintFinalDetails`.
    fn format_disaster_notes(&self) -> String {
        let mut out = String::new();
        if self.stats.infinity_warning {
            out.push_str("\n   Caution: at some point in setting the weights, the program went into an endless loop of harmony ties and force-exited this loop.\n");
            out.push_str("   The results of this event on learning are unpredictable.\n\n");
        }
        if self.stats.tie_warning {
            if self.exponential() {
                out.push_str("   Caution: at some point a candidate yielded two tied winners.\n");
                out.push_str("   A possible cause of this in Exponential HNG is that a weight has gone so low that its exponentiated version is represented as zero by the programming language;\n");
                out.push_str("   though there can be other causes.\n");
                out.push_str(
                    "   In any event, the result of this run should not be considered reliable.\n",
                );
            } else {
                out.push_str("   Caution: at some point a candidate yielded two tied winners,\n");
                out.push_str("   so the result of this run should not be considered reliable.\n");
            }
            out.push('\n');
        }
        out
    }

    /// "Testing the Grammar:  Details" (accuracy and timing).
    fn format_testing_details(&self, sections: &mut SectionCounter) -> String {
        let average_error = 100.0f32 * self.error_term as f32 / self.total_number_of_rivals as f32;
        let mut out = sections.next_header("Testing the Grammar:  Details");
        out.push_str(&para(&format!(
            "The grammar was tested for {} cycles.",
            count_text(self.params.test_trials)
        )));
        out.push_str(&para(&format!(
            "Average error per candidate:  {} percent",
            three_dec_places(average_error)
        )));
        out.push_str(&para(&format!(
            "Log likelihood of the data: {}",
            three_dec_places(self.log_likelihood as f32)
        )));
        if self.zero_prediction_warning {
            out.push_str(&para("Caution:  at least one candidate with positive frequency was assigned zero probability; since zero has no log this was approximated as .001."));
        }
        out.push_str(&para(&format!(
            "Learning time:  {} minutes",
            three_dec_places(self.learning_time_secs as f32 / 60.0)
        )));
        out
    }

    /// The statements of "Parameter Values Used" that follow the version and noise choices.
    fn format_variant_statements(&self) -> String {
        let config = &self.params.config;
        let mut lines: Vec<String> = Vec::new();
        let mut statement = |text: String| lines.push(format!("{STATEMENT_INDENT}{text}"));
        let blank = String::new;

        let classical = !config.negative_weights_ok
            && !config.late_noise
            && !config.noise_by_cell
            && !config.post_mult_noise
            && !config.exponential_nhg;
        if classical {
            statement("The algorithm used was the Classical version of Noisy Harmonic Grammar (Boersma and Pater 2013).".into());
        }
        if config.exponential_nhg {
            lines.push(blank());
            lines.push(format!("{STATEMENT_INDENT}In calculating winners, Harmony values were exponentiated (Exponential NHG)."));
        }
        if self.params.demi_gaussians {
            lines.push(blank());
            lines.push(format!("{STATEMENT_INDENT}Demigaussian NHG: in calculating winners, weight values were sampled only from the non-negative side of the Gaussian distribution."));
        }
        lines.push(blank());
        lines.push(format!(
            "{STATEMENT_INDENT}Noise was set to have a standard deviation of {}.",
            trim_str(self.params.noise)
        ));
        let stats = &self.stats;
        if !config.exponential_nhg {
            let (permission, action) = if config.negative_weights_ok {
                ("permitted", "recorded")
            } else {
                ("not permitted", "clipped")
            };
            lines.push(blank());
            lines.push(format!(
                "{STATEMENT_INDENT}Negative weights were {permission}."
            ));
            lines.push(format!(
                "{STATEMENT_INDENT}The number of times that a negative weight was {action} during learning and testing was {} out of {} chances.",
                count_text(stats.below_zero),
                count_text(stats.below_zero_chances)
            ));
        }
        lines.push(blank());
        lines.push(format!(
            "{STATEMENT_INDENT}The number of ties between winner and rival was {} out of {} chances.",
            count_text(stats.ties),
            count_text(stats.tie_chances)
        ));
        lines.push(format!(
            "{STATEMENT_INDENT}Ties were resolved by {}.",
            if config.resolve_ties_by_skipping {
                "dropping the trial in question"
            } else {
                "making a random choice"
            }
        ));
        lines.push(blank());
        if config.late_noise {
            lines.push(format!("{STATEMENT_INDENT}Noise was applied to candidates, following all of the harmony computations."));
        } else {
            lines.push(format!(
                "{STATEMENT_INDENT}{}",
                if config.noise_by_cell {
                    "Noise was applied to individual tableau cells."
                } else {
                    "Noise was applied to constraints, hence the same for all candidates."
                }
            ));
            lines.push(blank());
            lines.push(format!(
                "{STATEMENT_INDENT}Noise was applied {} weights multiplied by violations.",
                if config.post_mult_noise {
                    "after"
                } else {
                    "before"
                }
            ));
        }
        lines.iter().map(|l| format!("{l}\n")).collect()
    }

    /// The "Initial Weights" subsection: a one-line note, or a table sorted by initial weight.
    fn format_initial_weights(&self, tableau: &Tableau) -> String {
        let mut out = String::from("\n");
        out.push_str(&format!("{STATEMENT_INDENT}Initial Weights"));
        if self.params.initial_weights_mode == crate::InitialRankings::AllSame {
            out.push_str(&format!(
                "\n\n{SUBSECTION_INDENT}All constraints started out at the default value of 0.\n"
            ));
            return out;
        }
        out.push_str(" (final weights shown in parentheses)\n\n");
        for c in descending_slot_order(&self.initial_weights) {
            let initial = three_dec_places(self.initial_weights[c] as f32);
            let fin = three_dec_places(self.weights[c] as f32);
            // VB6 prints the initial weight twice: padded, then again (frm:3677).
            out.push_str(&format!(
                "{}{initial}   {}({fin})   {}\n",
                fill_string_to(&initial, INITIAL_WEIGHT_WIDTH),
                fill_string_to(&fin, FINAL_WEIGHT_WIDTH),
                tableau.constraints[c].full_name()
            ));
        }
        out
    }

    /// The "Schedule for Plasticity" subsection.
    fn format_schedule(&self) -> String {
        let mut out = format!("\n{STATEMENT_INDENT}Schedule for Plasticity\n\n");
        out.push_str(&format!(
            "{SUBSECTION_INDENT}Stage   Trials   PlastMark  PlastFaith \n"
        ));
        for (i, stage) in self.params.schedule.stages.iter().enumerate() {
            out.push_str("     ");
            out.push_str(&fill_string_to(&(i + 1).to_string(), STAGE_WIDTH));
            out.push_str(&fill_string_to(
                &stage.trials.to_string(),
                STAGE_COLUMN_WIDTH,
            ));
            out.push_str(&fill_string_to(
                &three_dec_places(stage.plast_mark as f32),
                STAGE_COLUMN_WIDTH,
            ));
            out.push_str(&fill_string_to(
                &three_dec_places(stage.plast_faith as f32),
                STAGE_COLUMN_WIDTH,
            ));
            out.push('\n');
        }
        out.push_str(&format!(
            "\n{SUBSECTION_INDENT}There were a total of {} learning trials.\n",
            count_text(self.params.reported_learning_trials)
        ));
        if self.params.exact_proportions {
            out.push_str(&format!(
                "\n{SUBSECTION_INDENT}Data were presented non-stochastically, in exact proportions to their \n\
                 {SUBSECTION_INDENT}frequencies in the input file.\n"
            ));
        }
        out
    }

    /// `PrintFinalDetails`.
    fn format_final_details(&self, tableau: &Tableau, sections: &mut SectionCounter) -> String {
        let mut out = self.format_disaster_notes();
        out.push_str(&self.format_testing_details(sections));
        out.push('\n');
        out.push_str(&sections.next_header("Parameter Values Used"));
        out.push('\n');
        out.push_str(&self.format_variant_statements());
        out.push_str(&self.format_initial_weights(tableau));
        out.push_str(&self.format_schedule());
        out
    }

    /// `TabbedOutput.txt`: abbreviations with weights, the matchup counts, and the input
    /// file's content with the empty "winner" slot first for every input.
    fn format_tabbed_output(&self, tableau: &Tableau) -> String {
        let mut out = String::new();
        for (constraint, &weight) in tableau.constraints.iter().zip(&self.weights) {
            out.push_str(&constraint.abbrev());
            out.push_str(TAB);
            out.push_str(&print_single(weight as f32));
            if self.exponential() {
                out.push_str(TAB);
                out.push_str(&print_double(f64::from(weight as f32).exp()));
            }
            out.push('\n');
        }
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            for (cand_idx, cand) in form.candidates.iter().enumerate() {
                let cells = [
                    print_long(form_idx as i64 + 1),
                    form.input.clone(),
                    print_long(cand_idx as i64 + 1),
                    cand.form.clone(),
                    print_long(self.training_counts[form_idx][cand_idx] as i64),
                    print_long(self.test_counts[form_idx][cand_idx] as i64),
                ];
                out.push_str(&cells.join(TAB));
                out.push('\n');
            }
        }
        out.push('\n');
        out.push_str(&Self::format_input_file_content(tableau));
        out
    }

    /// `s.PrintContentOfAnInputFile(AllRivals:=True)`.
    fn format_input_file_content(tableau: &Tableau) -> String {
        let mut out = String::new();
        for names in [
            tableau
                .constraints
                .iter()
                .map(|c| c.full_name())
                .collect::<Vec<_>>(),
            tableau
                .constraints
                .iter()
                .map(|c| c.abbrev())
                .collect::<Vec<_>>(),
        ] {
            out.push_str("\t\t");
            for name in names {
                out.push_str(TAB);
                out.push_str(&name);
            }
            out.push('\n');
        }
        let violation_cells = |violations: &[i32]| -> String {
            violations
                .iter()
                .map(|&v| {
                    if v == 0 {
                        TAB.to_string()
                    } else {
                        format!("{TAB}{}", print_long(i64::from(v)))
                    }
                })
                .collect()
        };
        for form in &tableau.forms {
            out.push_str(&form.input);
            // Slot 0 holds the (empty) winner, which prints as a row of blanks.
            out.push_str(&format!(
                "\t\t{}\n",
                violation_cells(&vec![0; tableau.constraints.len()])
            ));
            for cand in &form.candidates {
                let frequency = if cand.frequency == 0.0 {
                    String::new()
                } else {
                    print_single(cand.frequency as f32)
                };
                out.push_str(&format!(
                    "\t{}\t{frequency}{}\n",
                    cand.form,
                    violation_cells(&cand.violations)
                ));
            }
        }
        out
    }

    /// `MostRecentWeights.txt`: `abbreviation<TAB>weight` per constraint.
    fn format_most_recent_weights(&self, tableau: &Tableau) -> String {
        tableau
            .constraints
            .iter()
            .zip(&self.weights)
            .map(|(c, &w)| format!("{}\t{}\n", c.abbrev(), print_single(w as f32)))
            .collect()
    }
}

#[wasm_bindgen]
impl NhgResult {
    /// Format results as text output for download: VB6 OTSoft's NHG draft output.
    pub fn format_output(&self, tableau: &Tableau, filename: &str) -> String {
        let mut sections = SectionCounter::default();
        let mut out = Self::format_header(filename, chrono::Local::now().naive_local());
        out.push_str(&self.format_weights_found(tableau, &mut sections));
        if !self.apriori.is_empty() {
            out.push_str(&format_a_priori_rankings(
                tableau,
                &self.apriori,
                &mut sections,
            ));
        }
        out.push_str(&self.format_matchup(tableau, &mut sections));
        out.push_str(&self.format_approximate_tableaux(tableau));
        out.push_str(&self.format_final_details(tableau, &mut sections));
        out
    }

    /// VB6 `TabbedOutput.txt`: a spreadsheet-friendly listing of weights and matchup counts.
    pub fn tabbed_output(&self, tableau: &Tableau) -> String {
        self.format_tabbed_output(tableau)
    }

    /// VB6 `MostRecentWeights.txt`; its text can seed a later run (initial weights from a
    /// previous run).
    pub fn most_recent_weights(&self, tableau: &Tableau) -> String {
        self.format_most_recent_weights(tableau)
    }
}

/// A learning run's state, as `NoisyHarmonicGrammarReportProgress` prints it.
pub(crate) struct NhgProgress<'a> {
    /// `TotalCycles`: advanced by the reporting frequency each time the "every so often"
    /// block runs, so it trails the trial count.
    pub cycle: usize,
    /// `mReportedNumberOfDataPresentations` (VB6 prints one less).
    pub reported_total: usize,
    /// The current stage (VB6 shows zero plasticity without one).
    pub stage: Option<&'a LearningStage>,
    pub custom_schedule: bool,
    pub weights: &'a [f64],
}

/// VB6 `NoisyHarmonicGrammarReportProgress` (`NoisyHarmonicGrammar.frm:2774`): the learning
/// progress box. Quirks kept: the total is one short, and the plasticity has three decimals.
pub(crate) fn learning_progress_text(progress: &NhgProgress, tableau: &Tableau) -> String {
    // `PlastMark As Single`.
    let (plast_mark, plast_faith) = progress
        .stage
        .map_or((0.0, 0.0), |s| (s.plast_mark as f32, s.plast_faith as f32));
    let mut out = learning_cycle_line(progress.cycle as i64, progress.reported_total as i64 - 1);
    if progress.custom_schedule {
        out.push('\n');
        out.push_str(&format!(
            "Plasticity for faithfulness is currently:  {}\n",
            three_dec_places(plast_faith)
        ));
        out.push_str(&format!(
            "Plasticity for markedness is currently:    {}\n",
            three_dec_places(plast_mark)
        ));
    } else {
        out.push_str(&format!(
            "Plasticity is currently {}.\n",
            three_dec_places(plast_faith)
        ));
    }
    out.push_str("Current weights:\n");
    let values: Vec<String> = progress
        .weights
        .iter()
        .map(|&w| three_dec_places(w as f32))
        .collect();
    out.push_str(&progress_value_lines(&values, tableau));
    out
}

/// The progress box while `NHGTestGrammar` tests the grammar.
pub(crate) fn testing_progress_text(completed: usize, total: usize) -> String {
    test_progress_text(completed, total, TestProgressCadence::AfterMultiples)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{InitialRankings, NhgOptions};

    const TABLEAU_TEXT: &str =
        "\t\t\t*Coda\tMax(t)\n\t\t\t*Coda\tMax\ntat\tta\t3\t\t1\n\ttat\t1\t1\t\n";

    /// A run with no learning and no testing, so every number in the report is determined by
    /// the initial weights: markedness 3, faithfulness 1.5.
    fn untrained_result(tweak: impl FnOnce(&mut NhgOptions)) -> (Tableau, NhgResult) {
        let tableau = Tableau::parse(TABLEAU_TEXT).unwrap();
        let mut opts = NhgOptions {
            cycles: 0,
            test_trials: 0,
            initial_weights_mode: InitialRankings::MarkednessFaithfulness,
            initial_weight_mark: 3.0,
            initial_weight_faith: 1.5,
            ..Default::default()
        };
        tweak(&mut opts);
        let result = tableau.run_nhg(&opts).unwrap();
        (tableau, result)
    }

    #[test]
    fn header_uses_vb6_date_format() {
        let at = chrono::NaiveDate::from_ymd_opt(2026, 1, 5)
            .unwrap()
            .and_hms_opt(9, 5, 0)
            .unwrap();
        assert_eq!(
            NhgResult::format_header("x.txt", at),
            "Result of Applying Noisy Harmonic Grammar to x.txt\n\n1-05-2026, 9:05 a.m.\n\nOTSoft 2.7, release date 2/1/2026\n"
        );
    }

    #[test]
    fn weights_come_first_in_file_order() {
        let (tableau, result) = untrained_result(|_| {});
        assert_eq!(
            result.format_weights_found(&tableau, &mut SectionCounter::default()),
            "\n1. Weights Found\n\n3.000        *Coda\n1.500        Max(t)\n"
        );
    }

    #[test]
    fn exponential_weights_add_a_column() {
        let (tableau, result) = untrained_result(|o| {
            o.exponential_nhg = true;
            o.initial_plasticity = 0.1;
            o.initial_weight_mark = 0.0;
            o.initial_weight_faith = 1.0;
        });
        assert_eq!(
            result.format_weights_found(&tableau, &mut SectionCounter::default()),
            "\n1. Weights Found\n\n0.000     1.000        *Coda\n1.000     2.718        Max(t)\n"
        );
    }

    #[test]
    fn matchup_prints_raw_counts_and_blanks_for_zero() {
        let (tableau, result) = untrained_result(|_| {});
        let mut sections = SectionCounter::default();
        sections.next_header("Weights Found");
        // Training counts are zero here (no learning), so the "Input #" column is blank too.
        let blank = " ".repeat(8);
        let row = |cand: &str, share: &str| {
            format!(
                "   {cand}{}{share}   0.000   {blank}   {blank}\n",
                " ".repeat(6 + 2 - crate::vb6::text::char_len(cand))
            )
        };
        assert_eq!(
            result.format_matchup(&tableau, &mut sections),
            format!(
                "\n2. Matchup to Input Frequencies\n\n\n   /tat/ Input Fr. Gen Fr.  Input #     Gen. #\n{}{}",
                row("ta", "0.750"),
                row("tat", "0.250")
            )
        );
    }

    #[test]
    fn learning_choices_are_echoed() {
        let (tableau, result) = untrained_result(|_| {});
        assert_eq!(
            result.format_variant_statements(),
            "   The algorithm used was the Classical version of Noisy Harmonic Grammar (Boersma and Pater 2013).\n\
             \n   Noise was set to have a standard deviation of 1.\n\
             \n   Negative weights were not permitted.\n\
             \x20  The number of times that a negative weight was clipped during learning and testing was 0 out of 0 chances.\n\
             \n   The number of ties between winner and rival was 0 out of 0 chances.\n\
             \x20  Ties were resolved by making a random choice.\n\
             \n   Noise was applied to constraints, hence the same for all candidates.\n\
             \n   Noise was applied before weights multiplied by violations.\n"
        );
        assert_eq!(
            result.format_initial_weights(&tableau),
            "\n   Initial Weights (final weights shown in parentheses)\n\n\
             3.000        3.000   3.000 (3.000)   *Coda\n\
             1.500        1.500   1.500 (1.500)   Max(t)\n"
        );
    }

    #[test]
    fn default_initial_weights_get_a_one_line_note() {
        let (tableau, result) =
            untrained_result(|o| o.initial_weights_mode = InitialRankings::AllSame);
        assert_eq!(
            result.format_initial_weights(&tableau),
            "\n   Initial Weights\n\n      All constraints started out at the default value of 0.\n"
        );
    }

    #[test]
    fn schedule_table_and_trial_total() {
        let (_, result) = untrained_result(|o| o.cycles = 400);
        let schedule = result.format_schedule();
        assert!(schedule.starts_with(
            "\n   Schedule for Plasticity\n\n      Stage   Trials   PlastMark  PlastFaith \n     1        100        2.000      2.000      \n"
        ), "{schedule}");
        assert!(
            schedule.ends_with("\n      There were a total of 400 learning trials.\n"),
            "{schedule}"
        );
    }

    #[test]
    fn testing_details_use_single_precision_error() {
        let (_, result) = untrained_result(|_| {});
        let details = result.format_testing_details(&mut SectionCounter::default());
        assert!(
            details.starts_with(
                "\n1. Testing the Grammar:  Details\n\nThe grammar was tested for 0 cycles.\n\n\
             Average error per candidate:  20.833 percent\n\n"
            ),
            "{details}"
        );
    }

    #[test]
    fn approximate_tableaux_follow_vb6_with_an_empty_winner() {
        let (tableau, result) = untrained_result(|o| {
            o.include_tableaux = true;
            o.axis_mode = crate::AxisMode::NeverSwitch;
        });
        assert_eq!(
            result.format_approximate_tableaux(&tableau),
            "\n/tat/: \n     *Coda (3)|Max (1.5)\n>             |         \n ta           |   1     \n tat    1     |         \n\n"
        );
    }

    #[test]
    fn approximate_tableaux_are_opt_in() {
        let (tableau, result) = untrained_result(|_| {});
        assert_eq!(result.format_approximate_tableaux(&tableau), "");
    }

    #[test]
    fn weight_labels_read_the_formatted_weight_back_as_a_number() {
        assert_eq!(NhgResult::weight_label(3.0), "3");
        assert_eq!(NhgResult::weight_label(1.2345), "1.235");
        assert_eq!(NhgResult::weight_label(-0.0001), "0");
        assert_eq!(NhgResult::weight_label(1234.5), "1234.5");
    }

    #[test]
    fn auxiliary_files() {
        let (tableau, result) = untrained_result(|_| {});
        assert_eq!(
            result.most_recent_weights(&tableau),
            "*Coda\t 3 \nMax\t 1.5 \n"
        );
        assert_eq!(
            result.tabbed_output(&tableau),
            "*Coda\t 3 \nMax\t 1.5 \n\
             \x201 \ttat\t 1 \tta\t 0 \t 0 \n\
             \x201 \ttat\t 2 \ttat\t 0 \t 0 \n\
             \n\
             \t\t\t*Coda\tMax(t)\n\
             \t\t\t*Coda\tMax\n\
             tat\t\t\t\t\n\
             \tta\t 3 \t\t 1 \n\
             \ttat\t 1 \t 1 \t\n"
        );
    }
}
