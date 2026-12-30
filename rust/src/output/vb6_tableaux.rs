//! Literal port of the text-file half of VB6 `PrintTableaux.Main` (`PrintTableaux.bas`).
//!
//! Used by algorithms whose VB6 code hands this routine already-assembled arrays (GLA and NHG
//! "approximate tableaux", RCD/BCD/LFCD, FRed mini-tableaux, factorial typology). The caller supplies the data ([`TableauxInput`]) and the choices
//! ([`TableauxOptions`]); the module sorts the constraints by stratum, optionally sorts the
//! candidates by harmony, picks normal or reversed axes per form, and prints.
//!
//! Only the draft (`mTmpFile`) output is produced; the Word and HTML outputs are not ported.
//!
//! VB6 quirks reproduced:
//! - The constraint sort is VB6's unstable exchange sort on the strata.
//! - "Switch axes where needed" flags only the *first* form whose candidates are short enough
//!   (`PickAxes` does `Exit Sub` as soon as one qualifies).
//! - `GLA`-style tableaux omit the pointing finger, the `*` spacing columns and the stratum
//!   divider rows of the reversed layout.
//!
//! - `mTotalConstraintNameLength` is module-level and never reset, so every call adds to the
//!   total that "where needed" tests: later tableaux of a report are reversed sooner
//!   ([`AxisPicker`]).
//!
//! Not reproduced: that total also carries over from earlier runs of the same VB6 session; and
//! with "where needed" and short constraint labels VB6 crashes (error 9, unallocated flag
//! array), where normal tableaux are printed here.

use super::BROKEN_BAR;
use super::text_print::{SectionCounter, para, three_dec_places};
use crate::options::AxisMode;
use crate::tableau::InputForm;
use crate::vb6::sort::{exchange_sort_by, lexicographically_before};

/// `PickAxes` considers reversing axes only when the abbreviations total more than this
/// (each counted with one extra character).
const AXIS_REVERSAL_CONSTRAINT_LENGTH_THRESHOLD: usize = 75;
/// A form's candidates must be shorter than the constraint total plus this to be reversed.
const AXIS_REVERSAL_CANDIDATE_MARGIN: usize = 5;
/// Extra characters `PickAxes` counts per candidate.
const CANDIDATE_LENGTH_PADDING: usize = 2;
/// Violation counts at or above this print without the `*` columns' single-digit centering.
const SINGLE_DIGIT_LIMIT: i32 = 10;
/// VB6 `PointingFinger("tmpfile")`.
const POINTING_FINGER: &str = ">";
/// Stratum separator in the draft file when two constraints are in different strata.
const STRATUM_BAR: char = '|';
/// Fill of the stratum-divider row in reversed tableaux.
const DIVIDER_FILL: char = '-';

/// Which algorithm called (VB6 `gAlgorithmName = "GLA"` or not). Controls header text, pointing
/// finger, `*` spacing and stratum dividers.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum TableauStyle {
    /// `gAlgorithmName = "GLA"` (also used for GLA-MaxEnt): prints a "Tableaux" section header
    /// and explanatory paragraphs, no pointing finger.
    Gla,
    /// Any other algorithm (NHG, classical): no header; pointing finger, extra spacing columns.
    Other,
}

/// One input form as `PrintTableaux.Main` receives it.
#[derive(Clone, Debug)]
pub(crate) struct TableauxForm {
    /// VB6 `InputForm()`.
    pub input: String,
    /// VB6 `Winner()`: the top row of the tableau (may be empty, as in approximate tableaux).
    pub winner: String,
    /// Violations of the winner, in the caller's constraint order.
    pub winner_violations: Vec<i32>,
    /// Rivals and their violations (VB6 `Rival()`, `RivalViolations()`).
    pub rivals: Vec<TableauxRival>,
}

/// A rival candidate.
#[derive(Clone, Debug)]
pub(crate) struct TableauxRival {
    pub form: String,
    pub violations: Vec<i32>,
}

/// A candidate as `PrepareApproximateTableaux` sees it (GLA and NHG share the routine's logic).
pub(crate) struct ApproximateCandidate<'a> {
    pub form: &'a str,
    pub violations: &'a [i32],
    /// `mPercentageGenerated`: appended to the name, in parentheses, when positive.
    pub generated_proportion: f32,
}

/// `LocalStratum` of `PrepareApproximateTableaux`: the rank (1 = highest) of each constraint by
/// ranking value or weight, the first of equal values (in file order) ranking higher.
pub(crate) fn pseudostrata(values: &[f64]) -> Vec<usize> {
    const BEST_START: f64 = -1_000_000.0;
    let mut strata = vec![0usize; values.len()];
    for stratum in 1..=strata.len() {
        let mut best = BEST_START;
        let mut chosen = None;
        for (c, &value) in values.iter().enumerate() {
            if strata[c] == 0 && value > best {
                chosen = Some(c);
                best = value;
            }
        }
        if let Some(c) = chosen {
            strata[c] = stratum;
        }
    }
    strata
}

/// One form as `PrepareApproximateTableaux` assembles it. The "winner" is whatever the
/// nonstochastic grammar (`order`: constraint indices, highest ranked first) picks when VB6
/// starts from slot 0, the empty winner the file reader leaves with no violations; a candidate
/// with nonnegative violations never beats it, so the winner row is empty and every candidate
/// is a rival. If one did win, VB6 still reports as many rivals as there are candidates, so the
/// last is an empty row with no violations.
pub(crate) fn approximate_form(
    input: &str,
    candidates: &[ApproximateCandidate],
    order: &[usize],
    constraint_count: usize,
) -> TableauxForm {
    let violations_of =
        |slot: Option<usize>, c: usize| slot.map_or(0, |i| candidates[i].violations[c]);
    let mut best: Option<usize> = None;
    for candidate in 0..candidates.len() {
        for &c in order {
            let (mine, theirs) = (violations_of(Some(candidate), c), violations_of(best, c));
            if mine < theirs {
                best = Some(candidate);
                break;
            }
            if mine > theirs {
                break;
            }
        }
    }
    let name = |c: &ApproximateCandidate| {
        if c.generated_proportion > 0.0 {
            format!("{} ({})", c.form, three_dec_places(c.generated_proportion))
        } else {
            c.form.to_string()
        }
    };
    let (winner, winner_violations) = match best {
        Some(i) => (name(&candidates[i]), candidates[i].violations.to_vec()),
        None => (String::new(), vec![0; constraint_count]),
    };
    let mut rivals: Vec<TableauxRival> = candidates
        .iter()
        .enumerate()
        .filter(|(i, _)| Some(*i) != best)
        .map(|(_, c)| TableauxRival {
            form: name(c),
            violations: c.violations.to_vec(),
        })
        .collect();
    if best.is_some() {
        rivals.push(TableauxRival {
            form: String::new(),
            violations: vec![0; constraint_count],
        });
    }
    TableauxForm {
        input: input.to_string(),
        winner,
        winner_violations,
        rivals,
    }
}

/// The constraint and form data (VB6 `ConstraintName()` is unused by the text printer).
#[derive(Clone, Copy)]
pub(crate) struct TableauxInput<'a> {
    /// VB6 `Abbrev()`, possibly amplified (e.g. `Max(0.98)`).
    pub abbrevs: &'a [String],
    /// VB6 `Stratum()`: constraints with equal numbers share a stratum; lower ranks higher.
    pub strata: &'a [usize],
    pub forms: &'a [TableauxForm],
}

impl From<&InputForm> for TableauxForm {
    /// The winner and rivals of an input form, in file order.
    fn from(form: &InputForm) -> Self {
        let winner = &form.candidates[form.winner_index()];
        TableauxForm {
            input: form.input.clone(),
            winner: winner.form.clone(),
            winner_violations: winner.violations.clone(),
            rivals: form
                .rival_indices()
                .into_iter()
                .map(|r| TableauxRival {
                    form: form.candidates[r].form.clone(),
                    violations: form.candidates[r].violations.clone(),
                })
                .collect(),
        }
    }
}

/// The module-level state of `PickAxes`: the label total that grows with every call. Use one
/// picker for all the tableaux of a report.
#[derive(Debug, Default)]
pub(crate) struct AxisPicker {
    constraint_length: usize,
}

impl AxisPicker {
    /// `PickAxes`: per-form flags for "switch axes where needed". `candidate_names` holds each
    /// form's candidate names, winner included.
    pub(crate) fn pick<'a>(
        &mut self,
        abbrevs: impl IntoIterator<Item = &'a str>,
        candidate_names: &[Vec<&str>],
        axis_mode: AxisMode,
    ) -> Vec<bool> {
        self.constraint_length += abbrevs.into_iter().map(|a| len(a) + 1).sum::<usize>();
        // VB6 stops at the first form that qualifies.
        let first_short = (self.constraint_length > AXIS_REVERSAL_CONSTRAINT_LENGTH_THRESHOLD)
            .then(|| {
                candidate_names.iter().position(|names| {
                    let total: usize = names
                        .iter()
                        .map(|n| len(n) + CANDIDATE_LENGTH_PADDING)
                        .sum();
                    total < self.constraint_length + AXIS_REVERSAL_CANDIDATE_MARGIN
                })
            })
            .flatten();
        (0..candidate_names.len())
            .map(|form| match axis_mode {
                AxisMode::SwitchAll => true,
                AxisMode::NeverSwitch => false,
                AxisMode::SwitchWhereNeeded => first_short == Some(form),
            })
            .collect()
    }
}

/// The choices VB6 reads from the main form or receives as arguments.
#[derive(Clone, Copy)]
pub(crate) struct TableauxOptions {
    pub style: TableauStyle,
    /// `optSwitchAll` / `optSwitchSomeAxes` / `optNeverSwitchAxes`.
    pub axis_mode: AxisMode,
    /// `mnuSortCandidatesByHarmony.Checked`.
    pub sort_candidates_by_harmony: bool,
    /// `ExclamationPointChoice`: a `!` after the fatal violation, else a space (`mEx`).
    pub exclamation_points: bool,
}

/// Input data with constraints (and optionally rivals) put in printing order.
struct SortedTableaux {
    abbrevs: Vec<String>,
    strata: Vec<usize>,
    forms: Vec<TableauxForm>,
}

/// `PrintTableaux.Main`, draft file only. `sections` numbers the "Tableaux" header that
/// [`TableauStyle::Gla`] prints.
pub(crate) fn print_tableaux(
    input: TableauxInput,
    options: TableauxOptions,
    sections: &mut SectionCounter,
    axes: &mut AxisPicker,
) -> String {
    let sorted = sort_constraints(input);
    let sorted = if options.sort_candidates_by_harmony {
        sort_candidates(sorted)
    } else {
        sorted
    };
    let candidate_names: Vec<Vec<&str>> = sorted
        .forms
        .iter()
        .map(|form| {
            std::iter::once(form.winner.as_str())
                .chain(form.rivals.iter().map(|r| r.form.as_str()))
                .collect()
        })
        .collect();
    let reversal = axes.pick(
        sorted.abbrevs.iter().map(String::as_str),
        &candidate_names,
        options.axis_mode,
    );
    let mut out = String::new();
    if options.style == TableauStyle::Gla {
        out.push_str(&gla_header(sections));
    }
    for (form, reversed) in sorted.forms.iter().zip(reversal) {
        let printer = FormPrinter {
            sorted: &sorted,
            form,
            options,
        };
        out.push_str(&if reversed {
            printer.reversed()
        } else {
            printer.normal()
        });
    }
    out
}

/// The "Tableaux" heading and explanation printed for GLA.
fn gla_header(sections: &mut SectionCounter) -> String {
    let mut out = sections.next_header("Tableaux");
    for text in [
        "The following are approximate tableaux for this ranking.  PARAOutputs are derived simply by sorting the constraints by PARAtheir ranking value, with no stochastic variation.",
        "To diagnose variation, consult two things:",
        "--The candidate frequencies (which are the generated frequencies, not the input frequencies).",
        "--The probability that each constraint outranks the next one down, given directly after the constraint labels.",
    ] {
        out.push_str(&para(text));
    }
    out
}

/// `SetUpSortedArrays` + `SortTheConstraints`: exchange-sort the constraints by stratum,
/// carrying every form's violations along.
fn sort_constraints(input: TableauxInput) -> SortedTableaux {
    let mut order: Vec<usize> = (0..input.abbrevs.len()).collect();
    exchange_sort_by(&mut order, |&a, &b| input.strata[a] < input.strata[b]);
    let reorder =
        |violations: &[i32]| -> Vec<i32> { order.iter().map(|&c| violations[c]).collect() };
    SortedTableaux {
        abbrevs: order.iter().map(|&c| input.abbrevs[c].clone()).collect(),
        strata: order.iter().map(|&c| input.strata[c]).collect(),
        forms: input
            .forms
            .iter()
            .map(|form| TableauxForm {
                input: form.input.clone(),
                winner: form.winner.clone(),
                winner_violations: reorder(&form.winner_violations),
                rivals: form
                    .rivals
                    .iter()
                    .map(|rival| TableauxRival {
                        form: rival.form.clone(),
                        violations: reorder(&rival.violations),
                    })
                    .collect(),
            })
            .collect(),
    }
}

/// `SortTheCandidates`: pairwise exchange of rivals into harmonic order (constraints are already
/// ranked). The winner is untouched.
fn sort_candidates(mut sorted: SortedTableaux) -> SortedTableaux {
    for form in &mut sorted.forms {
        exchange_sort_by(&mut form.rivals, |inner, outer| {
            lexicographically_before(&inner.violations, &outer.violations)
        });
    }
    sorted
}

/// VB6 `Len` of a string.
fn len(text: &str) -> usize {
    text.chars().count()
}

/// A run of `count` spaces; VB6 `For SpaceIndex = 1 To count` does nothing when `count < 1`.
fn spaces(count: i64) -> String {
    " ".repeat(usize::try_from(count).unwrap_or(0))
}

/// Length of `Trim(Str(n))`.
fn digit_count(value: i32) -> i64 {
    value.to_string().chars().count() as i64
}

/// Half a column width, `Int(SpacesAvailable / 2)`.
fn half(width: usize) -> i64 {
    (width / 2) as i64
}

/// Prints one form's tableau.
struct FormPrinter<'a> {
    sorted: &'a SortedTableaux,
    form: &'a TableauxForm,
    options: TableauxOptions,
}

impl FormPrinter<'_> {
    fn is_gla(&self) -> bool {
        self.options.style == TableauStyle::Gla
    }

    fn fatal_mark(&self) -> char {
        if self.options.exclamation_points {
            super::FATAL_MARK
        } else {
            super::NO_FATAL_MARK
        }
    }

    /// The separator after constraint `c` in a row: broken bar within a stratum, bar between
    /// strata, newline after the last.
    fn separator(&self, c: usize) -> String {
        let strata = &self.sorted.strata;
        if c + 1 == strata.len() {
            "\n".to_string()
        } else if strata[c] == strata[c + 1] {
            BROKEN_BAR.to_string()
        } else {
            STRATUM_BAR.to_string()
        }
    }

    fn first_line(&self) -> String {
        format!("\n/{}/: \n", self.form.input)
    }

    /// `PrintNormalTableaux`: constraints across, candidates down.
    fn normal(&self) -> String {
        let form = self.form;
        let first_column_width = std::iter::once(len(&form.winner))
            .chain(form.rivals.iter().map(|r| len(&r.form)))
            .max()
            .unwrap_or(0);
        let mut out = self.first_line();
        out.push_str(&spaces(first_column_width as i64 + 1));
        if !self.is_gla() {
            out.push(' ');
        }
        for (c, abbrev) in self.sorted.abbrevs.iter().enumerate() {
            out.push_str(abbrev);
            out.push_str(&self.separator(c));
        }
        if !self.is_gla() {
            out.push_str(POINTING_FINGER);
        }
        out.push_str(&form.winner);
        out.push_str(&spaces(
            first_column_width as i64 + 1 - len(&form.winner) as i64,
        ));
        for (c, &violations) in form.winner_violations.iter().enumerate() {
            out.push_str(&self.winner_cell(c, violations));
            out.push_str(&self.separator(c));
        }
        for rival in &form.rivals {
            if !self.is_gla() {
                out.push(' ');
            }
            out.push_str(&rival.form);
            out.push_str(&spaces(
                first_column_width as i64 + 1 - len(&rival.form) as i64,
            ));
            let mut fatal_found = false;
            for (c, &violations) in rival.violations.iter().enumerate() {
                out.push_str(&self.rival_cell(c, violations, &mut fatal_found));
                out.push_str(&self.separator(c));
            }
        }
        out.push('\n');
        out
    }

    /// `PrintTheWinnersViolations`, draft file: the count centered under the abbreviation.
    fn winner_cell(&self, c: usize, violations: i32) -> String {
        let available = len(&self.sorted.abbrevs[c]);
        let after = spaces(available as i64 - half(available));
        match violations {
            0 => spaces(available as i64),
            v if v < SINGLE_DIGIT_LIMIT => format!("{}{v}{after}", spaces(half(available) - 1)),
            v => format!(
                "{}{v}{after}",
                spaces(half(available) - 1 - (digit_count(v) - 1))
            ),
        }
    }

    /// `PrintRivalViolations`, draft file: the first violation exceeding the winner's is fatal.
    fn rival_cell(&self, c: usize, violations: i32, fatal_found: &mut bool) -> String {
        let available = len(&self.sorted.abbrevs[c]);
        if violations == 0 {
            return spaces(available as i64);
        }
        let before = spaces(half(available) - digit_count(violations));
        if !*fatal_found && violations > self.form.winner_violations[c] {
            *fatal_found = true;
            format!(
                "{before}{violations}{}{}",
                self.fatal_mark(),
                spaces(available as i64 - half(available) - 1)
            )
        } else {
            format!(
                "{before}{violations}{}",
                spaces(available as i64 - half(available))
            )
        }
    }

    /// `PrintReversedAxisTableaux`: candidates across, constraints down.
    fn reversed(&self) -> String {
        let form = self.form;
        let abbrevs = &self.sorted.abbrevs;
        let first_column_width = abbrevs.iter().map(|a| len(a)).max().unwrap_or(0);
        let extra = usize::from(!self.is_gla());
        let mut out = self.first_line();
        out.push_str(&spaces(first_column_width as i64 + 1));
        out.push('|');
        if !self.is_gla() {
            out.push_str(POINTING_FINGER);
        }
        out.push_str(&form.winner);
        out.push('|');
        for (r, rival) in form.rivals.iter().enumerate() {
            if !self.is_gla() {
                out.push(' ');
            }
            out.push_str(&rival.form);
            if r + 1 < form.rivals.len() {
                out.push('|');
            }
        }
        out.push('\n');

        let mut exclamation_done = vec![false; form.rivals.len()];
        for (c, abbrev) in abbrevs.iter().enumerate() {
            if c > 0 && !self.is_gla() && self.sorted.strata[c] > self.sorted.strata[c - 1] {
                out.push_str(&self.divider_row());
            }
            out.push_str(abbrev);
            out.push_str(&spaces(first_column_width as i64 + 1 - len(abbrev) as i64));
            out.push('|');
            let winner_width = len(&form.winner) + extra;
            let winner_violations = form.winner_violations[c];
            if winner_violations > 0 {
                out.push_str(&spaces(half(winner_width) - digit_count(winner_violations)));
                out.push_str(&winner_violations.to_string());
                out.push_str(&spaces(winner_width as i64 - half(winner_width)));
            } else {
                out.push_str(&spaces(winner_width as i64));
            }
            out.push('|');
            for (r, rival) in form.rivals.iter().enumerate() {
                let width = len(&rival.form) + extra;
                let violations = rival.violations[c];
                if violations > winner_violations && !exclamation_done[r] {
                    exclamation_done[r] = true;
                    out.push_str(&spaces(half(width) - digit_count(violations)));
                    out.push_str(&violations.to_string());
                    out.push(self.fatal_mark());
                    out.push_str(&spaces(width as i64 - half(width) - 1));
                } else if violations > 0 {
                    out.push_str(&spaces(half(width) - 1));
                    out.push_str(&violations.to_string());
                    out.push_str(&spaces(width as i64 - half(width)));
                } else {
                    out.push_str(&spaces(width as i64));
                }
                if r + 1 < form.rivals.len() {
                    out.push('|');
                }
            }
            out.push('\n');
        }
        out
    }

    /// The row of dashes between strata in reversed (non-GLA) tableaux. VB6 ends the line inside
    /// the rivals loop, so a form without rivals gets no line break here.
    fn divider_row(&self) -> String {
        let form = self.form;
        let abbrevs = &self.sorted.abbrevs;
        let first_column_width = abbrevs.iter().map(|a| len(a)).max().unwrap_or(0);
        let dashes = |count: usize| DIVIDER_FILL.to_string().repeat(count);
        let mut out = dashes(first_column_width + 1);
        out.push('|');
        out.push_str(&dashes(len(&form.winner) + 1));
        out.push('|');
        for (r, rival) in form.rivals.iter().enumerate() {
            out.push_str(&dashes(len(&rival.form) + 1));
            out.push(if r + 1 < form.rivals.len() { '|' } else { '\n' });
        }
        out
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rival(form: &str, violations: &[i32]) -> TableauxRival {
        TableauxRival {
            form: form.to_string(),
            violations: violations.to_vec(),
        }
    }

    /// The shape of a GLA approximate tableau: empty winner, every candidate a rival. File order
    /// is Max(0.9), *Coda; the strata put *Coda first.
    fn print(style: TableauStyle, axis_mode: AxisMode) -> String {
        let abbrevs = vec!["Max(0.9)".to_string(), "*Coda".to_string()];
        let strata = [2, 1];
        let form = TableauxForm {
            input: "tat".to_string(),
            winner: String::new(),
            winner_violations: vec![0, 0],
            rivals: vec![rival("ta (0.750)", &[1, 0]), rival("tat (0.250)", &[0, 1])],
        };
        let options = TableauxOptions {
            style,
            axis_mode,
            sort_candidates_by_harmony: true,
            exclamation_points: false,
        };
        print_tableaux(
            TableauxInput {
                abbrevs: &abbrevs,
                strata: &strata,
                forms: &[form],
            },
            options,
            &mut SectionCounter::default(),
            &mut AxisPicker::default(),
        )
    }

    #[test]
    fn gla_header_precedes_the_tableaux() {
        let text = print(TableauStyle::Gla, AxisMode::NeverSwitch);
        assert!(
            text.starts_with(
                "\n1. Tableaux\n\n\
                 The following are approximate tableaux for this ranking.  \n\
                 Outputs are derived simply by sorting the constraints by \n\
                 their ranking value, with no stochastic variation.\n\n\
                 To diagnose variation, consult two things:\n\n\
                 --The candidate frequencies (which are the generated frequencies, not the input frequencies).\n\n\
                 --The probability that each constraint outranks the next one down, given directly after the constraint labels.\n\n\
                 \n/tat/: \n"
            ),
            "{text}"
        );
        assert!(!print(TableauStyle::Other, AxisMode::NeverSwitch).contains("Tableaux"));
    }

    #[test]
    fn normal_axes_center_counts_and_mark_the_fatal_violation() {
        let text = print(TableauStyle::Gla, AxisMode::NeverSwitch);
        let body = &text[text.find("\n/tat/").unwrap()..];
        let expected = [
            "".to_string(),
            "/tat/: ".to_string(),
            format!("{}*Coda|Max(0.9)", " ".repeat(12)),
            format!("{}|{}", " ".repeat(17), " ".repeat(8)),
            format!("ta (0.750)  {}|   1    ", " ".repeat(5)),
            format!("tat (0.250) {} 1   |{}", "", " ".repeat(8)),
            "".to_string(),
            "".to_string(),
        ]
        .join("\n");
        assert_eq!(body, expected);
    }

    #[test]
    fn reversed_axes_put_candidates_across() {
        let text = print(TableauStyle::Gla, AxisMode::SwitchAll);
        let body = &text[text.find("\n/tat/").unwrap()..];
        let expected = [
            "".to_string(),
            "/tat/: ".to_string(),
            format!("{}||ta (0.750)|tat (0.250)", " ".repeat(9)),
            format!("*Coda    ||{}|    1      ", " ".repeat(10)),
            format!("Max(0.9) ||    1     |{}", " ".repeat(11)),
            "".to_string(),
        ]
        .join("\n");
        assert_eq!(body, expected);
    }

    #[test]
    fn other_style_adds_pointing_finger_and_spacing_column() {
        let text = print(TableauStyle::Other, AxisMode::NeverSwitch);
        let body = &text[text.find("\n/tat/").unwrap()..];
        let lines: Vec<&str> = body.lines().collect();
        assert_eq!(lines[2], format!("{}*Coda|Max(0.9)", " ".repeat(13)));
        assert!(
            lines[3].starts_with(&format!(">{}", " ".repeat(12))),
            "{body}"
        );
        assert!(lines[4].starts_with(" ta (0.750)"), "{body}");
    }
}
