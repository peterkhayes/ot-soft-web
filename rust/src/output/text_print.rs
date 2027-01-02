//! Plain-text printing primitives shared by reports, ported from VB6
//! `Module1.PrintPara` / `PrintLevel1Header` and `s.PrintTextTable`.

use crate::tableau::Tableau;
use crate::vb6::num::{format_fixed, format_fixed_double, print_long};

/// VB6 `PrintPara` for the text file: `PARA` splits the text into lines
/// (blank segments are dropped), the last line is followed by a blank line.
pub(crate) fn para(text: &str) -> String {
    const MARKER: &str = "PARA";
    let mut segments: Vec<&str> = text.split(MARKER).collect();
    let last = segments.pop().unwrap_or("");
    let mut out = String::new();
    for segment in segments.into_iter().filter(|s| !s.trim().is_empty()) {
        out.push_str(segment);
        out.push('\n');
    }
    if !last.trim().is_empty() {
        out.push_str(last);
    }
    out.push_str("\n\n");
    out
}

/// VB6 `PrintLevel1Header`: blank line, numbered heading, blank line.
fn level1_header(number: usize, text: &str) -> String {
    format!("\n{number}. {text}\n\n")
}

/// Running counter for level-1 section numbers (VB6 `gLevel1HeadingNumber`).
#[derive(Debug, Default)]
pub(crate) struct SectionCounter(usize);

impl SectionCounter {
    /// A counter whose next header is number `completed + 1`.
    #[cfg(test)]
    pub(crate) fn starting_after(completed: usize) -> Self {
        SectionCounter(completed)
    }

    /// The number of the last header printed.
    #[cfg(test)]
    pub(crate) fn current(&self) -> usize {
        self.0
    }

    /// Advance the counter and return the heading for the next section.
    pub(crate) fn next_header(&mut self, text: &str) -> String {
        self.0 += 1;
        level1_header(self.0, text)
    }
}

/// VB6 `PrintTextTable` (uncentered): every column padded to its widest cell,
/// columns separated by two spaces, trailing spaces kept, then a blank line.
pub(crate) fn text_table(rows: &[Vec<String>]) -> String {
    table(rows, Alignment::Left)
}

/// VB6 `PrintTextTable` with `CenterCells`: as [`text_table`], but every column after the
/// first is centered (`CenteredFillout`: the odd space goes on the right).
pub(crate) fn centered_text_table(rows: &[Vec<String>]) -> String {
    table(rows, Alignment::Centered)
}

/// Width `Module1.Int8` pads to.
const INT8_WIDTH: usize = 8;

/// VB6 `ThreeDecPlaces`: `Trim(Format(x, "##,##0.000"))`.
pub(crate) fn three_dec_places(value: f32) -> String {
    format_fixed(value, 3)
}

/// `ThreeDecPlaces` of a `Double`.
pub(crate) fn three_dec_places_double(value: f64) -> String {
    format_fixed_double(value, 3)
}

/// VB6 `FourDecPlaces`: `Trim(Format(x, "##,##0.0000"))`. Takes a `Double`; a `Single` converts
/// exactly.
pub(crate) fn four_dec_places(value: f64) -> String {
    format_fixed_double(value, 4)
}

/// VB6 `FillStringTo`: pad on the right with spaces to `width` (never truncates).
pub(crate) fn fill_string_to(text: &str, width: usize) -> String {
    format!("{text:<width$}")
}

/// VB6 `Int8`: `Format(n, "########")` right-justified in eight columns. Quirk: the format
/// prints nothing for zero, so zero becomes eight spaces.
pub(crate) fn int8(value: i64) -> String {
    let digits = if value == 0 {
        String::new()
    } else {
        value.to_string()
    };
    format!("{digits:>INT8_WIDTH$}")
}

/// VB6 `NiceDate` and `NiceTime` joined by a comma: `Date$` with one leading zero removed
/// (`1-05-2026`), then `h:mm a.m.` / `h:mm p.m.`.
pub(crate) fn nice_date_time(now: chrono::NaiveDateTime) -> String {
    let date = now.format("%m-%d-%Y").to_string();
    let date = date.strip_prefix('0').unwrap_or(&date);
    let clock = now.format("%I:%M").to_string();
    let clock = clock.strip_prefix('0').unwrap_or(&clock);
    let meridian = if now.format("%p").to_string() == "AM" {
        "a.m."
    } else {
        "p.m."
    };
    format!("{date}, {clock} {meridian}")
}

/// [`nice_date_time`] of the current local time.
pub(crate) fn nice_date_time_now() -> String {
    nice_date_time(chrono::Local::now().naive_local())
}

// ─── Learner progress boxes (`pctProgressWindow`) ───────────────────────────

/// What a learner's progress box shows between `Cls` and the first report.
pub(crate) const LEARNING: &str = "Learning...";
/// `FillStringTo`/`RightJustifiedFill` width of the values in the progress boxes.
pub(crate) const PROGRESS_VALUE_WIDTH: usize = 11;
/// Gap between a value and the constraint name in the progress boxes.
pub(crate) const PROGRESS_NAME_GAP: &str = "   ";
/// GLA and NHG report test progress every this many test trials.
const TEST_PROGRESS_INTERVAL: usize = 500;

/// `Print "Completed learning cycle #"; CycleIndex&; "/"; Total`: numbers print with a sign
/// slot and a trailing space (`Completed learning cycle # 0 / 1000000 `).
pub(crate) fn learning_cycle_line(cycle: i64, total: i64) -> String {
    format!(
        "Completed learning cycle #{}/{}\n",
        print_long(cycle),
        print_long(total)
    )
}

/// `Print FillStringTo(ThreeDecPlaces(value), 11); "   "; mConstraintName(...)` for each
/// constraint (GLA and NHG progress boxes); `values` are already formatted.
pub(crate) fn progress_value_lines(values: &[String], tableau: &Tableau) -> String {
    values
        .iter()
        .zip(&tableau.constraints)
        .map(|(value, constraint)| {
            format!(
                "{}{PROGRESS_NAME_GAP}{}\n",
                fill_string_to(value, PROGRESS_VALUE_WIDTH),
                constraint.full_name()
            )
        })
        .collect()
}

/// Which test trial a testing loop last reported, given how many it has completed.
#[derive(Clone, Copy)]
pub(crate) enum TestProgressCadence {
    /// GLA `GLATestGrammar`: `If TrialIndex = ProgressCounter` (trials 500, 1000, ...).
    AtMultiples,
    /// NHG `NHGTestGrammar`: `If TrialIndex > ProgressCounter` (trials 501, 1001, ...).
    AfterMultiples,
}

/// The progress box while a grammar is tested: "Testing the grammar..." until the first
/// report, then `Print "Completed"; TrialIndex; "test trials /"; CyclesToTest`. VB6 reports
/// at the start of a trial; `completed` trials have finished.
pub(crate) fn test_progress_text(
    completed: usize,
    total: usize,
    cadence: TestProgressCadence,
) -> String {
    let reported = match cadence {
        TestProgressCadence::AtMultiples => {
            completed / TEST_PROGRESS_INTERVAL * TEST_PROGRESS_INTERVAL
        }
        TestProgressCadence::AfterMultiples if completed > TEST_PROGRESS_INTERVAL => {
            (completed - 1) / TEST_PROGRESS_INTERVAL * TEST_PROGRESS_INTERVAL + 1
        }
        TestProgressCadence::AfterMultiples => 0,
    };
    if reported == 0 {
        return "Testing the grammar...\n".to_string();
    }
    format!(
        "Completed{}test trials /{}\n",
        print_long(reported as i64),
        print_long(total as i64)
    )
}

#[derive(Clone, Copy)]
enum Alignment {
    Left,
    Centered,
}

fn pad(text: &str, width: usize, alignment: Alignment) -> String {
    let missing = width - text.chars().count();
    match alignment {
        Alignment::Left => format!("{text}{}", " ".repeat(missing)),
        Alignment::Centered => {
            let left = missing / 2;
            format!("{}{text}{}", " ".repeat(left), " ".repeat(missing - left))
        }
    }
}

/// Empty cells count as one space wide: the HTML printer, which runs first on the same array,
/// has turned them into `&nbsp;`, and `PrintTextTable` turns that into a space.
const EMPTY_CELL_WIDTH: usize = 1;

fn table(rows: &[Vec<String>], alignment: Alignment) -> String {
    let columns = rows.iter().map(Vec::len).max().unwrap_or(0);
    let width = |c: usize| {
        rows.iter()
            .filter_map(|r| r.get(c))
            .map(|s| s.chars().count())
            .max()
            .unwrap_or(0)
            .max(EMPTY_CELL_WIDTH)
    };
    let widths: Vec<usize> = (0..columns).map(width).collect();
    let mut out = String::new();
    for row in rows {
        let line: Vec<String> = widths
            .iter()
            .enumerate()
            .map(|(c, w)| {
                let cell = row.get(c).map_or("", String::as_str);
                pad(cell, *w, if c == 0 { Alignment::Left } else { alignment })
            })
            .collect();
        out.push_str(&line.join("  "));
        out.push('\n');
    }
    out.push('\n');
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn para_splits_on_marker() {
        assert_eq!(para("a  PARAb"), "a  \nb\n\n");
        assert_eq!(para("plain"), "plain\n\n");
    }

    #[test]
    fn centered_table_favors_left_and_keeps_first_column_left() {
        let rows = vec![
            vec!["Ab".to_string(), "Head".to_string()],
            vec!["x".to_string(), "ab".to_string()],
            vec!["y".to_string(), "abc".to_string()],
        ];
        assert_eq!(
            centered_text_table(&rows),
            "Ab  Head\nx    ab \ny   abc \n\n"
        );
    }

    #[test]
    fn module1_formatting_helpers() {
        assert_eq!(three_dec_places(1234.5678), "1,234.568");
        assert_eq!(fill_string_to("0.500", 10), "0.500     ");
        assert_eq!(int8(3031), "    3031");
        assert_eq!(int8(0), "        ");
        let at = |h, m| {
            chrono::NaiveDate::from_ymd_opt(2026, 1, 5)
                .unwrap()
                .and_hms_opt(h, m, 0)
                .unwrap()
        };
        assert_eq!(nice_date_time(at(9, 5)), "1-05-2026, 9:05 a.m.");
        assert_eq!(nice_date_time(at(15, 30)), "1-05-2026, 3:30 p.m.");
    }

    #[test]
    fn table_pads_every_column() {
        let rows = vec![
            vec!["".to_string(), "Abbr.".to_string()],
            vec!["1.".to_string(), "X".to_string()],
        ];
        assert_eq!(text_table(&rows), "    Abbr.\n1.  X    \n\n");
    }
}

/// The "A Priori Rankings" section of `Main.frm:PrintOutTheAprioriRankings` (without the
/// GLA-only note about the numerical gap): a table with "yes" at row i, column j when
/// constraint i was marked to dominate constraint j.
pub(crate) fn format_a_priori_rankings(
    tableau: &crate::tableau::Tableau,
    apriori: &[Vec<bool>],
    sections: &mut SectionCounter,
) -> String {
    let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
    let mut out = sections.next_header("A Priori Rankings");
    out.push_str(&para(
        "In the following table, \"yes\" means that the constraint of the indicated row PARAwas marked a priori to dominate the constraint in the given column.",
    ));
    let mut rows = vec![
        std::iter::once(String::new())
            .chain(abbrevs.iter().cloned())
            .collect::<Vec<_>>(),
    ];
    for (i, abbrev) in abbrevs.iter().enumerate() {
        let cells = (0..abbrevs.len()).map(|j| if apriori[i][j] { "yes" } else { "" }.to_string());
        rows.push(std::iter::once(abbrev.clone()).chain(cells).collect());
    }
    out.push_str(&centered_text_table(&rows));
    out
}
