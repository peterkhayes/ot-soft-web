//! Plain-text printing primitives shared by reports, ported from VB6
//! `Module1.PrintPara` / `PrintLevel1Header` and `s.PrintTextTable`.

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

fn table(rows: &[Vec<String>], alignment: Alignment) -> String {
    let columns = rows.iter().map(Vec::len).max().unwrap_or(0);
    let width = |c: usize| rows.iter().filter_map(|r| r.get(c)).map(|s| s.chars().count()).max().unwrap_or(0);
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
        assert_eq!(centered_text_table(&rows), "Ab  Head\nx    ab \ny   abc \n\n");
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
