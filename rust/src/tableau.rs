//! OT Tableau data structures and parsing
//!
//! This module contains the core data structures for representing Optimality Theory
//! tableaux, including constraints, candidates, input forms, and the tableau itself.

use crate::error::OtError;
use crate::vb6;
use wasm_bindgen::prelude::*;

/// Represents a constraint in an OT tableau
#[wasm_bindgen]
#[derive(Debug, Clone)]
pub struct Constraint {
    full_name: String,
    abbrev: String,
}

#[wasm_bindgen]
impl Constraint {
    #[wasm_bindgen(constructor)]
    pub fn new(full_name: String, abbrev: String) -> Self {
        Constraint { full_name, abbrev }
    }

    #[wasm_bindgen(getter)]
    pub fn full_name(&self) -> String {
        self.full_name.clone()
    }

    #[wasm_bindgen(getter)]
    pub fn abbrev(&self) -> String {
        self.abbrev.clone()
    }

    /// Whether this constraint is a Faithfulness constraint, judged by its full name
    /// (see [`is_faithfulness_name`]).
    pub fn is_faithfulness(&self) -> bool {
        is_faithfulness_name(&self.full_name)
    }
}

/// Whether a constraint name looks like a Faithfulness constraint: the first three characters,
/// lower-cased, are one of `ide fai id( max dep map *ma`, or the name starts with `F:` (case
/// sensitive). Reproduces VB6 `Main.frm:FaithfulnessConstraint` (`LCase(Left(s, 3))`, which counts
/// characters, not bytes). Names are not trimmed.
pub fn is_faithfulness_name(name: &str) -> bool {
    let lower_prefix: String = name.chars().take(3).collect::<String>().to_lowercase();
    matches!(
        lower_prefix.as_str(),
        "ide" | "fai" | "id(" | "max" | "dep" | "map" | "*ma"
    ) || name.starts_with("F:")
}

/// Represents a candidate output form
#[wasm_bindgen]
#[derive(Debug, Clone)]
pub struct Candidate {
    pub(crate) form: String,
    pub(crate) frequency: f64,
    pub(crate) violations: Vec<i32>,
}

#[wasm_bindgen]
impl Candidate {
    #[wasm_bindgen(getter)]
    pub fn form(&self) -> String {
        self.form.clone()
    }

    #[wasm_bindgen(getter)]
    pub fn frequency(&self) -> f64 {
        self.frequency
    }

    pub fn get_violation(&self, constraint_index: usize) -> Option<i32> {
        self.violations.get(constraint_index).copied()
    }
}

/// Represents an input form with its candidates
#[wasm_bindgen]
#[derive(Debug, Clone)]
pub struct InputForm {
    pub(crate) input: String,
    pub(crate) candidates: Vec<Candidate>,
}

#[wasm_bindgen]
impl InputForm {
    #[wasm_bindgen(getter)]
    pub fn input(&self) -> String {
        self.input.clone()
    }

    pub fn candidate_count(&self) -> usize {
        self.candidates.len()
    }

    pub fn get_candidate(&self, index: usize) -> Option<Candidate> {
        self.candidates.get(index).cloned()
    }
}

/// Which kind of line a non-blank line of the file is (VB6 `LineNumber` and
/// `AbbreviationRowIsUsed`, `Main.frm:4036`).
#[derive(Clone, Copy, PartialEq, Eq)]
enum RowKind {
    /// Line 1: full constraint names.
    Names,
    /// Line 2 when the file has an abbreviation row.
    Abbreviations,
    /// Input, candidate, frequency and violations.
    Data,
}

/// Whether the first pass over the file (`Main.frm:RedimensionTheArrays`) counts any input; if
/// not, VB6 refuses the file. It always takes the first two lines for headers, and counts a line
/// only if a tab follows its input.
fn has_countable_input(lines: &[&str]) -> bool {
    lines
        .iter()
        .map(|line| vb6::text::trim(line))
        .filter(|line| !line.is_empty())
        .skip(2)
        .filter_map(|line| line.split_once('\t'))
        .any(|(input, _)| !vb6::text::trim(input).is_empty())
}

/// Split the second physical line into trimmed cells the way `DigestTabDelimitedTextFile`
/// does before deciding whether it is an abbreviation row (`Main.frm:4009`): chomp until the
/// remainder is blank (spaces only), so trailing blank cells are dropped.
fn second_row_cells(line: &str) -> Vec<&str> {
    let mut cells = Vec::new();
    let mut rest = line;
    loop {
        let (cell, residue) = rest.split_once('\t').unwrap_or((rest, ""));
        cells.push(vb6::text::trim(cell));
        rest = residue;
        if vb6::text::trim(rest).is_empty() {
            return cells;
        }
    }
}

/// VB6 `SecondRowIsViolations` (`Main.frm:4373`): the second row is data when it has an input
/// and a candidate, and every cell from the fourth on is blank or an integer.
///
/// VB6 reads `SecondRow(2)` without a bounds check, so a one-cell row with an input is a
/// runtime error (`InputFileProgramError`).
fn second_row_is_violations(cells: &[&str]) -> Result<bool, OtError> {
    if cells[0].is_empty() {
        return Ok(false);
    }
    let Some(candidate) = cells.get(1) else {
        return Err(OtError::InputFileProgramError { row: 2 });
    };
    if candidate.is_empty() {
        return Ok(false);
    }
    Ok(cells
        .iter()
        .skip(3)
        .all(|cell| cell.is_empty() || vb6::num::is_an_integer(cell)))
}

/// An input form being assembled. VB6 keeps the *current* form (`mNumberOfForms`) and
/// appends candidates to it; rows before any form write into array slot 0 and are lost.
struct FormBuilder {
    input: String,
    candidates: Vec<Candidate>,
}

/// Represents an OT tableau
#[wasm_bindgen]
#[derive(Debug, Clone)]
pub struct Tableau {
    pub(crate) constraints: Vec<Constraint>,
    pub(crate) forms: Vec<InputForm>,
}

#[wasm_bindgen]
impl Tableau {
    /// Parse a tableau from tab-delimited text, as `DigestTabDelimitedTextFile`
    /// (`Main.frm:3991`) reads it. Decode file bytes with [`vb6::text::decode_input_bytes`] first.
    ///
    /// - Lines end at CR or CRLF (VB6 `Line Input`, plus lone LF; see `split_lines`); lines whose characters are all below
    ///   code 32 are skipped. Nothing is trimmed except candidates (VB6 `Trim`, spaces only).
    /// - Line 1 holds constraint names from the fourth cell on, blank names included.
    /// - Line 2 is a data row if [`second_row_is_violations`], else abbreviations; missing
    ///   abbreviations are filled from the names, extra ones are an error.
    /// - A new input form starts at each row with a non-blank first cell; other rows add
    ///   candidates to the current form, however few cells they have. More violation cells
    ///   than constraints is an error; non-numeric violation cells count as 0.
    pub fn parse(text: &str) -> Result<Tableau, OtError> {
        let lines = vb6::text::split_lines(text);
        if lines.len() < 2 {
            return Err(OtError::TableauTooShort);
        }
        if !has_countable_input(&lines) {
            return Err(OtError::NoInputForms);
        }
        let abbreviation_row_is_used = !second_row_is_violations(&second_row_cells(lines[1]))?;

        let mut full_names: Vec<String> = Vec::new();
        let mut abbrevs: Vec<String> = Vec::new();
        let mut forms: Vec<FormBuilder> = Vec::new();

        let non_blank_lines = lines.iter().filter(|l| !vb6::text::is_vacuous_line(l));
        for (index, line) in non_blank_lines.enumerate() {
            let line_number = index + 1;
            let cells = vb6::text::chomp_cells(line);
            let kind = match line_number {
                1 => RowKind::Names,
                2 if abbreviation_row_is_used => RowKind::Abbreviations,
                _ => RowKind::Data,
            };
            match kind {
                RowKind::Names => {
                    full_names = cells.iter().skip(3).map(|c| c.to_string()).collect();
                    abbrevs = full_names.clone();
                }
                RowKind::Abbreviations => {
                    let given = cells.len().saturating_sub(3);
                    if given > full_names.len() {
                        return Err(OtError::ConstraintNameMismatch {
                            full_names: full_names.len(),
                            abbreviations: given,
                        });
                    }
                    for (slot, cell) in abbrevs.iter_mut().zip(cells.iter().skip(3)) {
                        *slot = cell.to_string();
                    }
                    // VB6 fills the rest from `mConstraintName(ColumnNumber - 3 + 1 ..)`;
                    // a one-cell row makes that start index negative (runtime error).
                    if cells.len() < 2 {
                        return Err(OtError::InputFileProgramError { row: line_number });
                    }
                }
                RowKind::Data => {
                    // As above: filling in the rest of a one-cell row starts at a negative index.
                    if cells.len() < 2 {
                        return Err(OtError::InputFileProgramError { row: line_number });
                    }
                    Self::read_data_row(&cells, line_number, full_names.len(), &mut forms)?
                }
            }
        }

        if full_names.is_empty() {
            return Err(OtError::NoConstraints);
        }
        if forms.is_empty() {
            return Err(OtError::NoInputForms);
        }
        let forms = forms
            .into_iter()
            .map(|form| InputForm {
                input: form.input,
                candidates: form.candidates,
            })
            .collect();
        let constraints = full_names
            .into_iter()
            .zip(abbrevs)
            .map(|(full_name, abbrev)| Constraint { full_name, abbrev })
            .collect();
        Ok(Tableau { constraints, forms })
    }
}

impl Tableau {
    /// One input/candidate/frequency/violations row (`Main.frm:4100`), cell by cell.
    fn read_data_row(
        cells: &[&str],
        line_number: usize,
        constraint_count: usize,
        forms: &mut Vec<FormBuilder>,
    ) -> Result<(), OtError> {
        for (index, cell) in cells.iter().enumerate() {
            let column = index + 1;
            match column {
                1 => {
                    if !vb6::text::trim(cell).is_empty() {
                        forms.push(FormBuilder {
                            input: cell.to_string(),
                            candidates: Vec::new(),
                        });
                    }
                }
                2 => {
                    if let Some(form) = forms.last_mut() {
                        form.candidates.push(Candidate {
                            form: vb6::text::trim(cell).to_string(),
                            frequency: 0.0,
                            violations: vec![0; constraint_count],
                        });
                    }
                }
                3 => {
                    if let Some(candidate) = forms.last_mut().and_then(|f| f.candidates.last_mut())
                    {
                        candidate.frequency = vb6::num::parse_frequency(cell);
                    }
                }
                _ if column > constraint_count + 3 => {
                    return Err(OtError::TooManyViolationColumns { row: line_number });
                }
                _ => {
                    if let Some(candidate) = forms.last_mut().and_then(|f| f.candidates.last_mut())
                    {
                        candidate.violations[column - 4] = vb6::num::parse_violation(cell);
                    }
                }
            }
        }
        Ok(())
    }
}

#[wasm_bindgen]
impl Tableau {
    pub fn constraint_count(&self) -> usize {
        self.constraints.len()
    }

    pub fn form_count(&self) -> usize {
        self.forms.len()
    }

    pub fn get_constraint(&self, index: usize) -> Option<Constraint> {
        self.constraints.get(index).cloned()
    }

    pub fn get_form(&self, index: usize) -> Option<InputForm> {
        self.forms.get(index).cloned()
    }
}

/// Return indices sorted by `values[i]` descending.
///
/// Used by output formatters to display constraints ranked by weight/ranking value.
/// NaN values sort as equal (fallback to `Ordering::Equal`).
pub fn sorted_indices_descending(values: &[f64]) -> Vec<usize> {
    let mut indices: Vec<usize> = (0..values.len()).collect();
    indices.sort_by(|&a, &b| {
        values[b]
            .partial_cmp(&values[a])
            .unwrap_or(std::cmp::Ordering::Equal)
    });
    indices
}

#[cfg(test)]
mod tests {
    use super::*;

    fn load_tiny_example() -> String {
        std::fs::read_to_string("../examples/TinyIllustrativeFile.txt")
            .expect("Failed to load examples/TinyIllustrativeFile.txt")
    }

    #[test]
    fn test_parse_tiny_example() {
        let tiny_example = load_tiny_example();
        let tableau = Tableau::parse(&tiny_example).expect("Failed to parse tiny example");

        // Test constraint count
        assert_eq!(tableau.constraint_count(), 4, "Should have 4 constraints");

        // Test constraint names
        let constraint_0 = tableau.get_constraint(0).unwrap();
        assert_eq!(constraint_0.full_name(), "*No Onset");
        assert_eq!(constraint_0.abbrev(), "*NoOns");

        let constraint_3 = tableau.get_constraint(3).unwrap();
        assert_eq!(constraint_3.full_name(), "Dep(?)");
        assert_eq!(constraint_3.abbrev(), "Dep");

        // Test form count
        assert_eq!(tableau.form_count(), 3, "Should have 3 input forms");

        // Test first input form "a"
        let form_0 = tableau.get_form(0).unwrap();
        assert_eq!(form_0.input(), "a");
        assert_eq!(form_0.candidate_count(), 2);

        // Test first candidate of "a" -> "?a" with frequency 1
        let cand_0 = form_0.get_candidate(0).unwrap();
        assert_eq!(cand_0.form(), "?a");
        assert_eq!(cand_0.frequency(), 1.0);
        assert_eq!(cand_0.get_violation(0), Some(0)); // *NoOns
        assert_eq!(cand_0.get_violation(1), Some(0)); // *Coda
        assert_eq!(cand_0.get_violation(2), Some(0)); // Max
        assert_eq!(cand_0.get_violation(3), Some(1)); // Dep

        // Test second candidate of "a" -> "a" with frequency 0
        let cand_1 = form_0.get_candidate(1).unwrap();
        assert_eq!(cand_1.form(), "a");
        assert_eq!(cand_1.frequency(), 0.0);
        assert_eq!(cand_1.get_violation(0), Some(1)); // *NoOns
        assert_eq!(cand_1.get_violation(1), Some(0)); // *Coda
        assert_eq!(cand_1.get_violation(2), Some(0)); // Max
        assert_eq!(cand_1.get_violation(3), Some(0)); // Dep
    }

    #[test]
    fn test_parse_second_input_form() {
        let tiny_example = load_tiny_example();
        let tableau = Tableau::parse(&tiny_example).expect("Failed to parse tiny example");

        // Test second input form "tat"
        let form_1 = tableau.get_form(1).unwrap();
        assert_eq!(form_1.input(), "tat");
        assert_eq!(form_1.candidate_count(), 2);

        // Test "tat" -> "ta"
        let cand_0 = form_1.get_candidate(0).unwrap();
        assert_eq!(cand_0.form(), "ta");
        assert_eq!(cand_0.frequency(), 1.0);
        assert_eq!(cand_0.get_violation(0), Some(0)); // *NoOns
        assert_eq!(cand_0.get_violation(1), Some(0)); // *Coda
        assert_eq!(cand_0.get_violation(2), Some(1)); // Max (deleted t)
        assert_eq!(cand_0.get_violation(3), Some(0)); // Dep

        // Test "tat" -> "tat"
        let cand_1 = form_1.get_candidate(1).unwrap();
        assert_eq!(cand_1.form(), "tat");
        assert_eq!(cand_1.frequency(), 0.0);
        assert_eq!(cand_1.get_violation(0), Some(0)); // *NoOns
        assert_eq!(cand_1.get_violation(1), Some(1)); // *Coda
        assert_eq!(cand_1.get_violation(2), Some(0)); // Max
        assert_eq!(cand_1.get_violation(3), Some(0)); // Dep
    }

    #[test]
    fn test_parse_fractional_frequencies_and_violations() {
        let text = "\t\t\tC1\tC2\tC3\tC4\tC5\n\t\t\tC1\tC2\tC3\tC4\tC5\nin\ta\t0.5\t1.0\t1.5\t2.5\tx\t\nin2\tb\t33.3\t0\t0\t0\t0\t0\n\tc\t1e2\t0\t0\t0\t0\t0\n\td\t2abc\t0\t0\t0\t0\t0\n";
        let t = Tableau::parse(text).unwrap();
        let a = t.get_form(0).unwrap().get_candidate(0).unwrap();
        assert_eq!(a.frequency() as f32, 0.5_f32);
        let v: Vec<i32> = (0..5).map(|i| a.get_violation(i).unwrap()).collect();
        assert_eq!(v, vec![1, 2, 2, 0, 0]);
        let f = |c: usize| t.get_form(1).unwrap().get_candidate(c).unwrap().frequency();
        assert_eq!(f(0) as f32, 33.3_f32);
        assert_eq!(f(1), 100.0);
        assert_eq!(f(2), 2.0);
    }

    #[test]
    fn test_parse_third_input_form() {
        let tiny_example = load_tiny_example();
        let tableau = Tableau::parse(&tiny_example).expect("Failed to parse tiny example");

        // Test third input form "at"
        let form_2 = tableau.get_form(2).unwrap();
        assert_eq!(form_2.input(), "at");
        assert_eq!(form_2.candidate_count(), 4);

        // Test all four candidates
        let candidates = vec![
            ("?a", 1, vec![0, 0, 1, 1]),
            ("?at", 0, vec![0, 1, 0, 1]),
            ("a", 0, vec![1, 0, 1, 0]),
            ("at", 0, vec![1, 1, 0, 0]),
        ];

        for (i, (form, freq, viols)) in candidates.iter().enumerate() {
            let cand = form_2.get_candidate(i).unwrap();
            assert_eq!(cand.form(), *form);
            assert_eq!(cand.frequency(), *freq as f64);
            for (j, expected_viol) in viols.iter().enumerate() {
                assert_eq!(
                    cand.get_violation(j),
                    Some(*expected_viol),
                    "Candidate {} violation {} mismatch",
                    i,
                    j
                );
            }
        }
    }

    #[test]
    fn test_parse_empty_input() {
        let result = Tableau::parse("");
        assert!(result.is_err());
        assert!(result.unwrap_err().to_string().contains("at least 2 lines"));
    }

    #[test]
    fn test_parse_no_constraints() {
        let input = "\t\t\t\n\t\t\t\na\tb\t1";
        let result = Tableau::parse(input);
        assert!(result.is_err());
        assert!(
            result
                .unwrap_err()
                .to_string()
                .contains("No constraints found")
        );
    }

    #[test]
    fn test_parse_more_abbreviations_than_names_is_an_error() {
        let input = "\t\t\tCon1\n\t\t\tC1\tC2\na\tb\t1\t0";
        let err = Tableau::parse(input).unwrap_err();
        assert_eq!(err.code(), "constraint_name_mismatch");
    }

    #[test]
    fn test_parse_missing_abbreviations_come_from_names() {
        let input = "\t\t\tCon1\tCon2\n\t\t\tC1\na\tb\t1\t0\t0";
        let t = Tableau::parse(input).unwrap();
        assert_eq!(t.get_constraint(0).unwrap().abbrev(), "C1");
        assert_eq!(t.get_constraint(1).unwrap().abbrev(), "Con2");
    }

    #[test]
    fn test_parse_output_without_input_is_ignored() {
        // VB6 stores such rows in array slot 0, which nothing reads.
        let input = "\t\t\tCon1\n\t\t\tC1\n\toutput\t1\t0\na\tb\t1\t0";
        let t = Tableau::parse(input).unwrap();
        assert_eq!(t.form_count(), 1);
        assert_eq!(t.get_form(0).unwrap().candidate_count(), 1);
    }

    #[test]
    fn test_parse_blank_constraint_names_are_kept() {
        // Columns stay aligned with violations: the blank name keeps its own column.
        let input = "\t\t\t\tB\tC\n\t\t\tx\ty\tz\na\tb\t1\t1\t2\t3";
        let t = Tableau::parse(input).unwrap();
        assert_eq!(t.constraint_count(), 3);
        assert_eq!(t.get_constraint(0).unwrap().full_name(), "");
        assert_eq!(t.get_constraint(2).unwrap().abbrev(), "z");
        let c = t.get_form(0).unwrap().get_candidate(0).unwrap();
        assert_eq!(c.get_violation(2), Some(3));
    }

    #[test]
    fn test_parse_header_trailing_tabs() {
        // Residue drops exactly one trailing tab; the second makes an empty constraint.
        let one = Tableau::parse("\t\t\tA\tB\t\n\t\t\tA\tB\t\nx\ty\t1\t0\t1").unwrap();
        assert_eq!(one.constraint_count(), 2);
        let two = Tableau::parse("\t\t\tA\tB\t\t\n\t\t\tA\tB\t\t\nx\ty\t1\t0\t1").unwrap();
        assert_eq!(two.constraint_count(), 3);
        assert_eq!(two.get_constraint(2).unwrap().full_name(), "");
    }

    #[test]
    fn test_parse_short_rows_add_candidates() {
        // "c" has no frequency or violations.
        let input = "\t\t\tA\n\t\t\tA\nin1\tb\t1\t1\n\tc\nin2\td\t1\t1\n";
        let t = Tableau::parse(input).unwrap();
        assert_eq!(t.form_count(), 2);
        let in1 = t.get_form(0).unwrap();
        assert_eq!(in1.candidate_count(), 2);
        assert_eq!(in1.get_candidate(1).unwrap().form(), "c");
        assert_eq!(in1.get_candidate(1).unwrap().get_violation(0), Some(0));
        let in2 = t.get_form(1).unwrap();
        assert_eq!(in2.input(), "in2");
        assert_eq!(in2.get_candidate(0).unwrap().form(), "d");
    }

    #[test]
    fn test_parse_empty_candidate_is_kept() {
        let t = Tableau::parse("\t\t\tA\n\t\t\tA\nin\t\t1\t1\n").unwrap();
        assert_eq!(t.get_form(0).unwrap().get_candidate(0).unwrap().form(), "");
    }

    #[test]
    fn test_parse_one_cell_row_is_an_error() {
        let err = Tableau::parse("\t\t\tA\n\t\t\tA\nin\tb\t1\t1\nlonely\n").unwrap_err();
        assert_eq!(err.code(), "input_file_program_error");
    }

    #[test]
    fn test_parse_extra_violation_columns_is_an_error() {
        let err = Tableau::parse("\t\t\tA\n\t\t\tA\nin\tb\t1\t1\t0\n").unwrap_err();
        assert_eq!(err, OtError::TooManyViolationColumns { row: 3 });
    }

    #[test]
    fn test_parse_whitespace_lines() {
        // A line of tabs and control characters is blank; a line of spaces is a one-cell data row.
        let blank = "\t\t\tA\n\t\t\tA\n\t\t\r\x0B\nin\tb\t1\t1\n";
        assert_eq!(Tableau::parse(blank).unwrap().form_count(), 1);
        let spaces = "\t\t\tA\n\t\t\tA\n   \nin\tb\t1\t1\n";
        let err = Tableau::parse(spaces).unwrap_err();
        assert_eq!(err.code(), "input_file_program_error");
    }

    #[test]
    fn test_parse_does_not_trim_inputs_names_or_abbreviations() {
        let input = "\t\t\t Max \n\t\t\t M \n in \t out \t1\t1\n";
        let t = Tableau::parse(input).unwrap();
        let c = t.get_constraint(0).unwrap();
        assert_eq!(
            (c.full_name().as_str(), c.abbrev().as_str()),
            (" Max ", " M ")
        );
        let form = t.get_form(0).unwrap();
        assert_eq!(form.input(), " in ");
        // Candidates alone are trimmed (VB6 `Trim(MyChomp)`).
        assert_eq!(form.get_candidate(0).unwrap().form(), "out");
    }

    #[test]
    fn test_parse_second_row_detection_checks_every_cell() {
        // The extra non-integer cell beyond the constraints makes row 2 an abbreviation row
        // in VB6, which then errors out as too many abbreviations.
        let err = Tableau::parse("\t\t\tA\na\tb\t1\t0\tx\nc\td\t1\t0\n").unwrap_err();
        assert_eq!(err.code(), "constraint_name_mismatch");
        // A one-cell second row with an input crashes VB6 (`SecondRow(2)` out of range).
        let err = Tableau::parse("\t\t\tA\nlonely\nc\td\t1\t0\n").unwrap_err();
        assert_eq!(err.code(), "input_file_program_error");
    }

    #[test]
    fn test_parse_cr_line_endings() {
        let cr = Tableau::parse("\t\t\tA\r\t\t\tA\rin\tb\t1\t1\r").unwrap();
        assert_eq!(cr.form_count(), 1);
    }

    #[test]
    fn test_parse_windows_1252_ipa_and_accents() {
        // Windows-1252 bytes: "é" = 0xE9, "ŋ" is not in Windows-1252, so use "ñ" (0xF1) and "œ" (0x9C).
        let bytes = b"\t\t\t*Cod\xE9\r\n\t\t\t*C\r\ni\xF1\t\x9Cut\t1\t1\r\n";
        let text = vb6::text::decode_input_bytes(bytes);
        let t = Tableau::parse(&text).unwrap();
        assert_eq!(t.get_constraint(0).unwrap().full_name(), "*Codé");
        let form = t.get_form(0).unwrap();
        assert_eq!(form.input(), "iñ");
        assert_eq!(form.get_candidate(0).unwrap().form(), "œut");
        // The same file saved as UTF-8 (with BOM) parses identically.
        let utf8 = format!("\u{FEFF}{text}");
        let again = Tableau::parse(&vb6::text::decode_input_bytes(utf8.as_bytes())).unwrap();
        assert_eq!(again.get_form(0).unwrap().input(), "iñ");
    }

    #[test]
    fn test_parse_negative_violations() {
        let input = "\t\t\tCon1\tCon2\n\t\t\tC1\tC2\ninp\tout1\t1\t-2\t3\n\tout2\t0\t1\t-1";
        let tableau = Tableau::parse(input).expect("Should parse negative violations");
        let form = tableau.get_form(0).unwrap();
        let cand0 = form.get_candidate(0).unwrap();
        assert_eq!(cand0.get_violation(0), Some(-2));
        assert_eq!(cand0.get_violation(1), Some(3));
        let cand1 = form.get_candidate(1).unwrap();
        assert_eq!(cand1.get_violation(0), Some(1));
        assert_eq!(cand1.get_violation(1), Some(-1));
    }

    #[test]
    fn test_parse_no_abbreviation_row() {
        // No abbreviation row: row 2 has non-empty input/candidate and integer violations
        let input = "\t\t\tCon1\tCon2\na\tb\t1\t0\t1\n\tc\t0\t1\t0\nd\te\t1\t0\t1";
        let tableau = Tableau::parse(input).expect("Should parse without abbreviation row");
        assert_eq!(tableau.constraint_count(), 2);
        // Abbreviations should be same as full names
        assert_eq!(tableau.get_constraint(0).unwrap().abbrev(), "Con1");
        assert_eq!(tableau.get_constraint(1).unwrap().abbrev(), "Con2");
        // The second row is data, not a header
        assert_eq!(tableau.form_count(), 2);
        let form = tableau.get_form(0).unwrap();
        assert_eq!(form.input(), "a");
        assert_eq!(form.candidate_count(), 2);
        assert_eq!(form.get_candidate(0).unwrap().form(), "b");
        assert_eq!(form.get_candidate(0).unwrap().get_violation(0), Some(0));
        assert_eq!(form.get_candidate(0).unwrap().get_violation(1), Some(1));
        // VB6 takes the first two lines for headers when it counts the inputs.
        let err = Tableau::parse("\t\t\tCon1\na\tb\t1\t0\n\tc\t0\t1").unwrap_err();
        assert_eq!(err, OtError::NoInputForms);
    }

    #[test]
    fn test_parse_with_abbreviation_row() {
        // With abbreviation row: row 2 has empty input cell and non-integer constraint abbrevs
        let input = "\t\t\tCon1\tCon2\n\t\t\tC1\tC2\na\tb\t1\t0\t1";
        let tableau = Tableau::parse(input).expect("Should parse with abbreviation row");
        assert_eq!(tableau.get_constraint(0).unwrap().abbrev(), "C1");
        assert_eq!(tableau.get_constraint(1).unwrap().abbrev(), "C2");
        assert_eq!(tableau.form_count(), 1);
    }
}
