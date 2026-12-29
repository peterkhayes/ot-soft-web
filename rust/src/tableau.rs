//! OT Tableau data structures and parsing
//!
//! This module contains the core data structures for representing Optimality Theory
//! tableaux, including constraints, candidates, input forms, and the tableau itself.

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

    /// Detect whether this constraint is a Faithfulness constraint.
    /// Reproduces VB6 logic from Main.frm:FaithfulnessConstraint.
    pub fn is_faithfulness(&self) -> bool {
        let lower = self.full_name.to_lowercase();
        let lower3 = if lower.len() >= 3 { &lower[..3] } else { &lower };
        match lower3 {
            "ide" | "fai" | "id(" | "max" | "dep" | "map" | "*ma" => return true,
            _ => {}
        }
        // Case-sensitive check for "F:" prefix
        if self.full_name.starts_with("F:") {
            return true;
        }
        false
    }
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

/// Check if a string is a valid integer (possibly negative), matching VB6's `IsAnInteger`.
fn is_an_integer(s: &str) -> bool {
    let s = s.trim();
    if s.is_empty() {
        return false;
    }
    let digits = s.strip_prefix('-').unwrap_or(s);
    !digits.is_empty() && digits.chars().all(|c| c.is_ascii_digit())
}

/// Detect whether the second row of a tableau is data (violations) rather than abbreviations.
///
/// Reproduces VB6's `SecondRowIsViolations`: returns true if the first two cells are non-empty
/// and cells 4+ (constraint columns) are all integers or empty.
fn second_row_is_violations(cells: &[&str], num_constraints: usize) -> bool {
    // VB6 checks: cell 1 (input) and cell 2 (candidate) must be non-empty
    if cells.len() < 2 || cells[0].trim().is_empty() || cells[1].trim().is_empty() {
        return false;
    }
    // Cells 4+ (0-indexed: 3+) must all be integers or empty
    for i in 3..3 + num_constraints {
        if i < cells.len() {
            let val = cells[i].trim();
            if !val.is_empty() && !is_an_integer(val) {
                return false;
            }
        }
    }
    true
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
    /// Parse a tableau from tab-delimited text.
    ///
    /// Row 1 is always constraint full names. Row 2 is auto-detected: if it looks
    /// like data (non-empty input/candidate cells, integer violation columns), it is
    /// treated as the first data row; otherwise it is treated as constraint abbreviations.
    pub fn parse(text: &str) -> Result<Tableau, String> {
        let lines: Vec<&str> = text.lines().collect();

        if lines.len() < 2 {
            return Err("Tableau must have at least 2 lines (constraint names and one data row)".to_string());
        }

        // Parse constraint names (line 1)
        // Skip first 3 columns (Input, Output, Frequency headers - which are blank)
        let full_names: Vec<&str> = lines[0]
            .split('\t')
            .skip(3)
            .filter(|s| !s.trim().is_empty())
            .collect();

        if full_names.is_empty() {
            return Err("No constraints found in tableau".to_string());
        }

        // Auto-detect whether row 2 is abbreviations or data.
        // VB6 logic (SecondRowIsViolations): if the first two cells are non-empty
        // and cells 4+ are all integers or empty, then row 2 is data, not abbreviations.
        let second_row_cells: Vec<&str> = lines[1].split('\t').collect();
        let second_row_is_data = second_row_is_violations(&second_row_cells, full_names.len());

        let (constraints, data_start) = if second_row_is_data {
            // No abbreviation row — use full names as abbreviations
            let constraints: Vec<Constraint> = full_names
                .iter()
                .map(|full| Constraint {
                    full_name: full.trim().to_string(),
                    abbrev: full.trim().to_string(),
                })
                .collect();
            (constraints, 1) // Data starts at line 2 (index 1)
        } else {
            // Row 2 is abbreviations
            let abbrevs: Vec<&str> = lines[1]
                .split('\t')
                .skip(3)
                .filter(|s| !s.trim().is_empty())
                .collect();

            if full_names.len() != abbrevs.len() {
                return Err(format!(
                    "Mismatch between full names ({}) and abbreviations ({})",
                    full_names.len(),
                    abbrevs.len()
                ));
            }

            let constraints: Vec<Constraint> = full_names
                .iter()
                .zip(abbrevs.iter())
                .map(|(full, abbr)| Constraint {
                    full_name: full.trim().to_string(),
                    abbrev: abbr.trim().to_string(),
                })
                .collect();
            (constraints, 2) // Data starts at line 3 (index 2)
        };

        // Parse data rows
        let mut forms: Vec<InputForm> = Vec::new();
        let mut current_input: Option<String> = None;
        let mut current_candidates: Vec<Candidate> = Vec::new();

        for line in lines.iter().skip(data_start) {
            // Skip completely empty lines
            if line.trim().is_empty() {
                continue;
            }

            let parts: Vec<&str> = line.split('\t').collect();

            // Need at least 3 parts (input, output, frequency)
            if parts.len() < 3 {
                continue;
            }

            let input_cell = parts[0].trim();
            let output_cell = parts[1].trim();
            let frequency_cell = parts[2].trim();

            // Skip rows where output is empty (invalid row)
            if output_cell.is_empty() {
                continue;
            }

            // Parse frequency
            let frequency = crate::vb6::num::parse_frequency(frequency_cell);

            // If there's an input form, start a new input group
            if !input_cell.is_empty() {
                // Save previous input if exists
                if let Some(input) = current_input.take() {
                    if !current_candidates.is_empty() {
                        forms.push(InputForm {
                            input,
                            candidates: current_candidates.clone(),
                        });
                        current_candidates.clear();
                    }
                }
                current_input = Some(input_cell.to_string());
            }

            // Ensure we have a current input (could be from previous row)
            if current_input.is_none() {
                return Err(format!("Found output '{}' without an input form", output_cell));
            }

            // Parse violations (columns 4 onwards)
            let mut violations: Vec<i32> = Vec::new();
            for i in 0..constraints.len() {
                let col_index = 3 + i;
                if col_index < parts.len() {
                    let viol_str = parts[col_index].trim();
                    violations.push(crate::vb6::num::parse_violation(viol_str));
                } else {
                    violations.push(0);
                }
            }

            current_candidates.push(Candidate {
                form: output_cell.to_string(),
                frequency,
                violations,
            });
        }

        // Don't forget the last input form
        if let Some(input) = current_input {
            if !current_candidates.is_empty() {
                forms.push(InputForm {
                    input,
                    candidates: current_candidates,
                });
            }
        }

        if forms.is_empty() {
            return Err("No valid input forms found in tableau".to_string());
        }

        Ok(Tableau { constraints, forms })
    }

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

    /// Get a summary string of the tableau
    pub fn summary(&self) -> String {
        format!(
            "Tableau with {} constraints and {} input forms",
            self.constraints.len(),
            self.forms.len()
        )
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
        assert!(result.unwrap_err().contains("at least 2 lines"));
    }

    #[test]
    fn test_parse_no_constraints() {
        let input = "\t\t\t\n\t\t\t\na\tb\t1";
        let result = Tableau::parse(input);
        assert!(result.is_err());
        assert!(result.unwrap_err().contains("No constraints found"));
    }

    #[test]
    fn test_parse_mismatched_headers() {
        let input = "\t\t\tCon1\tCon2\n\t\t\tC1\na\tb\t1\t0\t0";
        let result = Tableau::parse(input);
        assert!(result.is_err());
        assert!(result.unwrap_err().contains("Mismatch"));
    }

    #[test]
    fn test_parse_output_without_input() {
        let input = "\t\t\tCon1\n\t\t\tC1\n\toutput\t1\t0";
        let result = Tableau::parse(input);
        assert!(result.is_err());
        assert!(result.unwrap_err().contains("without an input"));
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
        let input = "\t\t\tCon1\tCon2\na\tb\t1\t0\t1\n\tc\t0\t1\t0";
        let tableau = Tableau::parse(input).expect("Should parse without abbreviation row");
        assert_eq!(tableau.constraint_count(), 2);
        // Abbreviations should be same as full names
        assert_eq!(tableau.get_constraint(0).unwrap().abbrev(), "Con1");
        assert_eq!(tableau.get_constraint(1).unwrap().abbrev(), "Con2");
        // Should have parsed 1 form with 2 candidates
        assert_eq!(tableau.form_count(), 1);
        let form = tableau.get_form(0).unwrap();
        assert_eq!(form.input(), "a");
        assert_eq!(form.candidate_count(), 2);
        assert_eq!(form.get_candidate(0).unwrap().form(), "b");
        assert_eq!(form.get_candidate(0).unwrap().get_violation(0), Some(0));
        assert_eq!(form.get_candidate(0).unwrap().get_violation(1), Some(1));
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
