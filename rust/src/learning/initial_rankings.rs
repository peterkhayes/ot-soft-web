//! Initial ranking values / weights for the GLA (VB6 `InitialRankingValues`,
//! `boersma.frm:1458`), including the per-constraint Gaussian-prior parameters
//! (mu, sigma) that VB6 reads from the same `ModelParameters.txt` file.

use crate::error::OtError;
use crate::options::InitialRankings;
use crate::vb6::num::{to_single, val};

/// VB6 file name of the fully customized initial values.
pub const MODEL_PARAMETERS_FILE: &str = "ModelParameters.txt";
/// VB6 file name of the previous run's final values.
pub const MOST_RECENT_VALUES_FILE: &str = "MostRecentRankingValues.txt";
/// Boersma's classical starting value (`boersma.frm:1480`).
const SOT_START_VALUE: f64 = 100.0;
/// MaxEnt weights start at zero (`boersma.frm:1476`).
const MAXENT_START_VALUE: f64 = 0.0;

/// Everything `InitialRankingValues` consults.
pub struct InitialRankingSpec<'a> {
    pub choice: InitialRankings,
    /// `gCustomRankMark` / `gCustomRankFaith` (VB6 `Single`).
    pub custom_mark: f64,
    pub custom_faith: f64,
    /// Contents of `ModelParameters.txt` (FullyCustomized) or
    /// `MostRecentRankingValues.txt` (ValuesFromPreviousRun); empty = file not found.
    pub file_text: &'a str,
    /// Per constraint: true if faithfulness (`mFaithfulness`).
    pub is_faith: &'a [bool],
    pub maxent_mode: bool,
    /// `mnuGaussianPrior.Checked`: forces FullyCustomized (`boersma.frm:1176-1179`).
    pub gaussian_prior: bool,
}

/// Starting values plus the per-constraint prior parameters (`mMu`, `mSigma`; zero unless
/// read from a file).
#[derive(Debug, Clone, PartialEq)]
pub struct InitialValues {
    pub values: Vec<f64>,
    pub mu: Vec<f64>,
    pub sigma: Vec<f64>,
}

/// The choice actually in force: the Gaussian prior overrides the menu (`boersma.frm:1178`).
pub fn effective_choice(choice: InitialRankings, gaussian_prior: bool) -> InitialRankings {
    if gaussian_prior {
        InitialRankings::FullyCustomized
    } else {
        choice
    }
}

/// Transcribes `InitialRankingValues` (`boersma.frm:1458-1560`).
pub fn initial_values(spec: &InitialRankingSpec) -> Result<InitialValues, OtError> {
    let nc = spec.is_faith.len();
    let zeros = vec![0.0; nc];
    let uniform = |v: f64| InitialValues {
        values: vec![v; nc],
        mu: zeros.clone(),
        sigma: zeros.clone(),
    };
    match effective_choice(spec.choice, spec.gaussian_prior) {
        InitialRankings::AllSame => Ok(uniform(if spec.maxent_mode {
            MAXENT_START_VALUE
        } else {
            SOT_START_VALUE
        })),
        InitialRankings::MarkednessFaithfulness => {
            let values = spec
                .is_faith
                .iter()
                .map(|&faith| {
                    to_single(if faith {
                        spec.custom_faith
                    } else {
                        spec.custom_mark
                    })
                })
                .collect();
            Ok(InitialValues {
                values,
                mu: zeros.clone(),
                sigma: zeros,
            })
        }
        choice @ (InitialRankings::FullyCustomized | InitialRankings::ValuesFromPreviousRun) => {
            let file = if choice == InitialRankings::FullyCustomized {
                MODEL_PARAMETERS_FILE
            } else {
                MOST_RECENT_VALUES_FILE
            };
            // `Dir(...) <> ""` guard: a missing file is a MsgBox, then the run is abandoned.
            if spec.file_text.is_empty() {
                return Err(OtError::GlaInitialRankingsMissing {
                    file: file.to_string(),
                });
            }
            parse_initial_rankings_file(spec.file_text, nc, file)
        }
    }
}

/// The file VB6 creates when the user asks to edit fully customized values
/// (`MakeFileForFullyCustomizedModelParameters`, `boersma.frm:743-790`): a header, then each
/// constraint's abbreviation with the default starting value (MaxEnt also gets Mu/Sigma columns,
/// left blank for the user to fill in).
pub fn model_parameters_template(abbrevs: &[String], maxent_mode: bool) -> String {
    let header = if maxent_mode {
        "Constraint\tInitial value\tMu\tSigma"
    } else {
        "Constraint\tInitial value"
    };
    let start = if maxent_mode { "0" } else { "100" };
    let rows: String = abbrevs.iter().map(|a| format!("{a}\t{start}\n")).collect();
    format!("{header}\n{rows}")
}

/// VB6 `Line Input`: lines end at CR, LF or CRLF; a final unterminated line counts.
fn line_input_lines(text: &str) -> Vec<&str> {
    let mut lines = Vec::new();
    let mut rest = text;
    while !rest.is_empty() {
        let end = rest.find(['\r', '\n']).unwrap_or(rest.len());
        lines.push(&rest[..end]);
        let terminator = if rest[end..].starts_with("\r\n") {
            2
        } else {
            rest[end..].len().min(1)
        };
        rest = &rest[end + terminator..];
    }
    lines
}

/// `s.Chomp` / `s.Residue` (`s.bas:18-37`): the first tab-delimited field and the rest.
fn chomp_and_residue(line: &str) -> (&str, &str) {
    match line.split_once('\t') {
        Some((head, tail)) => (head, tail),
        None => (line, ""),
    }
}

/// `Val(Trim(s.Chomp(MyLine)))` after `MyLine = s.Residue(MyLine)`, advancing `line`.
fn next_number(line: &mut &str) -> f64 {
    let (_, residue) = chomp_and_residue(line);
    let (field, _) = chomp_and_residue(residue);
    // Advance past one field, as `MyLine = s.Residue(MyLine)` does on the next call.
    *line = residue;
    val(field.trim_matches(' '))
}

/// Parse `ModelParameters.txt` / `MostRecentRankingValues.txt` (`boersma.frm:1521-1545`):
/// an optional header (first line starting with "constraint", any case), then one line per
/// constraint: name, initial value, mu, sigma (missing columns read as 0).
fn parse_initial_rankings_file(
    text: &str,
    nc: usize,
    file: &str,
) -> Result<InitialValues, OtError> {
    let truncated = || OtError::GlaInitialRankingsTruncated {
        file: file.to_string(),
    };
    let mut lines = line_input_lines(text).into_iter();
    // `Line Input` for the header probe; at end of file this is runtime error 62.
    let first = lines.next().ok_or_else(truncated)?;
    let has_header = first
        .trim_matches(' ')
        .chars()
        .take(10)
        .collect::<String>()
        .to_lowercase()
        == "constraint";
    let mut pending = if has_header { None } else { Some(first) };
    let mut out = InitialValues {
        values: Vec::new(),
        mu: Vec::new(),
        sigma: Vec::new(),
    };
    for _ in 0..nc {
        let mut line = match pending.take() {
            Some(line) => line,
            None => lines.next().ok_or_else(truncated)?,
        };
        // Each read is preceded by `MyLine = s.Residue(MyLine)`: the name, then each field.
        let value = next_number(&mut line);
        let mu = next_number(&mut line);
        let sigma = next_number(&mut line);
        out.values.push(value);
        out.mu.push(mu);
        out.sigma.push(sigma);
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn spec<'a>(
        choice: InitialRankings,
        file_text: &'a str,
        is_faith: &'a [bool],
    ) -> InitialRankingSpec<'a> {
        InitialRankingSpec {
            choice,
            custom_mark: 80.0,
            custom_faith: 20.0,
            file_text,
            is_faith,
            maxent_mode: false,
            gaussian_prior: false,
        }
    }

    #[test]
    fn all_same_depends_on_framework() {
        let faith = [false, true];
        assert_eq!(
            initial_values(&spec(InitialRankings::AllSame, "", &faith))
                .unwrap()
                .values,
            [100.0, 100.0]
        );
        let maxent = InitialRankingSpec {
            maxent_mode: true,
            ..spec(InitialRankings::AllSame, "", &faith)
        };
        assert_eq!(initial_values(&maxent).unwrap().values, [0.0, 0.0]);
    }

    #[test]
    fn separate_markedness_and_faithfulness_values() {
        let faith = [false, true];
        let v = initial_values(&spec(InitialRankings::MarkednessFaithfulness, "", &faith)).unwrap();
        assert_eq!(v.values, [80.0, 20.0]);
    }

    #[test]
    fn file_with_header_reads_value_mu_sigma() {
        let faith = [false, false];
        let text = "Constraint\tInitial value\tMu\tSigma\r\nA\t90\t1\t2\r\nB\t 70 \t\t3\r\n";
        let v = initial_values(&spec(InitialRankings::FullyCustomized, text, &faith)).unwrap();
        assert_eq!(
            (v.values, v.mu, v.sigma),
            (vec![90.0, 70.0], vec![1.0, 0.0], vec![2.0, 3.0])
        );
    }

    #[test]
    fn headerless_file_uses_first_line_as_data() {
        let faith = [false, false];
        let v = initial_values(&spec(
            InitialRankings::ValuesFromPreviousRun,
            "A\t55.5\nB\t44",
            &faith,
        ))
        .unwrap();
        assert_eq!(v.values, [55.5, 44.0]);
        assert_eq!(v.sigma, [0.0, 0.0]);
    }

    #[test]
    fn prior_forces_the_customized_file() {
        let faith = [false];
        let s = InitialRankingSpec {
            gaussian_prior: true,
            ..spec(InitialRankings::AllSame, "", &faith)
        };
        assert_eq!(
            initial_values(&s).unwrap_err().code(),
            "gla_initial_rankings_missing"
        );
    }

    #[test]
    fn short_file_is_a_vb6_crash() {
        let faith = [false, false];
        let err = initial_values(&spec(
            InitialRankings::FullyCustomized,
            "Constraint\nA\t1\n",
            &faith,
        ))
        .unwrap_err();
        assert_eq!(err.code(), "gla_initial_rankings_truncated");
    }
}
