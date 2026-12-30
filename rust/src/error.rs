//! Typed errors for everything reachable from user input.
//!
//! Rule: if user input can reach a failure (including every path where the VB6
//! original crashes or hits `Stop`), return an [`OtError`]. Unreachable invariants
//! (Rust bugs) stay panics; see `panic.rs` for how the JS side recovers from those.
//!
//! Each variant has a stable machine-readable [`OtError::code`] and a human message
//! (`Display`). Across the WASM boundary an `OtError` becomes a JS `Error` with
//! `name === "OtError"`, `code`, and `message` properties.

use std::fmt;
use wasm_bindgen::JsValue;

/// JS `Error.name` of every exported [`OtError`].
pub const JS_ERROR_NAME: &str = "OtError";

/// An error caused by user input or options (never by a Rust bug).
#[derive(Debug, Clone, PartialEq)]
pub enum OtError {
    // ── Tableau parsing ──
    /// Fewer than two lines in the tableau file.
    TableauTooShort,
    /// The first row names no constraints.
    NoConstraints,
    /// Row 2 has more abbreviations than row 1 has full names (`Main.frm:221`; VB6 shows a
    /// MsgBox and abandons the file). Fewer abbreviations are filled in from the names.
    ConstraintNameMismatch {
        full_names: usize,
        abbreviations: usize,
    },
    /// A data row has more violation columns than there are constraints (`Main.frm:266`; VB6
    /// MsgBox, then the file is abandoned). `row` counts non-blank lines, headers included.
    TooManyViolationColumns { row: usize },
    /// VB6 hits a runtime error inside `DigestTabDelimitedTextFile` (caught as "Program error ...
    /// #43922", then `End`): the second line has an input cell but no candidate cell
    /// (`SecondRow(2)` out of range, `Main.frm:4384`), or the abbreviation row is a single cell
    /// (negative `mAbbrev` index, `Main.frm:4174`).
    InputFileProgramError { row: usize },
    /// The file contains no input forms.
    NoInputForms,

    // ── A priori rankings ──
    /// The a priori table contains a cycle (VB6 `End`s the program; every other a priori
    /// problem is a warning, see `apriori::parse_apriori`).
    AprioriCircular,
    /// RCD: the a priori rankings file can't be used (`RecursiveConstraintDemotion.bas:77`).
    /// `reason` is VB6's message about the file, empty if it gave none.
    AprioriRejected { reason: String },

    // ── Learning schedules ──
    /// A schedule row has fewer than five columns.
    ScheduleBadColumnCount {
        line: usize,
        expected: usize,
        columns: &'static str,
        found: usize,
    },
    /// A schedule cell is not a number.
    ScheduleInvalidValue {
        line: usize,
        field: String,
        value: String,
    },
    /// A custom schedule has no data rows.
    ScheduleEmpty,

    // ── Bad arguments from the caller ──
    /// An argument is malformed (unknown algorithm name, wrong vector length, ...).
    InvalidArgument { message: String },

    // ── VB6 crash paths ──
    /// GLA "exact proportions" with whole-number frequencies: VB6 writes to an
    /// unopened `DebugFile` (`boersma.frm:2555`, runtime error 52).
    GlaExactProportions,
    /// GLA: the file of initial values is missing; VB6 shows a MsgBox and abandons the run
    /// (`boersma.frm:1505`, `:1515`).
    GlaInitialRankingsMissing { file: String },
    /// GLA: the initial-values file has fewer lines than constraints; `Line Input` past the end
    /// of the file is runtime error 62 (`boersma.frm:1523`, `:1531`).
    GlaInitialRankingsTruncated { file: String },
    /// Online MaxEnt with a Gaussian prior: sigma is 0, so `/ (mSigma ^ 2)` is a division by
    /// zero, runtime error 11 (`boersma.frm:2742`, `:2752`).
    GlaPriorSigmaZero { constraint: String },
    /// Online MaxEnt: the normalizer Z of a form's candidates is 0 (`Single` underflow of
    /// every `Exp(-harmony)`), so VB6 hits `If Z = 0 Then Stop` (`boersma.frm:2667`).
    GlaMaxEntZeroNormalizer { input: String },
    /// Online MaxEnt: accumulated `Single` probabilities never reach the random draw, so VB6
    /// falls out of the sampling loop to `Stop` (`boersma.frm:2688`).
    GlaMaxEntSamplingFellThrough { input: String },
    /// Online MaxEnt: `Exp(-harmony)` exceeds the range of a `Single` (negative weights allowed),
    /// VB6 runtime error 6 (`boersma.frm:2658`, `:3505`).
    GlaMaxEntExpOverflow { input: String },
    /// Stochastic OT with zero test trials: `GLATestGrammar` divides `0 / 0` when turning
    /// generated counts into proportions, VB6 runtime error 11 (`boersma.frm:3188`).
    GlaNoTestTrials,
    /// MaxEnt: a constraint's expected violations are zero, so VB6 hits `Stop`
    /// (`MyMaxEnt.frm:1134`).
    MaxEntZeroExpectedViolations { constraint: String },
    /// MaxEnt: no candidate has a positive frequency; VB6 shows a MsgBox and ends the
    /// program (`CalculateObservedProportions`).
    MaxEntNoData,
    /// MaxEnt: `Log(0)` in `LogProbabilityOfData` for an attested candidate predicted at
    /// exactly 0 (VB6 runtime error 5).
    MaxEntLogOfZero { input: String, candidate: String },
    /// MaxEnt: the observed and expected violations of a constraint differ in sign (negative
    /// violations or frequencies), so the update takes `Log` of a negative number (VB6 error 5).
    MaxEntLogOfNegative { constraint: String },
    /// MaxEnt: a probability denominator (`Z` / the score sum) is exactly 0 (VB6 error 11).
    MaxEntDivisionByZero { input: String },
    /// MaxEnt: `Exp` or a `Single` assignment overflows outside `SafeExp` (VB6 error 6).
    MaxEntOverflow { input: String },
    /// MaxEnt: the Gaussian-prior Newton loop passes 100000 iterations, where VB6 hits
    /// `Stop` (`MyMaxEnt.frm:1299`).
    MaxEntNewtonDidNotConverge { constraint: String },

    // ── NHG ──
    /// Exponential NHG with an upper plasticity of 0.5 or more: VB6 shows a MsgBox and
    /// abandons the run (`NoisyHarmonicGrammar.frm:1150`).
    NhgExponentialPlasticityTooHigh { plasticity: f64 },
    /// Initial weights are to come from a file (customized or previous run) but no text was
    /// given: VB6 shows a MsgBox and abandons the run (`NoisyHarmonicGrammar.frm:1417-1436`).
    NhgInitialWeightsMissing { source: &'static str },
    /// The initial-weights file has fewer lines than there are constraints: `Line Input`
    /// past the end of the file (VB6 runtime error 62, `NoisyHarmonicGrammar.frm:1441`).
    NhgInitialWeightsTooShort { lines: usize, constraints: usize },
    /// A priori rankings in effect with at least one learning trial: VB6 reaches a `Stop`
    /// ("not implemented", `NoisyHarmonicGrammar.frm:2018`, `:2226`) on the first trial.
    NhgAprioriNotImplemented,

    // ── Classical diagnostics ──
    /// Diagnostics for a failed ranking: six or more minimal pairs support the same ranking in
    /// the second direction of a contradiction, overflowing the 5-slot evidence array in
    /// `LookForMinimalPairs` (`Main.frm:6620`, subscript out of range).
    MinimalPairsOverflow {
        higher: String,
        lower: String,
        count: usize,
    },

    // ── Output encoding ──
    /// A character of Windows-1252 output has no Windows-1252 byte. Not user error: every
    /// character Rust writes is in Windows-1252, so the character came from text in a different
    /// encoding (e.g. a UTF-8 a priori file used with a Windows-1252 tableau).
    UnencodableCharacter { character: char },
}

impl OtError {
    /// Stable machine-readable identifier (snake_case). Never change an existing value.
    pub fn code(&self) -> &'static str {
        match self {
            OtError::TableauTooShort => "tableau_too_short",
            OtError::NoConstraints => "no_constraints",
            OtError::ConstraintNameMismatch { .. } => "constraint_name_mismatch",
            OtError::TooManyViolationColumns { .. } => "too_many_violation_columns",
            OtError::InputFileProgramError { .. } => "input_file_program_error",
            OtError::NoInputForms => "no_input_forms",
            OtError::AprioriCircular => "apriori_circular",
            OtError::AprioriRejected { .. } => "apriori_rejected",
            OtError::ScheduleBadColumnCount { .. } => "schedule_bad_column_count",
            OtError::ScheduleInvalidValue { .. } => "schedule_invalid_value",
            OtError::ScheduleEmpty => "schedule_empty",
            OtError::InvalidArgument { .. } => "invalid_argument",
            OtError::GlaExactProportions => "gla_exact_proportions",
            OtError::GlaInitialRankingsMissing { .. } => "gla_initial_rankings_missing",
            OtError::GlaInitialRankingsTruncated { .. } => "gla_initial_rankings_truncated",
            OtError::GlaPriorSigmaZero { .. } => "gla_prior_sigma_zero",
            OtError::GlaMaxEntZeroNormalizer { .. } => "gla_maxent_zero_normalizer",
            OtError::GlaMaxEntSamplingFellThrough { .. } => "gla_maxent_sampling_fell_through",
            OtError::GlaMaxEntExpOverflow { .. } => "gla_maxent_exp_overflow",
            OtError::GlaNoTestTrials => "gla_no_test_trials",
            OtError::MaxEntZeroExpectedViolations { .. } => "maxent_zero_expected_violations",
            OtError::MaxEntNoData => "maxent_no_data",
            OtError::MaxEntLogOfZero { .. } => "maxent_log_of_zero",
            OtError::MaxEntLogOfNegative { .. } => "maxent_log_of_negative",
            OtError::MaxEntDivisionByZero { .. } => "maxent_division_by_zero",
            OtError::MaxEntOverflow { .. } => "maxent_overflow",
            OtError::MaxEntNewtonDidNotConverge { .. } => "maxent_newton_did_not_converge",
            OtError::NhgExponentialPlasticityTooHigh { .. } => {
                "nhg_exponential_plasticity_too_high"
            }
            OtError::NhgInitialWeightsMissing { .. } => "nhg_initial_weights_missing",
            OtError::NhgInitialWeightsTooShort { .. } => "nhg_initial_weights_too_short",
            OtError::NhgAprioriNotImplemented => "nhg_apriori_not_implemented",
            OtError::MinimalPairsOverflow { .. } => "minimal_pairs_overflow",
            OtError::UnencodableCharacter { .. } => "unencodable_character",
        }
    }

    /// Shorthand for [`OtError::InvalidArgument`].
    pub fn invalid_argument(message: impl Into<String>) -> Self {
        OtError::InvalidArgument {
            message: message.into(),
        }
    }
}

impl fmt::Display for OtError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            OtError::TableauTooShort => write!(
                f,
                "Tableau must have at least 2 lines (constraint names and one data row)"
            ),
            OtError::NoConstraints => write!(f, "No constraints found in tableau"),
            OtError::ConstraintNameMismatch {
                full_names,
                abbreviations,
            } => write!(
                f,
                "The abbreviation row has {abbreviations} abbreviations but there are only {full_names} full constraint names"
            ),
            OtError::TooManyViolationColumns { row } => write!(
                f,
                "In row #{row} of your input file, you have more columns of constraint violations than you have actual constraints"
            ),
            OtError::InputFileProgramError { row } => write!(
                f,
                "Program error while reading row #{row} of the input file (VB6 error #43922)"
            ),
            OtError::NoInputForms => write!(f, "No valid input forms found in tableau"),
            OtError::AprioriRejected { reason } => write!(
                f,
                "RCD can't run with this a priori rankings file (the original OTSoft stops with \
                 program error #72078). {reason}"
            ),
            OtError::AprioriCircular => write!(
                f,
                "A priori rankings contain a circular dominance chain (A >> B >> ... >> A)"
            ),
            OtError::ScheduleBadColumnCount {
                line,
                expected,
                columns,
                found,
            } => write!(
                f,
                "Learning schedule line {line}: expected {expected} columns ({columns}), got {found}"
            ),
            OtError::ScheduleInvalidValue { line, field, value } => {
                write!(
                    f,
                    "Learning schedule line {line}: invalid {field} '{value}'"
                )
            }
            OtError::ScheduleEmpty => write!(
                f,
                "Custom learning schedule: no stages found (file must have a header row followed by data rows)"
            ),
            OtError::InvalidArgument { message } => write!(f, "{message}"),
            OtError::GlaExactProportions => write!(
                f,
                "Presenting data in exact proportions is not available: the original OTSoft crashes \
                 here (it writes to a debug file that was never opened). Turn off \"exact proportions\"."
            ),
            OtError::GlaInitialRankingsMissing { file } => write!(
                f,
                "Sorry, I can't find the file containing your initial rankings. It is supposed to be named {file}."
            ),
            OtError::GlaInitialRankingsTruncated { file } => write!(
                f,
                "The initial rankings file {file} has fewer lines than there are constraints, which stops the original OTSoft."
            ),
            OtError::GlaPriorSigmaZero { constraint } => write!(
                f,
                "Online MaxEnt cannot continue: the Gaussian prior has sigma = 0 for constraint {constraint} (division by zero in the original OTSoft). Give each constraint a nonzero Sigma in the initial values file."
            ),
            OtError::GlaMaxEntZeroNormalizer { input } => write!(
                f,
                "Online MaxEnt cannot continue: every candidate of /{input}/ has a harmony so high that its \
                 probability underflows to zero, which stops the original OTSoft."
            ),
            OtError::GlaMaxEntSamplingFellThrough { input } => write!(
                f,
                "Online MaxEnt cannot continue: sampling a candidate of /{input}/ ran past the last candidate \
                 (rounding in the original OTSoft's single-precision probabilities), which stops it."
            ),
            OtError::GlaMaxEntExpOverflow { input } => write!(
                f,
                "Online MaxEnt cannot continue: the harmony of a candidate of /{input}/ is so negative that its \
                 exponential overflows the original OTSoft's single-precision numbers, which stops it."
            ),
            OtError::GlaNoTestTrials => write!(
                f,
                "The number of test trials must be at least 1: the original OTSoft divides by zero when it \
                 tabulates the results of zero test trials."
            ),
            OtError::MaxEntZeroExpectedViolations { constraint } => write!(
                f,
                "MaxEnt cannot run: constraint '{constraint}' has zero expected violations \
                 (no candidate of any attested input violates it), which stops the original OTSoft."
            ),
            OtError::MaxEntNoData => write!(
                f,
                "MaxEnt cannot run: the total frequency of the forms in the data is zero, \
                 which makes learning impossible."
            ),
            OtError::MaxEntLogOfZero { input, candidate } => write!(
                f,
                "MaxEnt: the grammar predicts probability 0 for the attested candidate {candidate} \
                 of input {input}, so its log probability is undefined (the original OTSoft crashes here)."
            ),
            OtError::MaxEntLogOfNegative { constraint } => write!(
                f,
                "MaxEnt: the observed and predicted violations of {constraint} have opposite signs, \
                 so its weight can't be updated (the original OTSoft crashes here). Check the input \
                 file for negative frequencies or violations."
            ),
            OtError::MaxEntDivisionByZero { input } => write!(
                f,
                "MaxEnt: every candidate of input {input} has harmony so high that its probabilities \
                 underflow to zero (the original OTSoft crashes with a division by zero)."
            ),
            OtError::MaxEntOverflow { input } => write!(
                f,
                "MaxEnt: exponentiating the harmonies of input {input} overflows \
                 (the original OTSoft crashes here). Try a higher minimum weight."
            ),
            OtError::MaxEntNewtonDidNotConverge { constraint } => write!(
                f,
                "MaxEnt: the Gaussian-prior update for constraint {constraint} did not converge \
                 after 100000 iterations (the original OTSoft stops here)."
            ),
            OtError::NhgExponentialPlasticityTooHigh { plasticity } => write!(
                f,
                "Exponential Noisy Harmonic Grammar may give aberrant results with an upper plasticity \
                 as high as {plasticity}; enter a value below 0.5 (the original OTSoft refuses to run, \
                 suggesting 0.1 or lower)."
            ),
            OtError::NhgInitialWeightsMissing { source } => write!(
                f,
                "No initial weights were supplied: the {source} option needs one line per constraint \
                 (abbreviation, tab, weight)."
            ),
            OtError::NhgInitialWeightsTooShort { lines, constraints } => write!(
                f,
                "The initial weights have {lines} line(s) but there are {constraints} constraints \
                 (the original OTSoft crashes reading past the end of the file)."
            ),
            OtError::NhgAprioriNotImplemented => write!(
                f,
                "A priori rankings cannot be used with learning in Noisy Harmonic Grammar: the \
                 original OTSoft has not implemented this and stops at the first learning trial. \
                 Turn off a priori rankings, or set the number of cycles to 0."
            ),
            OtError::MinimalPairsOverflow {
                higher,
                lower,
                count,
            } => write!(
                f,
                "{count} minimal pairs show that {higher} must dominate {lower}, which is more than the \
                 diagnostics can list (the original OTSoft crashes when there are more than 5)."
            ),
            OtError::UnencodableCharacter { character } => write!(
                f,
                "The output contains the character '{character}' (U+{:04X}), which cannot be saved \
                 in Windows-1252, the encoding of the input file. Save the input files as UTF-8 instead.",
                u32::from(*character)
            ),
        }
    }
}

impl std::error::Error for OtError {}

/// Build the JS `Error` (`name`, `message`, `code`) for an [`OtError`].
impl From<OtError> for JsValue {
    fn from(err: OtError) -> JsValue {
        let js_error = js_sys::Error::new(&err.to_string());
        js_error.set_name(JS_ERROR_NAME);
        // Setting a plain property on a fresh Error cannot fail.
        let _ = js_sys::Reflect::set(&js_error, &"code".into(), &err.code().into());
        js_error.into()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn codes_are_stable_and_display_is_nonempty() {
        let err = OtError::ScheduleEmpty;
        assert_eq!(err.code(), "schedule_empty");
        assert!(!err.to_string().is_empty());
        assert_eq!(OtError::invalid_argument("x").code(), "invalid_argument");
    }
}
