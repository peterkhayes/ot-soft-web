//! Maximum Entropy (Batch) algorithm
//!
//! Implements the Generalized Iterative Scaling (GIS) optimizer for MaxEnt
//! grammars, following Goodman (2002) as implemented in OTSoft's MyMaxEnt.frm.
//!
//! All candidates (winners and losers alike) participate in the softmax.
//! The algorithm iteratively adjusts constraint weights so that the expected
//! violation counts match the observed counts.
//!
//! # Single-precision emulation
//!
//! VB6 declares nearly everything here as `Single` (weights, frequencies, observed and
//! expected violations, Z, probabilities, `Delta`). Values are therefore stored as `f32`;
//! each expression is evaluated in `f64` (VB6 promotes `Single * Long` and `Exp`/`Log`
//! to `Double`) and rounded to `f32` at every assignment, keeping VB6's loop order.
//! Only `eHarmony` is a `Double`.
//!
//! ## Where VB6 rounds
//!
//! VB6 types an arithmetic result from its operands: `Single op Single` is `Single`
//! (`/` too), `Single op Long` and anything with a `Double` operand is `Double`, and
//! `Exp`/`Log` take and return `Double`. Natively compiled VB6 keeps intermediate results
//! on the x87 FPU stack and rounds only at the store: the 1/100/1000-iteration goldens
//! (Tiny, Ilokano, Anttila, with both history files at seven digits) match only when every
//! expression is evaluated unrounded in `f64` and rounded once at the assignment. Rounding
//! the inner `Total * Pred` or `Observed / Expected` to `Single` breaks them. Site by site
//! (VB6 operand types in parentheses):
//!
//! - `Harmony = Harmony + W * Viol` (S + S*L): the product is `Double` either way, so the
//!   only rounding is the store. Exact.
//! - `MyScoreSum`/`Z = Z + eHarmony` (S + D): `Double` sum, rounded at the store. Exact.
//! - `Pred = eHarmony / MyScoreSum` (D / S), `Log(eHarmony / Z)`: `Double`. Exact.
//! - `Total * Pred * Viol` (S*S*L) and `Log(Observed / Expected) / SlowingFactor` (S/S,
//!   then D/S): inner `Single` result unrounded (golden-verified).
//! - `Buffer + LogProb * Freq` (S + S*S) and, in `DeltaUsingPrior`, `Delta * SlowingFactor`
//!   and `(W + Delta) / Sigma`: unrounded by the same rule (no golden distinguishes them).
//! - `SafeExp` keeps `Single` denormals (`Exp(-90)` prints as `8.194009E-40`; the
//!   `MaxEntDenormal` golden), as `f32` does.
//! - `Abs(FunctionValue) < 0.00001` compares in `Double`; frequencies are rounded to
//!   `Single` when parsed.
//!
//! VB6 crash paths (`Stop`, `Log(0)`, division by zero, overflow) are returned as
//! [`OtError`]s; see `tasks/done/error-handling.md`.

use crate::error::OtError;
use crate::tableau::Tableau;
use crate::vb6::num::{print_single, str_single};
use wasm_bindgen::prelude::*;

/// `mReportInterval`: every this many iterations VB6 recomputes the log probability.
const PROGRESS_REPORT_INTERVAL: usize = 10_000;
/// `If IterationIndex > 100000 Then Stop` in `DeltaUsingPrior`.
const NEWTON_ITERATION_LIMIT: u32 = 100_000;
/// `Abs(FunctionValue) < 0.00001` ends Newton's method.
const NEWTON_TOLERANCE: f64 = 0.00001;
/// Stand-in for an unviolated constraint's observed violations (`0.000000001`).
const UNVIOLATED_OBSERVED_VIOLATIONS: f64 = 0.000000001;
/// The unexplained `/ 1000` in the prior-based weight update.
const PRIOR_UPDATE_DIVISOR: f64 = 1000.0;
/// Smoothing in `DeltaUsingPrior`'s error fallback.
const NEWTON_FALLBACK_SMOOTHING: f64 = 0.0001;
/// `DeltaUsingPrior`'s error `MsgBox`: `"Error.  Function value is " + Str(FunctionValue) +
/// ".  Delta is " + Str(Delta)`; `Str` supplies the sign slot after "is".
const NEWTON_ERROR_PREFIX: &str = "Error.  Function value is";
const NEWTON_ERROR_DELTA: &str = ".  Delta is";

/// Result of running the MaxEnt algorithm
#[wasm_bindgen]
#[derive(Debug, Clone)]
pub struct MaxEntResult {
    /// Final constraint weights (VB6 `Single` values)
    pub(crate) weights: Vec<f64>,
    /// Predicted probabilities: predicted_probs[form_idx][cand_idx] (VB6 `Single` values)
    pub(crate) predicted_probs: Vec<Vec<f64>>,
    /// `eHarmony`: exp(-harmony) per candidate as last computed by `LogProbabilityOfData`.
    pub(crate) e_harmony: Vec<Vec<f64>>,
    /// Log probability of the training data under the learned grammar
    pub(crate) log_prob: f64,
    /// Optional history of weights recorded at each GIS iteration.
    pub(crate) history: Option<String>,
    /// Optional history of output probabilities recorded at each GIS iteration.
    pub(crate) output_prob_history: Option<String>,
    /// Learning time in seconds.
    pub(crate) learning_time_secs: f64,
    /// `txtDecimalPlaces`, used when reporting.
    pub(crate) decimal_places: i32,
    /// Notices VB6 shows in a `MsgBox` before carrying on (the Newton-loop error fallback).
    pub(crate) warnings: Vec<String>,
}

#[wasm_bindgen]
impl MaxEntResult {
    pub fn get_weight(&self, constraint_index: usize) -> f64 {
        self.weights.get(constraint_index).copied().unwrap_or(0.0)
    }

    pub fn get_predicted_prob(&self, form_index: usize, cand_index: usize) -> f64 {
        self.predicted_probs
            .get(form_index)
            .and_then(|f| f.get(cand_index))
            .copied()
            .unwrap_or(0.0)
    }

    pub fn log_prob(&self) -> f64 {
        self.log_prob
    }

    pub fn history(&self) -> Option<String> {
        self.history.clone()
    }

    pub fn output_prob_history(&self) -> Option<String> {
        self.output_prob_history.clone()
    }

    /// Notices VB6 shows in a `MsgBox` before carrying on.
    pub fn warnings(&self) -> Vec<String> {
        self.warnings.clone()
    }
}

// ─── VB6 arithmetic helpers ───────────────────────────────────────────────────

/// Harmony of a candidate: `Harmony = Harmony + W(c) * Violations(c)` with a `Single`
/// accumulator (each step rounded to `Single`).
pub(crate) fn harmony(weights: &[f32], violations: &[i32]) -> f32 {
    weights
        .iter()
        .zip(violations)
        .fold(0.0f32, |sum, (&w, &v)| {
            (f64::from(sum) + f64::from(w) * f64::from(v)) as f32
        })
}

/// VB6 `SafeExp`: `Exp` assigned to a `Single`, which is 0 when the result overflows.
fn safe_exp(x: f32) -> f32 {
    let value = f64::from(x).exp();
    if value > f64::from(f32::MAX) {
        0.0
    } else {
        value as f32
    }
}

/// Inputs of `DeltaUsingPrior`, all `Single` in VB6.
struct NewtonProblem {
    expected: f32,
    observed: f32,
    weight: f32,
    slowing_factor: f32,
    sigma_squared: f32,
}

/// `Some(x as f32)` unless assigning `x` to a `Single` would be a VB6 overflow error.
fn checked_single(x: f64) -> Option<f32> {
    (x.is_finite() && x.abs() <= f64::from(f32::MAX)).then_some(x as f32)
}

/// Result of `DeltaUsingPrior`: the weight change, plus the `MsgBox` text VB6 shows when
/// its `On Error` handler took over.
#[derive(Debug)]
struct NewtonOutcome {
    delta: f32,
    warning: Option<String>,
}

/// Newton's method for the Gaussian prior GIS update.
///
/// Reproduces VB6 MyMaxEnt.frm:DeltaUsingPrior.
///
/// Solves (Goodman 2002, p. 12):
///   0 = expected * exp(delta * slowing_factor) + (weight + delta) / sigma_squared - observed
///
/// Iterates until |function_value| < 1e-5. VB6 hits `Stop` after 100,000 iterations (which
/// single precision can reach when it cannot resolve the root), reported as an error. A VB6
/// runtime error (overflow, division by zero) shows a `MsgBox` and falls back to a
/// smoothed log ratio; the `MsgBox` text is returned as the outcome's warning.
fn delta_using_prior(problem: &NewtonProblem, constraint: &str) -> Result<NewtonOutcome, OtError> {
    let NewtonProblem {
        expected,
        observed,
        weight,
        slowing_factor,
        sigma_squared,
    } = *problem;
    let (expected, observed, weight) =
        (f64::from(expected), f64::from(observed), f64::from(weight));
    let (slowing, sigma_squared) = (f64::from(slowing_factor), f64::from(sigma_squared));

    let mut delta = 0.0f32;
    // `FunctionValue` keeps its old value when the failing statement is its own assignment,
    // so the `MsgBox` can show a stale value.
    let mut function_value = 0.0f32;
    let mut iteration = 1u32;
    loop {
        iteration += 1;
        let growth = (f64::from(delta) * slowing).exp();
        let step = (|| {
            function_value = checked_single(
                expected * growth + (weight + f64::from(delta)) / sigma_squared - observed,
            )?;
            let derivative = checked_single(expected * slowing * growth + 1.0 / sigma_squared)?;
            if derivative == 0.0 {
                return None;
            }
            checked_single(f64::from(delta) - f64::from(function_value) / f64::from(derivative))
        })();
        let Some(new_delta) = step else {
            return Ok(NewtonOutcome {
                delta: newton_fallback(expected, observed, slowing) as f32,
                warning: Some(format!(
                    "{NEWTON_ERROR_PREFIX}{}{NEWTON_ERROR_DELTA}{}",
                    str_single(function_value),
                    str_single(delta)
                )),
            });
        };
        delta = new_delta;
        if f64::from(function_value).abs() < NEWTON_TOLERANCE {
            return Ok(NewtonOutcome {
                delta,
                warning: None,
            });
        }
        if iteration > NEWTON_ITERATION_LIMIT {
            return Err(OtError::MaxEntNewtonDidNotConverge {
                constraint: constraint.to_string(),
            });
        }
    }
}

/// `DeltaUsingPrior`'s `ErrorPoint` value: the smoothed log ratio of observed to expected.
fn newton_fallback(expected: f64, observed: f64, slowing: f64) -> f64 {
    ((observed + NEWTON_FALLBACK_SMOOTHING) / (expected + NEWTON_FALLBACK_SMOOTHING)).ln() / slowing
}

/// Output of `LogProbabilityOfData`: the log probability and the `eHarmony` array it fills.
struct LogProbability {
    log_prob: f32,
    e_harmony: Vec<Vec<f64>>,
}

impl Tableau {
    /// Run the MaxEnt algorithm with Generalized Iterative Scaling.
    ///
    /// All candidates (winners and losers) participate in the softmax.
    /// Faithfulness/Markedness distinction is not used — MaxEnt treats all
    /// constraints uniformly.
    ///
    /// Reproduces VB6 MyMaxEnt.frm:MaxEntCore / CalculateExpectedViolations.
    ///
    /// When `use_prior` is true, applies Gaussian L2 regularization with
    /// variance `sigma_squared` (Goodman 2002). The Newton's method update
    /// divides by 1000, reproducing the VB6 behavior (including the `/ 1000`
    /// noted as unexplained in the VB6 source).
    pub fn run_maxent(&self, opts: &crate::MaxEntOptions) -> Result<MaxEntResult, OtError> {
        // The chunked runner is the single implementation of the GIS loop;
        // the batch path just runs it to completion.
        let mut runner = MaxEntRunner::from_parts(self.clone(), opts);
        while !runner.run_chunk(usize::MAX)? {}
        Ok(runner.take_result())
    }

    fn form_candidates(&self) -> impl Iterator<Item = (usize, usize, &crate::tableau::Candidate)> {
        self.forms.iter().enumerate().flat_map(|(f, form)| {
            form.candidates
                .iter()
                .enumerate()
                .map(move |(r, cand)| (f, r, cand))
        })
    }

    /// `mTotalFrequencyForEachInput` (CalculateObservedProportions): `Single` running sums.
    fn maxent_total_frequencies(&self) -> Vec<f32> {
        self.forms
            .iter()
            .map(|form| {
                form.candidates.iter().fold(0.0f32, |total, cand| {
                    (f64::from(total) + cand.frequency) as f32
                })
            })
            .collect()
    }

    /// `mObservedViolations` (CalculateObservedViolations): frequency-weighted violations.
    fn maxent_observed_violations(&self) -> Vec<f32> {
        (0..self.constraints.len())
            .map(|c_idx| {
                self.form_candidates().fold(0.0f32, |sum, (_, _, cand)| {
                    (f64::from(sum) + cand.frequency * f64::from(cand.violations[c_idx])) as f32
                })
            })
            .collect()
    }

    /// `mSlowingFactor` (CalculateSlowingFactor): the most total violations of any
    /// candidate. VB6 starts from 0, not 1.
    fn maxent_slowing_factor(&self) -> f32 {
        self.form_candidates()
            .map(|(_, _, cand)| cand.violations.iter().sum::<i32>())
            .fold(0, i32::max) as f32
    }

    /// VB6 `CalculatePredictedRivalProportions`: softmax with `SafeExp` and `Single`
    /// sums. Dividing by an exactly-zero sum is a VB6 runtime error.
    fn maxent_predicted_proportions(&self, weights: &[f32]) -> Result<Vec<Vec<f32>>, OtError> {
        self.forms
            .iter()
            .map(|form| {
                let e_harmony: Vec<f32> = form
                    .candidates
                    .iter()
                    .map(|cand| safe_exp(-harmony(weights, &cand.violations)))
                    .collect();
                let sum = e_harmony
                    .iter()
                    .fold(0.0f32, |s, &e| (f64::from(s) + f64::from(e)) as f32);
                if sum == 0.0 {
                    return Err(OtError::MaxEntDivisionByZero {
                        input: form.input.clone(),
                    });
                }
                Ok(e_harmony
                    .iter()
                    .map(|&e| (f64::from(e) / f64::from(sum)) as f32)
                    .collect())
            })
            .collect()
    }

    /// VB6 `CalculateExpectedViolations` (the arithmetic): per constraint, over forms then
    /// candidates, `Total * Predicted * Violations` accumulated in a `Single`.
    fn maxent_expected_violations(
        &self,
        total_frequencies: &[f32],
        predicted: &[Vec<f32>],
    ) -> Vec<f32> {
        (0..self.constraints.len())
            .map(|c_idx| {
                self.form_candidates().fold(0.0f32, |sum, (f, r, cand)| {
                    let product = f64::from(total_frequencies[f]) * f64::from(predicted[f][r]);
                    (f64::from(sum) + product * f64::from(cand.violations[c_idx])) as f32
                })
            })
            .collect()
    }

    /// `QuickiePrintout`'s recomputation of the predicted proportions with plain `Exp`
    /// (overflow is a VB6 runtime error rather than 0).
    fn maxent_final_proportions(&self, weights: &[f32]) -> Result<Vec<Vec<f32>>, OtError> {
        self.forms
            .iter()
            .map(|form| {
                let e_harmony = self.checked_e_harmony(form, weights)?;
                let sum = e_harmony
                    .iter()
                    .fold(0.0f32, |s, &e| (f64::from(s) + e) as f32);
                if sum == 0.0 {
                    return Err(OtError::MaxEntDivisionByZero {
                        input: form.input.clone(),
                    });
                }
                Ok(e_harmony
                    .iter()
                    .map(|&e| (e / f64::from(sum)) as f32)
                    .collect())
            })
            .collect()
    }

    /// `Exp(-Harmony)` for each candidate of a form, as a `Double`. VB6 `Exp` raises an
    /// overflow error beyond about 709.
    fn checked_e_harmony(
        &self,
        form: &crate::tableau::InputForm,
        weights: &[f32],
    ) -> Result<Vec<f64>, OtError> {
        form.candidates
            .iter()
            .map(|cand| {
                let e = (-f64::from(harmony(weights, &cand.violations))).exp();
                if e.is_finite() {
                    Ok(e)
                } else {
                    Err(OtError::MaxEntOverflow {
                        input: form.input.clone(),
                    })
                }
            })
            .collect()
    }

    /// VB6 `LogProbabilityOfData`. `Log(0)` for an attested candidate predicted at exactly
    /// 0 (and a zero Z) are VB6 runtime errors.
    fn maxent_log_probability(&self, weights: &[f32]) -> Result<LogProbability, OtError> {
        let mut buffer = 0.0f32;
        let mut all_e_harmony = Vec::with_capacity(self.forms.len());
        for form in &self.forms {
            let e_harmony = self.checked_e_harmony(form, weights)?;
            let z = e_harmony
                .iter()
                .fold(0.0f32, |z, &e| (f64::from(z) + e) as f32);
            if !z.is_finite() {
                return Err(OtError::MaxEntOverflow {
                    input: form.input.clone(),
                });
            }
            for (cand, &e) in form.candidates.iter().zip(&e_harmony) {
                if cand.frequency > 0.0 {
                    if z == 0.0 {
                        return Err(OtError::MaxEntDivisionByZero {
                            input: form.input.clone(),
                        });
                    }
                    let ratio = e / f64::from(z);
                    if ratio == 0.0 {
                        return Err(OtError::MaxEntLogOfZero {
                            input: form.input.clone(),
                            candidate: cand.form.clone(),
                        });
                    }
                    let log_probability = ratio.ln() as f32;
                    buffer =
                        (f64::from(buffer) + f64::from(log_probability) * cand.frequency) as f32;
                }
            }
            all_e_harmony.push(e_harmony);
        }
        Ok(LogProbability {
            log_prob: buffer,
            e_harmony: all_e_harmony,
        })
    }
}

// ─── Chunked MaxEnt Runner ────────────────────────────────────────────────────

/// Chunked MaxEnt runner for interactive progress reporting.
///
/// Holds all GIS state so iterations can be split across multiple
/// `run_chunk` calls, yielding control to the browser between chunks.
#[wasm_bindgen]
pub struct MaxEntRunner {
    // ── Immutable config ──────────────────────────────────────────────────────
    tableau: Tableau,
    total_iterations: usize,
    weight_min: f32,
    weight_max: f32,
    use_prior: bool,
    sigma_squared: f32,
    decimal_places: i32,

    // ── Pre-computed ──────────────────────────────────────────────────────────
    total_freq_per_form: Vec<f32>,
    /// `mObservedViolations`; VB6 overwrites a zero with a tiny value on first use.
    observed: Vec<f32>,
    slowing_factor: f32,

    // ── Mutable state ─────────────────────────────────────────────────────────
    weights: Vec<f32>,
    current_iter: usize,
    /// `MsgBox` notices so far (repeats are listed once).
    warnings: Vec<String>,
    /// What the progress box shows: the last `MaxEntReportProgress`.
    last_report: Option<MaxEntProgress>,

    // ── History buffers ───────────────────────────────────────────────────────
    history_buf: Option<String>,
    output_prob_history_buf: Option<String>,

    // ── Final result ───────────────────────────────────────────────────────────
    result: Option<MaxEntResult>,
    learning_start: chrono::DateTime<chrono::Utc>,
}

impl Tableau {
    /// Reject inputs where VB6 MaxEnt ends the program.
    ///
    /// - No attested candidate at all: MsgBox then `End` (`CalculateObservedProportions`).
    /// - `CalculateExpectedViolations` stops when a constraint's expected violations are
    ///   exactly zero (`MyMaxEnt.frm:1134`). With all weights finite every candidate has
    ///   positive probability, so that happens exactly when no candidate of any attested
    ///   input violates the constraint. (Underflow can also cause it mid-run; that is
    ///   reported by `run_chunk`.)
    pub(crate) fn validate_maxent_options(
        &self,
        opts: &crate::MaxEntOptions,
    ) -> Result<(), OtError> {
        let attested = || {
            self.forms
                .iter()
                .filter(|f| f.candidates.iter().any(|c| c.frequency > 0.0))
        };
        if attested().next().is_none() {
            return Err(OtError::MaxEntNoData);
        }
        if opts.iterations == 0 {
            return Ok(());
        }
        for (c_idx, constraint) in self.constraints.iter().enumerate() {
            let violated =
                attested().any(|f| f.candidates.iter().any(|c| c.violations[c_idx] != 0));
            if !violated {
                return Err(OtError::MaxEntZeroExpectedViolations {
                    constraint: constraint.abbrev(),
                });
            }
        }
        Ok(())
    }
}

#[wasm_bindgen]
impl MaxEntRunner {
    #[wasm_bindgen(constructor)]
    pub fn new(text: &str, opts: &crate::MaxEntOptions) -> Result<MaxEntRunner, OtError> {
        let tableau = Tableau::parse(text)?;
        tableau.validate_maxent_options(opts)?;
        Ok(Self::from_parts(tableau, opts))
    }
}

impl MaxEntRunner {
    /// Build a runner from an already-parsed tableau. Shared by the WASM
    /// constructor and the batch `Tableau::run_maxent`.
    pub(crate) fn from_parts(tableau: Tableau, opts: &crate::MaxEntOptions) -> MaxEntRunner {
        let nc = tableau.constraints.len();
        let weights = vec![0.0f32; nc];

        let history_buf = opts.generate_history.then(|| {
            // SetUpHistory: abbreviations, then the initial weights.
            let mut text: String = tableau
                .constraints
                .iter()
                .map(|c| format!("\t{}", c.abbrev()))
                .collect();
            text.push('\n');
            text.push('0');
            text.push_str(&weight_history_cells(&weights));
            text.push('\n');
            text
        });

        let output_prob_history_buf = opts.generate_output_prob_history.then(|| {
            let mut header = String::new();
            for (form_idx, form) in tableau.forms.iter().enumerate() {
                if form_idx > 0 {
                    header.push('\t');
                }
                header.push_str(&form.input);
                for cand in &form.candidates {
                    header.push('\t');
                    header.push_str(&cand.form);
                }
            }
            header.push('\n');
            header
        });

        MaxEntRunner {
            total_iterations: opts.iterations,
            weight_min: opts.weight_min as f32,
            weight_max: opts.weight_max as f32,
            use_prior: opts.use_prior,
            sigma_squared: opts.sigma_squared as f32,
            decimal_places: opts.decimal_places,
            total_freq_per_form: tableau.maxent_total_frequencies(),
            observed: tableau.maxent_observed_violations(),
            slowing_factor: tableau.maxent_slowing_factor(),
            weights,
            current_iter: 0,
            warnings: Vec::new(),
            last_report: None,
            history_buf,
            output_prob_history_buf,
            result: None,
            learning_start: chrono::Utc::now(),
            tableau,
        }
    }

    /// `Print #HistoryOfOutputProbabilities`: the trial number once per form, then that
    /// form's predicted probabilities, all on one line.
    fn record_output_probabilities(&mut self, trial: usize, predicted: &[Vec<f32>]) {
        let Some(buf) = self.output_prob_history_buf.as_mut() else {
            return;
        };
        for form_predicted in predicted {
            buf.push_str(&format!("{trial}\t"));
            for &p in form_predicted {
                buf.push('\t');
                buf.push_str(str_single(p).trim());
            }
        }
        buf.push('\n');
    }

    /// The weight update of one constraint (MaxEntCore's inner loop).
    fn updated_weight(&mut self, c_idx: usize, expected: f32) -> Result<f32, OtError> {
        let weight = self.weights[c_idx];
        let updated = if self.use_prior {
            let outcome = delta_using_prior(
                &NewtonProblem {
                    expected,
                    observed: self.observed[c_idx],
                    weight,
                    slowing_factor: self.slowing_factor,
                    sigma_squared: self.sigma_squared,
                },
                &self.tableau.constraints[c_idx].abbrev(),
            )?;
            if let Some(warning) = outcome.warning
                && !self.warnings.contains(&warning)
            {
                self.warnings.push(warning);
            }
            (f64::from(weight) - f64::from(outcome.delta) / PRIOR_UPDATE_DIVISOR) as f32
        } else {
            // VB6 permanently replaces zero observed violations with a tiny positive value.
            if self.observed[c_idx] == 0.0 {
                self.observed[c_idx] = UNVIOLATED_OBSERVED_VIOLATIONS as f32;
            }
            let ratio = f64::from(self.observed[c_idx]) / f64::from(expected);
            if ratio < 0.0 {
                return Err(OtError::MaxEntLogOfNegative {
                    constraint: self.tableau.constraints[c_idx].abbrev(),
                });
            }
            let delta = ratio.ln() / f64::from(self.slowing_factor);
            (f64::from(weight) - f64::from(delta as f32)) as f32
        };
        // Sequential `If`s, so a minimum above the maximum ends at the maximum.
        let mut bounded = updated;
        if bounded < self.weight_min {
            bounded = self.weight_min;
        }
        if bounded > self.weight_max {
            bounded = self.weight_max;
        }
        Ok(bounded)
    }
}

/// The diagnostics of VB6 `MaxEntReportProgress` at its last report.
pub(crate) struct MaxEntProgress {
    /// `LearningStageIndex` of the report.
    pub iteration: usize,
    /// `mUsingPriorTerm`: the objective is labelled "Objective function" instead.
    pub using_prior: bool,
    /// `ObjectiveFunction()`: the log probability of the data, less the prior term.
    pub objective: f32,
    /// `Slope(mExpectedViolations, mObservedViolations)`.
    pub slope: f32,
    pub weights: Vec<f32>,
}

/// VB6 `Slope`: the summed squared differences of expected and observed violations, in
/// `Single`s (`Single - Single` is a `Single`; `^` a `Double`).
fn slope(expected: &[f32], observed: &[f32]) -> f32 {
    expected.iter().zip(observed).fold(0.0f32, |sum, (&e, &o)| {
        (f64::from(sum) + f64::from(e - o).powi(2)) as f32
    })
}

/// `Chr$(9); Weight` for every constraint, as `Print #file, ...;` writes them.
fn weight_history_cells(weights: &[f32]) -> String {
    weights
        .iter()
        .map(|&w| format!("\t{}", print_single(w)))
        .collect()
}

#[wasm_bindgen]
impl MaxEntRunner {
    /// Advance up to `max_iters` GIS iterations. Returns true when complete.
    ///
    /// Fails where the VB6 program crashes or hits `Stop`.
    pub fn run_chunk(&mut self, max_iters: usize) -> Result<bool, OtError> {
        let mut work_done = 0;

        while work_done < max_iters && self.current_iter < self.total_iterations {
            self.current_iter += 1;
            let iter_num = self.current_iter;

            // CalculateExpectedViolations
            let predicted = self.tableau.maxent_predicted_proportions(&self.weights)?;
            self.record_output_probabilities(iter_num, &predicted);
            let expected = self
                .tableau
                .maxent_expected_violations(&self.total_freq_per_form, &predicted);
            if let Some(c_idx) = expected.iter().position(|&e| e == 0.0) {
                return Err(OtError::MaxEntZeroExpectedViolations {
                    constraint: self.tableau.constraints[c_idx].abbrev(),
                });
            }

            for (c_idx, &exp) in expected.iter().enumerate() {
                self.weights[c_idx] = self.updated_weight(c_idx, exp)?;
            }

            if let Some(ref mut buf) = self.history_buf {
                buf.push_str(&iter_num.to_string());
                buf.push_str(&weight_history_cells(&self.weights));
                buf.push('\n');
            }

            // VB6 recomputes the log probability for its progress report; that can crash.
            if iter_num.is_multiple_of(PROGRESS_REPORT_INTERVAL) {
                let log_probability = self.tableau.maxent_log_probability(&self.weights)?;
                self.last_report = Some(MaxEntProgress {
                    iteration: iter_num,
                    using_prior: self.use_prior,
                    objective: self.objective_function(log_probability.log_prob),
                    slope: slope(&expected, &self.observed),
                    weights: self.weights.clone(),
                });
            }

            work_done += 1;
        }

        if self.current_iter >= self.total_iterations {
            self.finalize()?;
            Ok(true)
        } else {
            Ok(false)
        }
    }

    /// Progress as [completed, total].
    pub fn progress(&self) -> Vec<f64> {
        vec![self.current_iter as f64, self.total_iterations as f64]
    }

    /// The progress box (VB6 `MaxEntReportProgress`), as of the last report.
    pub fn progress_text(&self) -> String {
        crate::output::maxent::progress_text(
            self.last_report.as_ref(),
            self.decimal_places,
            &self.tableau,
        )
    }

    /// Extract the final MaxEntResult. Only valid after `run_chunk` returns true.
    pub fn take_result(&mut self) -> MaxEntResult {
        self.result
            .take()
            .expect("MaxEntRunner: take_result called before completion")
    }
}

impl crate::learning::runner::ChunkedRunner for MaxEntRunner {
    fn run_chunk(&mut self, max_work: usize) -> Result<bool, OtError> {
        MaxEntRunner::run_chunk(self, max_work)
    }
    fn progress(&self) -> [f64; 2] {
        let p = MaxEntRunner::progress(self);
        [p[0], p[1]]
    }
    fn progress_text(&self) -> String {
        MaxEntRunner::progress_text(self)
    }
}

impl MaxEntRunner {
    /// VB6 `ObjectiveFunction`: the log probability, less the summed squared weights over
    /// twice sigma squared when there is a prior (`Single / Single` stays a `Single`).
    fn objective_function(&self, log_prob: f32) -> f32 {
        if !self.use_prior {
            return log_prob;
        }
        let squared_sum = self.weights.iter().fold(0.0f32, |sum, &w| {
            (f64::from(sum) + f64::from(w).powi(2)) as f32
        });
        log_prob - squared_sum / self.sigma_squared / 2.0
    }

    /// `QuickiePrintout`: recompute the predicted proportions, then the log probability.
    fn finalize(&mut self) -> Result<(), OtError> {
        let predicted = self.tableau.maxent_final_proportions(&self.weights)?;
        let log_probability = self.tableau.maxent_log_probability(&self.weights)?;
        crate::ot_log!(
            "MaxEnt DONE: log_prob = {:.6} after {} iterations",
            log_probability.log_prob,
            self.total_iterations
        );
        self.result = Some(MaxEntResult {
            weights: self.weights.iter().map(|&w| f64::from(w)).collect(),
            predicted_probs: predicted
                .iter()
                .map(|f| f.iter().map(|&p| f64::from(p)).collect())
                .collect(),
            e_harmony: log_probability.e_harmony,
            log_prob: f64::from(log_probability.log_prob),
            history: self.history_buf.take(),
            output_prob_history: self.output_prob_history_buf.take(),
            learning_time_secs: (chrono::Utc::now() - self.learning_start).num_milliseconds()
                as f64
                / 1000.0,
            decimal_places: self.decimal_places,
            warnings: std::mem::take(&mut self.warnings),
        });
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use crate::tableau::Tableau;

    fn load_tiny_example() -> String {
        std::fs::read_to_string("../examples/TinyIllustrativeFile.txt")
            .expect("Failed to load examples/TinyIllustrativeFile.txt")
    }

    #[test]
    fn test_maxent_tiny_example() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let result = tableau
            .run_maxent(&crate::MaxEntOptions {
                iterations: 100,
                ..Default::default()
            })
            .unwrap();

        // After 100 iterations, markedness weights should be higher than faithfulness
        // (the data has only markedness violations causing losers)
        let w_noons = result.get_weight(0); // *No Onset
        let w_coda = result.get_weight(1); // *Coda
        let w_max = result.get_weight(2); // Max
        let w_dep = result.get_weight(3); // Dep

        println!(
            "*NoOns: {:.4}, *Coda: {:.4}, Max: {:.4}, Dep: {:.4}",
            w_noons, w_coda, w_max, w_dep
        );
        println!("Log prob: {:.4}", result.log_prob());

        // Markedness constraints should have nonzero weight (they're violated by losers)
        assert!(
            w_noons > 0.0 || w_coda > 0.0,
            "At least one markedness constraint should have weight > 0"
        );

        // Log prob should be finite and non-positive
        assert!(result.log_prob().is_finite(), "Log prob should be finite");
        assert!(result.log_prob() <= 0.0, "Log prob should not be positive");
    }

    #[test]
    fn test_maxent_uses_fractional_frequencies() {
        let text = "\t\t\tC1\tC2\n\t\t\tC1\tC2\nin\ta\t0.6\t1\t0\n\tb\t0.2\t0\t1\n";
        let tableau = Tableau::parse(text).unwrap();
        let result = tableau
            .run_maxent(&crate::MaxEntOptions {
                iterations: 50,
                ..Default::default()
            })
            .unwrap();
        // Fractional frequencies must not be zeroed: the more frequent candidate wins.
        assert!(
            result.get_predicted_prob(0, 0) > 0.6,
            "got {}",
            result.get_predicted_prob(0, 0)
        );
    }

    #[test]
    fn test_maxent_predicted_probs_sum_to_one() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let result = tableau
            .run_maxent(&crate::MaxEntOptions {
                iterations: 10,
                ..Default::default()
            })
            .unwrap();

        // For each input form, predicted probabilities should sum to 1
        let form_count = tableau.form_count();
        for form_idx in 0..form_count {
            let form = tableau.get_form(form_idx).unwrap();
            let total: f64 = (0..form.candidate_count())
                .map(|c_idx| result.get_predicted_prob(form_idx, c_idx))
                .sum();
            assert!(
                (total - 1.0).abs() < 1e-6, // Single precision
                "Predicted probs for form {} should sum to 1, got {}",
                form_idx,
                total
            );
        }
    }

    #[test]
    fn test_maxent_weight_bounds() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let result = tableau
            .run_maxent(&crate::MaxEntOptions {
                iterations: 100,
                weight_min: 1.0,
                weight_max: 10.0,
                ..Default::default()
            })
            .unwrap();

        let nc = tableau.constraint_count();
        for c_idx in 0..nc {
            let w = result.get_weight(c_idx);
            assert!(w >= 1.0, "Weight {} should be >= min 1.0, got {}", c_idx, w);
            assert!(
                w <= 10.0,
                "Weight {} should be <= max 10.0, got {}",
                c_idx,
                w
            );
        }
    }

    #[test]
    fn test_maxent_gaussian_prior_runs() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        // With sigma_squared=1.0, the prior term is enabled; results should still be finite
        let result = tableau
            .run_maxent(&crate::MaxEntOptions {
                iterations: 10,
                use_prior: true,
                ..Default::default()
            })
            .unwrap();

        let nc = tableau.constraint_count();
        for c_idx in 0..nc {
            let w = result.get_weight(c_idx);
            assert!(
                w.is_finite(),
                "Weight {} should be finite with prior",
                c_idx
            );
            assert!(w >= 0.0, "Weight {} should be >= 0", c_idx);
        }
        assert!(
            result.log_prob().is_finite(),
            "Log prob should be finite with prior"
        );
    }

    #[test]
    fn test_maxent_gaussian_prior_shrinks_weights() {
        // Non-VB6 option (VB6 hardcodes the prior off): a Gaussian prior pulls weights
        // toward zero, and a tighter prior (smaller sigma^2) shrinks them more.
        let tableau = Tableau::parse(&load_tiny_example()).unwrap();
        let total_weight = |use_prior: bool, sigma_squared: f64| -> f64 {
            let result = tableau
                .run_maxent(&crate::MaxEntOptions {
                    iterations: 100,
                    use_prior,
                    sigma_squared,
                    ..Default::default()
                })
                .unwrap();
            (0..tableau.constraint_count())
                .map(|c| result.get_weight(c))
                .sum()
        };
        let none = total_weight(false, 1.0);
        let tight = total_weight(true, 1.0);
        let loose = total_weight(true, 10.0);
        assert!(
            tight < loose && loose < none,
            "expected prior shrinkage: sigma^2=1 ({tight}) < sigma^2=10 ({loose}) < no prior ({none})"
        );
    }

    #[test]
    fn test_maxent_history_generation() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();

        // Without history
        let result = tableau
            .run_maxent(&crate::MaxEntOptions {
                iterations: 10,
                generate_history: false,
                ..Default::default()
            })
            .unwrap();
        assert!(
            result.history().is_none(),
            "history should be None when not requested"
        );

        // With history
        let result = tableau
            .run_maxent(&crate::MaxEntOptions {
                iterations: 10,
                generate_history: true,
                ..Default::default()
            })
            .unwrap();
        let history = result
            .history()
            .expect("history should be Some when generate_history=true");
        let lines: Vec<&str> = history.lines().collect();

        // Header: leading tab + constraint abbreviations
        assert!(lines[0].starts_with('\t'), "header should start with a tab");
        let nc = tableau.constraint_count();
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        // First col is empty (leading tab), then nc constraint names
        assert_eq!(
            header_cols.len(),
            nc + 1,
            "header should have leading-tab + {} constraints",
            nc
        );

        // iterations=10 → row 0 (initial) + 10 iteration rows = 11 data rows + 1 header = 12 lines
        assert_eq!(
            lines.len(),
            12,
            "should have header + initial + 10 iteration rows"
        );

        // Row 0 should be initial weights (all zeros)
        assert!(
            lines[1].starts_with("0\t"),
            "first data row should be iteration 0"
        );

        // Last row should be iteration 10
        assert!(
            lines[11].starts_with("10\t"),
            "last data row should be iteration 10"
        );
    }

    #[test]
    fn test_maxent_output_prob_history() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();

        // Disabled: should be None
        let result = tableau
            .run_maxent(&crate::MaxEntOptions {
                iterations: 10,
                generate_output_prob_history: false,
                ..Default::default()
            })
            .unwrap();
        assert!(
            result.output_prob_history().is_none(),
            "should be None when disabled"
        );

        // Enabled: should have header + 10 data rows
        let result = tableau
            .run_maxent(&crate::MaxEntOptions {
                iterations: 10,
                generate_output_prob_history: true,
                ..Default::default()
            })
            .unwrap();
        let history = result
            .output_prob_history()
            .expect("should be Some when enabled");
        let lines: Vec<&str> = history.lines().collect();

        // Header should contain input form names
        let header = lines[0];
        for form in &tableau.forms {
            assert!(
                header.contains(&form.input),
                "header should contain input '{}'",
                form.input
            );
        }

        // Data row count == iterations
        assert_eq!(
            lines.len() - 1,
            10,
            "should have exactly 10 data rows (one per iteration)"
        );

        // First data row should start with "1\t" (no initial row, unlike weight history)
        assert!(
            lines[1].starts_with("1\t"),
            "first data row should be iteration 1"
        );

        // Last data row should start with "10\t"
        assert!(
            lines[10].starts_with("10\t"),
            "last data row should be iteration 10"
        );
    }

    /// VB6 crash site: zero expected violations (`MyMaxEnt.frm:1134`).
    #[test]
    fn test_never_violated_constraint_is_an_error() {
        let text = "\t\t\tC1\tC2\n\t\t\tC1\tC2\nx\tA\t7\t1\t\n\tB\t3\t1\t\n";
        let opts = crate::MaxEntOptions {
            iterations: 5,
            ..Default::default()
        };
        let err = super::MaxEntRunner::new(text, &opts).err().unwrap();
        assert_eq!(err.code(), "maxent_zero_expected_violations");
        assert!(err.to_string().contains("C2"));
        // No iterations, no CalculateExpectedViolations, no Stop.
        let no_iterations = crate::MaxEntOptions {
            iterations: 0,
            ..Default::default()
        };
        assert!(super::MaxEntRunner::new(text, &no_iterations).is_ok());
    }

    /// Run a tableau given as text to completion, returning the error code (if any).
    fn run_error_code(text: &str, opts: &crate::MaxEntOptions) -> Option<&'static str> {
        let mut runner = match super::MaxEntRunner::new(text, opts) {
            Ok(runner) => runner,
            Err(e) => return Some(e.code()),
        };
        loop {
            match runner.run_chunk(usize::MAX) {
                Ok(true) => return None,
                Ok(false) => {}
                Err(e) => return Some(e.code()),
            }
        }
    }

    /// Both weights pinned at 50, so any violation count above ~14 predicts exactly 0.
    fn pinned_options(iterations: usize) -> crate::MaxEntOptions {
        crate::MaxEntOptions {
            iterations,
            weight_min: 50.0,
            weight_max: 50.0,
            ..Default::default()
        }
    }

    /// VB6 crash site: `Log(0)` in `LogProbabilityOfData` for an attested candidate.
    #[test]
    fn test_attested_candidate_predicted_at_zero_is_an_error() {
        // A (attested) has harmony 16 * 50 = 800, so exp(-800) underflows to 0.
        let text = "\t\t\tC1\tC2\n\t\t\tC1\tC2\nx\tA\t1\t16\t\n\tB\t0\t\t1\n";
        assert_eq!(
            run_error_code(text, &pinned_options(1)),
            Some("maxent_log_of_zero")
        );
    }

    /// VB6 crash site: dividing by a zero sum of exponentiated scores.
    #[test]
    fn test_all_candidates_underflowing_is_a_division_by_zero() {
        // Single-precision `SafeExp` underflows to 0 for harmony 150.
        let text = "\t\t\tC1\n\t\t\tC1\nx\tA\t1\t3\n\tB\t0\t3\n";
        assert_eq!(
            run_error_code(text, &pinned_options(2)),
            Some("maxent_division_by_zero")
        );
    }

    /// VB6 crash site: `Exp` overflow outside `SafeExp` (negative weights).
    #[test]
    fn test_exp_overflow_is_an_error() {
        let text = "\t\t\tC1\tC2\n\t\t\tC1\tC2\nx\tA\t1\t1\t\n\tB\t0\t\t1\n";
        let opts = crate::MaxEntOptions {
            iterations: 1,
            weight_min: -1000.0,
            weight_max: -1000.0,
            ..Default::default()
        };
        assert_eq!(run_error_code(text, &opts), Some("maxent_overflow"));
    }

    /// VB6 crash site: no frequencies at all (`End` after a MsgBox).
    #[test]
    fn test_no_attested_candidates_is_an_error() {
        let text = "\t\t\tC1\n\t\t\tC1\nx\tA\t0\t1\n\tB\t0\t\n";
        let opts = crate::MaxEntOptions {
            iterations: 0,
            ..Default::default()
        };
        assert_eq!(run_error_code(text, &opts), Some("maxent_no_data"));
    }

    /// A VB6 runtime error inside `DeltaUsingPrior` shows a `MsgBox` and falls back to the
    /// smoothed log ratio; here the `MsgBox` text becomes a warning.
    #[test]
    fn test_newton_error_fallback_warns() {
        // The first function value overflows a `Single`, so `FunctionValue` is still 0.
        let problem = super::NewtonProblem {
            expected: 2.0,
            observed: 3.0,
            weight: 3.0e38,
            slowing_factor: 1.0,
            sigma_squared: 0.5,
        };
        let outcome = super::delta_using_prior(&problem, "C1").unwrap();
        assert_eq!(
            outcome.warning.as_deref(),
            Some("Error.  Function value is 0.  Delta is 0")
        );
        let expected_delta = (((3.0f64 + 0.0001) / (2.0f64 + 0.0001)).ln()) as f32;
        assert_eq!(outcome.delta, expected_delta);
    }

    /// VB6 crash site: `Stop` when the Newton loop passes 100000 iterations.
    #[test]
    fn test_newton_loop_that_cannot_converge_is_an_error() {
        // The root is found only to within single precision, which at this magnitude is
        // coarser than the 1e-5 tolerance.
        let problem = super::NewtonProblem {
            expected: 1.0e7,
            observed: 1.37e7,
            weight: 3.0,
            slowing_factor: 3.0,
            sigma_squared: 1.0,
        };
        let err = super::delta_using_prior(&problem, "C1").unwrap_err();
        assert_eq!(err.code(), "maxent_newton_did_not_converge");
    }

    /// Single-precision emulation: Z accumulates as `Single`, so the result is the
    /// `Single` nearest the exact value (printed with 7 significant digits).
    #[test]
    fn test_log_probability_is_single_precision() {
        let tableau = Tableau::parse(&load_tiny_example()).unwrap();
        let result = tableau
            .run_maxent(&crate::MaxEntOptions {
                iterations: 0,
                ..Default::default()
            })
            .unwrap();
        // 2 * ln(1/2) + 1 * ln(1/4) ... as VB6's Single arithmetic (golden: -2.772589)
        assert_eq!(
            crate::vb6::num::str_single(result.log_prob() as f32),
            "-2.772589"
        );
    }

    /// The progress box shows "Learning..." until the first report (every 10000 iterations),
    /// then that report (tour screenshot 58).
    #[test]
    fn progress_text_shows_the_last_report() {
        let text = load_tiny_example();
        let opts = crate::MaxEntOptions {
            iterations: 20_001,
            ..Default::default()
        };
        let mut runner = super::MaxEntRunner::new(&text, &opts).unwrap();
        assert_eq!(runner.progress_text(), "Learning...\n");
        runner.run_chunk(20_001).unwrap();
        // The same digits as the screenshot's later report (the weights have converged).
        assert_eq!(
            runner.progress_text(),
            "Completed learning cycle # 20000 \n\n\
             Log probability of data:  0.000\n\n\
             Slope of gradient:  8.874685E-31\n\n\
             Current weights:\n     \
             21.416   *NoOns\n     \
             21.416   *Coda\n      \
             0.000   Max\n      \
             0.000   Dep\n\n\n\n\n\n"
        );
    }
}
