//! Maximum Entropy (Batch) algorithm
//!
//! Implements the Generalized Iterative Scaling (GIS) optimizer for MaxEnt
//! grammars, following Goodman (2002) as implemented in OTSoft's MyMaxEnt.frm.
//!
//! All candidates (winners and losers alike) participate in the softmax.
//! The algorithm iteratively adjusts constraint weights so that the expected
//! violation counts match the observed counts.

use crate::error::OtError;
use wasm_bindgen::prelude::*;
use crate::tableau::Tableau;

/// Result of running the MaxEnt algorithm
#[wasm_bindgen]
#[derive(Debug, Clone)]
pub struct MaxEntResult {
    /// Final constraint weights
    pub(crate) weights: Vec<f64>,
    /// Predicted probabilities: predicted_probs[form_idx][cand_idx]
    pub(crate) predicted_probs: Vec<Vec<f64>>,
    /// Log probability of the training data under the learned grammar
    pub(crate) log_prob: f64,
    /// Number of GIS iterations actually run
    pub(crate) iterations: usize,
    /// Gaussian prior parameters (None if no prior)
    pub(crate) use_prior: bool,
    pub(crate) sigma_squared: f64,
    /// Optional history of weights recorded at each GIS iteration.
    pub(crate) history: Option<String>,
    /// Optional history of output probabilities recorded at each GIS iteration.
    pub(crate) output_prob_history: Option<String>,
    /// Learning time in seconds.
    pub(crate) learning_time_secs: f64,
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

    pub fn iterations(&self) -> usize {
        self.iterations
    }

    pub fn use_prior(&self) -> bool {
        self.use_prior
    }

    pub fn sigma_squared(&self) -> f64 {
        self.sigma_squared
    }

    pub fn history(&self) -> Option<String> {
        self.history.clone()
    }

    pub fn output_prob_history(&self) -> Option<String> {
        self.output_prob_history.clone()
    }
}

/// Newton's method for the Gaussian prior GIS update.
///
/// Reproduces VB6 MyMaxEnt.frm:DeltaUsingPrior.
///
/// Solves (Goodman 2002, p. 12):
///   0 = expected * exp(delta * slowing_factor) + (weight + delta) / sigma_squared - observed
///
/// Iterates until |function_value| < 1e-5 or up to 100,000 iterations.
fn delta_using_prior(expected: f64, observed: f64, weight: f64, slowing_factor: f64, sigma_squared: f64) -> f64 {
    let mut delta = 0.0f64;
    for _ in 0..100_000 {
        let f = expected * (delta * slowing_factor).exp() + (weight + delta) / sigma_squared - observed;
        let df = expected * slowing_factor * (delta * slowing_factor).exp() + 1.0 / sigma_squared;
        if df == 0.0 {
            break;
        }
        delta -= f / df;
        if f.abs() < 1e-5 {
            break;
        }
    }
    delta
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
    pub fn run_maxent(&self, opts: &crate::MaxEntOptions) -> MaxEntResult {
        // The chunked runner is the single implementation of the GIS loop;
        // the batch path just runs it to completion.
        let mut runner = MaxEntRunner::from_parts(self.clone(), opts);
        while !runner.run_chunk(usize::MAX) {}
        runner.take_result()
    }

    /// Calculate softmax predicted probabilities for all forms/candidates.
    fn calculate_predicted_probs(&self, weights: &[f64]) -> Vec<Vec<f64>> {
        let nc = weights.len();
        self.forms.iter().map(|form| {
            let e_harmonies: Vec<f64> = form.candidates.iter().map(|cand| {
                let harmony: f64 = (0..nc)
                    .map(|c| weights[c] * cand.violations[c] as f64)
                    .sum();
                let eh = (-harmony).exp();
                // Treat NaN/overflow as 0
                if eh.is_finite() { eh } else { 0.0 }
            }).collect();

            let z: f64 = e_harmonies.iter().sum();
            let z = if z > 0.0 { z } else { 1e-300 };
            e_harmonies.iter().map(|&eh| eh / z).collect()
        }).collect()
    }

    /// Calculate log probability of the training data.
    fn calculate_log_prob(&self, _weights: &[f64], predicted_probs: &[Vec<f64>]) -> f64 {
        let mut log_prob = 0.0f64;
        for (form_idx, form) in self.forms.iter().enumerate() {
            for (cand_idx, cand) in form.candidates.iter().enumerate() {
                if cand.frequency > 0.0 {
                    let prob = predicted_probs[form_idx][cand_idx];
                    if prob > 0.0 {
                        log_prob += cand.frequency * prob.ln();
                    }
                }
            }
        }
        log_prob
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
    weight_min: f64,
    weight_max: f64,
    use_prior: bool,
    sigma_squared: f64,

    // ── Pre-computed ──────────────────────────────────────────────────────────
    total_freq_per_form: Vec<f64>,
    observed: Vec<f64>,
    slowing_factor: f64,

    // ── Mutable state ─────────────────────────────────────────────────────────
    weights: Vec<f64>,
    current_iter: usize,

    // ── History buffers ───────────────────────────────────────────────────────
    history_buf: Option<String>,
    output_prob_history_buf: Option<String>,

    // ── Final result ───────────────────────────────────────────────────────────
    result: Option<MaxEntResult>,
    learning_start: chrono::DateTime<chrono::Utc>,
}

impl Tableau {
    /// Reject inputs where VB6 MaxEnt hits `Stop`.
    ///
    /// `CalculateExpectedViolations` stops when a constraint's expected violations are
    /// exactly zero (`MyMaxEnt.frm:1134`). With all weights finite every candidate has
    /// positive probability, so that happens exactly when no candidate of any attested
    /// input violates the constraint. (Rust previously skipped such constraints.)
    pub(crate) fn validate_maxent_options(&self, opts: &crate::MaxEntOptions) -> Result<(), OtError> {
        if opts.iterations == 0 {
            return Ok(());
        }
        let attested = || self.forms.iter().filter(|f| f.candidates.iter().any(|c| c.frequency > 0.0));
        for (c_idx, constraint) in self.constraints.iter().enumerate() {
            let violated = attested().any(|f| f.candidates.iter().any(|c| c.violations[c_idx] > 0));
            if !violated {
                return Err(OtError::MaxEntZeroExpectedViolations { constraint: constraint.abbrev() });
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

        let total_freq_per_form: Vec<f64> = tableau.forms.iter()
            .map(|form| form.candidates.iter().map(|c| c.frequency).sum())
            .collect();

        let mut observed = vec![0.0f64; nc];
        for form in &tableau.forms {
            for cand in &form.candidates {
                let freq = cand.frequency;
                for (c_idx, obs) in observed.iter_mut().enumerate() {
                    *obs += freq * cand.violations[c_idx] as f64;
                }
            }
        }
        for obs in &mut observed {
            if *obs == 0.0 { *obs = 1e-9; }
        }

        let mut slowing_factor = 1.0f64;
        for form in &tableau.forms {
            for cand in &form.candidates {
                let total: f64 = cand.violations.iter().map(|&v| v as f64).sum();
                if total > slowing_factor { slowing_factor = total; }
            }
        }

        let weights = vec![0.0f64; nc];

        let history_buf = if opts.generate_history {
            use std::fmt::Write;
            let mut header = String::new();
            for c in &tableau.constraints {
                header.push('\t');
                header.push_str(&c.abbrev());
            }
            header.push('\n');
            // Row 0: initial weights (all zeros)
            let mut row = String::from("0");
            for w in &weights {
                write!(row, "\t{w:.4}").unwrap();
            }
            row.push('\n');
            Some(header + &row)
        } else {
            None
        };

        let output_prob_history_buf = if opts.generate_output_prob_history {
            let mut header = String::new();
            for (form_idx, form) in tableau.forms.iter().enumerate() {
                if form_idx > 0 { header.push('\t'); }
                header.push_str(&form.input);
                for cand in &form.candidates {
                    header.push('\t');
                    header.push_str(&cand.form);
                }
            }
            header.push('\n');
            Some(header)
        } else {
            None
        };

        MaxEntRunner {
            total_iterations: opts.iterations,
            weight_min: opts.weight_min,
            weight_max: opts.weight_max,
            use_prior: opts.use_prior,
            sigma_squared: opts.sigma_squared,
            total_freq_per_form,
            observed,
            slowing_factor,
            weights,
            current_iter: 0,
            history_buf,
            output_prob_history_buf,
            result: None,
            learning_start: chrono::Utc::now(),
            tableau,
        }
    }
}

#[wasm_bindgen]
impl MaxEntRunner {

    /// Advance up to `max_iters` GIS iterations. Returns true when complete.
    pub fn run_chunk(&mut self, max_iters: usize) -> bool {
        let nc = self.weights.len();
        let mut work_done = 0;

        while work_done < max_iters && self.current_iter < self.total_iterations {
            self.current_iter += 1;
            let iter_num = self.current_iter;

            let predicted = self.tableau.calculate_predicted_probs(&self.weights);

            if let Some(ref mut buf) = self.output_prob_history_buf {
                use std::fmt::Write;
                for (form_idx, form) in self.tableau.forms.iter().enumerate() {
                    write!(buf, "{iter_num}\t").unwrap();
                    for (cand_idx, _) in form.candidates.iter().enumerate() {
                        write!(buf, "\t{}", predicted[form_idx][cand_idx]).unwrap();
                    }
                }
                buf.push('\n');
            }

            let mut expected = vec![0.0f64; nc];
            for (form_idx, form) in self.tableau.forms.iter().enumerate() {
                let total_freq = self.total_freq_per_form[form_idx];
                for (cand_idx, cand) in form.candidates.iter().enumerate() {
                    let pred_prob = predicted[form_idx][cand_idx];
                    for (c_idx, exp) in expected.iter_mut().enumerate() {
                        *exp += total_freq * pred_prob * cand.violations[c_idx] as f64;
                    }
                }
            }

            for (c_idx, w) in self.weights.iter_mut().enumerate() {
                if self.use_prior {
                    let delta = delta_using_prior(
                        expected[c_idx], self.observed[c_idx], *w,
                        self.slowing_factor, self.sigma_squared,
                    );
                    *w = (*w - delta / 1000.0).clamp(self.weight_min, self.weight_max);
                } else {
                    if expected[c_idx] <= 0.0 { continue; }
                    let delta = (self.observed[c_idx] / expected[c_idx]).ln() / self.slowing_factor;
                    *w = (*w - delta).clamp(self.weight_min, self.weight_max);
                }
            }

            if let Some(ref mut buf) = self.history_buf {
                use std::fmt::Write;
                write!(buf, "{iter_num}").unwrap();
                for w in &self.weights {
                    write!(buf, "\t{w:.4}").unwrap();
                }
                buf.push('\n');
            }

            work_done += 1;
        }

        if self.current_iter >= self.total_iterations {
            self.finalize();
            true
        } else {
            false
        }
    }

    /// Progress as [completed, total].
    pub fn progress(&self) -> Vec<f64> {
        vec![self.current_iter as f64, self.total_iterations as f64]
    }

    /// Extract the final MaxEntResult. Only valid after `run_chunk` returns true.
    pub fn take_result(&mut self) -> MaxEntResult {
        self.result.take().expect("MaxEntRunner: take_result called before completion")
    }
}

impl crate::learning::runner::ChunkedRunner for MaxEntRunner {
    fn run_chunk(&mut self, max_work: usize) -> Result<bool, crate::error::OtError> {
        Ok(MaxEntRunner::run_chunk(self, max_work))
    }
    fn progress(&self) -> [f64; 2] {
        let p = MaxEntRunner::progress(self);
        [p[0], p[1]]
    }
}

impl MaxEntRunner {
    fn finalize(&mut self) {
        let predicted_probs = self.tableau.calculate_predicted_probs(&self.weights);
        let log_prob = self.tableau.calculate_log_prob(&self.weights, &predicted_probs);
        crate::ot_log!("MaxEnt DONE: log_prob = {:.6} after {} iterations", log_prob, self.total_iterations);
        self.result = Some(MaxEntResult {
            weights: self.weights.clone(),
            predicted_probs,
            log_prob,
            iterations: self.total_iterations,
            use_prior: self.use_prior,
            sigma_squared: self.sigma_squared,
            history: self.history_buf.take(),
            output_prob_history: self.output_prob_history_buf.take(),
            learning_time_secs: (chrono::Utc::now() - self.learning_start).num_milliseconds() as f64 / 1000.0,
        });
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
        let result = tableau.run_maxent(&crate::MaxEntOptions { iterations: 100, ..Default::default() });

        // After 100 iterations, markedness weights should be higher than faithfulness
        // (the data has only markedness violations causing losers)
        let w_noons = result.get_weight(0); // *No Onset
        let w_coda = result.get_weight(1);  // *Coda
        let w_max = result.get_weight(2);   // Max
        let w_dep = result.get_weight(3);   // Dep

        println!("*NoOns: {:.4}, *Coda: {:.4}, Max: {:.4}, Dep: {:.4}", w_noons, w_coda, w_max, w_dep);
        println!("Log prob: {:.4}", result.log_prob());

        // Markedness constraints should have nonzero weight (they're violated by losers)
        assert!(w_noons > 0.0 || w_coda > 0.0, "At least one markedness constraint should have weight > 0");

        // Log prob should be finite and negative
        assert!(result.log_prob().is_finite(), "Log prob should be finite");
        assert!(result.log_prob() < 0.0, "Log prob should be negative");
    }

    #[test]
    fn test_maxent_uses_fractional_frequencies() {
        let text = "\t\t\tC1\tC2\n\t\t\tC1\tC2\nin\ta\t0.6\t1\t0\n\tb\t0.2\t0\t1\n";
        let tableau = Tableau::parse(text).unwrap();
        let result = tableau.run_maxent(&crate::MaxEntOptions { iterations: 50, ..Default::default() });
        // Fractional frequencies must not be zeroed: the more frequent candidate wins.
        assert!(result.get_predicted_prob(0, 0) > 0.6, "got {}", result.get_predicted_prob(0, 0));
    }

    #[test]
    fn test_maxent_predicted_probs_sum_to_one() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let result = tableau.run_maxent(&crate::MaxEntOptions { iterations: 10, ..Default::default() });

        // For each input form, predicted probabilities should sum to 1
        let form_count = tableau.form_count();
        for form_idx in 0..form_count {
            let form = tableau.get_form(form_idx).unwrap();
            let total: f64 = (0..form.candidate_count())
                .map(|c_idx| result.get_predicted_prob(form_idx, c_idx))
                .sum();
            assert!(
                (total - 1.0).abs() < 1e-9,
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
        let result = tableau.run_maxent(&crate::MaxEntOptions {
            iterations: 100, weight_min: 1.0, weight_max: 10.0, ..Default::default()
        });

        let nc = tableau.constraint_count();
        for c_idx in 0..nc {
            let w = result.get_weight(c_idx);
            assert!(w >= 1.0, "Weight {} should be >= min 1.0, got {}", c_idx, w);
            assert!(w <= 10.0, "Weight {} should be <= max 10.0, got {}", c_idx, w);
        }
    }

    #[test]
    fn test_maxent_gaussian_prior_runs() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        // With sigma_squared=1.0, the prior term is enabled; results should still be finite
        let result = tableau.run_maxent(&crate::MaxEntOptions {
            iterations: 10, use_prior: true, ..Default::default()
        });

        let nc = tableau.constraint_count();
        for c_idx in 0..nc {
            let w = result.get_weight(c_idx);
            assert!(w.is_finite(), "Weight {} should be finite with prior", c_idx);
            assert!(w >= 0.0, "Weight {} should be >= 0", c_idx);
        }
        assert!(result.log_prob().is_finite(), "Log prob should be finite with prior");
        assert!(result.use_prior(), "use_prior() should return true");
        assert_eq!(result.sigma_squared(), 1.0, "sigma_squared() should return 1.0");
    }

    #[test]
    fn test_maxent_gaussian_prior_shrinks_weights() {
        // Non-VB6 option (VB6 hardcodes the prior off): a Gaussian prior pulls weights
        // toward zero, and a tighter prior (smaller sigma^2) shrinks them more.
        let tableau = Tableau::parse(&load_tiny_example()).unwrap();
        let total_weight = |use_prior: bool, sigma_squared: f64| -> f64 {
            let result = tableau.run_maxent(&crate::MaxEntOptions {
                iterations: 100, use_prior, sigma_squared, ..Default::default()
            });
            (0..tableau.constraint_count()).map(|c| result.get_weight(c)).sum()
        };
        let none = total_weight(false, 1.0);
        let tight = total_weight(true, 1.0);
        let loose = total_weight(true, 10.0);
        assert!(tight < loose && loose < none,
            "expected prior shrinkage: sigma^2=1 ({tight}) < sigma^2=10 ({loose}) < no prior ({none})");
    }

    #[test]
    fn test_maxent_history_generation() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();

        // Without history
        let result = tableau.run_maxent(&crate::MaxEntOptions { iterations: 10, ..Default::default() });
        assert!(result.history().is_none(), "history should be None when not requested");

        // With history
        let result = tableau.run_maxent(&crate::MaxEntOptions {
            iterations: 10, generate_history: true, ..Default::default()
        });
        let history = result.history().expect("history should be Some when generate_history=true");
        let lines: Vec<&str> = history.lines().collect();

        // Header: leading tab + constraint abbreviations
        assert!(lines[0].starts_with('\t'), "header should start with a tab");
        let nc = tableau.constraint_count();
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        // First col is empty (leading tab), then nc constraint names
        assert_eq!(header_cols.len(), nc + 1, "header should have leading-tab + {} constraints", nc);

        // iterations=10 → row 0 (initial) + 10 iteration rows = 11 data rows + 1 header = 12 lines
        assert_eq!(lines.len(), 12, "should have header + initial + 10 iteration rows");

        // Row 0 should be initial weights (all zeros)
        assert!(lines[1].starts_with("0\t"), "first data row should be iteration 0");

        // Last row should be iteration 10
        assert!(lines[11].starts_with("10\t"), "last data row should be iteration 10");
    }

    #[test]
    fn test_maxent_output_prob_history() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();

        // Disabled: should be None
        let result = tableau.run_maxent(&crate::MaxEntOptions { iterations: 10, ..Default::default() });
        assert!(result.output_prob_history().is_none(), "should be None when disabled");

        // Enabled: should have header + 10 data rows
        let result = tableau.run_maxent(&crate::MaxEntOptions {
            iterations: 10, generate_output_prob_history: true, ..Default::default()
        });
        let history = result.output_prob_history().expect("should be Some when enabled");
        let lines: Vec<&str> = history.lines().collect();

        // Header should contain input form names
        let header = lines[0];
        for form in &tableau.forms {
            assert!(header.contains(&form.input), "header should contain input '{}'", form.input);
        }

        // Data row count == iterations
        assert_eq!(lines.len() - 1, 10, "should have exactly 10 data rows (one per iteration)");

        // First data row should start with "1\t" (no initial row, unlike weight history)
        assert!(lines[1].starts_with("1\t"), "first data row should be iteration 1");

        // Last data row should start with "10\t"
        assert!(lines[10].starts_with("10\t"), "last data row should be iteration 10");
    }

    /// VB6 crash site: zero expected violations (`MyMaxEnt.frm:1134`).
    #[test]
    fn test_never_violated_constraint_is_an_error() {
        let text = "\t\t\tC1\tC2\n\t\t\tC1\tC2\nx\tA\t7\t1\t\n\tB\t3\t1\t\n";
        let opts = crate::MaxEntOptions { iterations: 5, ..Default::default() };
        let err = super::MaxEntRunner::new(text, &opts).err().unwrap();
        assert_eq!(err.code(), "maxent_zero_expected_violations");
        assert!(err.to_string().contains("C2"));
        // No iterations, no CalculateExpectedViolations, no Stop.
        let no_iterations = crate::MaxEntOptions { iterations: 0, ..Default::default() };
        assert!(super::MaxEntRunner::new(text, &no_iterations).is_ok());
    }
}
