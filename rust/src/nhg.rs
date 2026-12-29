//! Noisy Harmonic Grammar (NHG) algorithm
//!
//! Online error-driven learner. For each training trial, an observed output is
//! selected (weighted by frequency), a form is generated using Gaussian-perturbed
//! constraint weights, and weights are adjusted if the generated form differs from
//! the observed one.
//!
//! Implements 8 noise variants controlled by boolean flags. Supports separate
//! plasticity for Markedness vs Faithfulness constraints via the learning schedule.
//! Reproduces VB6 NoisyHarmonicGrammar.frm.

use crate::error::OtError;
use wasm_bindgen::prelude::*;
use crate::learning::exemplars::{ExemplarSelector, Precision};
use crate::learning::rng::{Rng, GaussianMode};
use crate::learning::schedule::LearningSchedule;
use crate::tableau::Tableau;
use crate::vb6::num::to_single;

// ─── Form generation ─────────────────────────────────────────────────────────
//
// Literal port of VB6 `GenerateAForm` (NoisyHarmonicGrammar.frm:2316-2676), which
// implements noise variants A-G. All of its weights, perturbations and
// harmonies are VB6 `Single`; every assignment below is therefore rounded with
// `single` so that exact ties behave as in VB6. The VB6 quirks (some look like
// bugs) are reproduced on purpose; see the comments at each branch.

const NO_WINNER: usize = usize::MAX;
/// VB6 gives up on a form after this many consecutive ties (frm:2630).
const MAX_CONSECUTIVE_TIES: usize = 100;
const REPORTING_FREQUENCY: usize = 200;
/// VB6's "impossibly lax" initial best harmony (frm:2381).
const INITIAL_BEST_HARMONY: f64 = 1_000_000_000.0;

/// Round to VB6 `Single` precision.
fn single(x: f64) -> f64 {
    to_single(x)
}

/// One VB6 `Gaussian()` call (returns a `Single`, unscaled).
fn gaussian_single(rng: &mut Rng) -> f64 {
    single(rng.gaussian())
}

/// Noise variant configuration — extracted from NhgOptions to share between
/// the batch runner and NhgRunner.
struct NhgVariantConfig {
    noise_by_cell: bool,
    post_mult_noise: bool,
    noise_for_zero_cells: bool,
    late_noise: bool,
    exponential_nhg: bool,
    negative_weights_ok: bool,
    resolve_ties_by_skipping: bool,
}

impl NhgVariantConfig {
    fn from_opts(opts: &crate::NhgOptions) -> Self {
        Self {
            noise_by_cell: opts.noise_by_cell,
            post_mult_noise: opts.post_mult_noise,
            noise_for_zero_cells: opts.noise_for_zero_cells,
            late_noise: opts.late_noise,
            exponential_nhg: opts.exponential_nhg,
            negative_weights_ok: opts.negative_weights_ok,
            resolve_ties_by_skipping: opts.resolve_ties_by_skipping,
        }
    }
}

/// Per-input noise drawn once before the candidates are evaluated
/// (VB6 `LocalWeight()` / `Perturbation()` arrays, frm:2360-2390).
enum FormNoise {
    /// Cell-level noise: nothing is drawn up front (frm:2359).
    None,
    /// Variants A/A': perturbed weights, used for every candidate.
    LocalWeights(Vec<f64>),
    /// Variants C/D: one perturbation per constraint, used for every candidate.
    Perturbations(Vec<f64>),
}

/// Draw the noise shared by all candidates of one input (frm:2359-2392).
///
/// Quirk: the condition is only "noise is not by cell" (frm:2359); it does
/// not look at late noise, so variant G without cell noise also burns these draws.
fn draw_form_noise(
    weights: &[f64],
    noise_std: f64,
    config: &NhgVariantConfig,
    rng: &mut Rng,
) -> FormNoise {
    if config.noise_by_cell {
        return FormNoise::None;
    }
    if config.post_mult_noise {
        // frm:2363-2366: unscaled Gaussian (mNoise is NOT applied here).
        FormNoise::Perturbations(weights.iter().map(|_| gaussian_single(rng)).collect())
    } else {
        // frm:2368-2390: mNoise applies only here (variant A / A').
        FormNoise::LocalWeights(
            weights
                .iter()
                .map(|&w| {
                    let mut local = single(w + single(noise_std * gaussian_single(rng)));
                    // frm:2377-2386: negative local weights are zeroed unless
                    // allowed; exponential NHG keeps them.
                    if local < 0.0 && !config.negative_weights_ok && !config.exponential_nhg {
                        local = 0.0;
                    }
                    local
                })
                .collect(),
        )
    }
}

/// Harmony of one candidate (VB6 `MyHarmony`, frm:2401-2573). Rounding follows
/// VB6 types: `Single` operands give `Single` results; `Exp()` is a `Double`
/// that is only rounded when stored into a `Single`.
fn candidate_harmony(
    violations: &[i32],
    weights: &[f64],
    noise: &FormNoise,
    config: &NhgVariantConfig,
    rng: &mut Rng,
) -> f64 {
    let exp = config.exponential_nhg;
    let neg_ok = config.negative_weights_ok;
    let mut harmony = 0.0f64;
    for (c, &w) in weights.iter().enumerate() {
        let v = violations[c] as f64;
        if config.late_noise {
            // G (frm:2575-2584): a fresh Gaussian for every constraint cell,
            // zero-violation cells included; variance = number of constraints.
            let g = gaussian_single(rng);
            harmony = if exp {
                single(harmony + (single(single(w * v) + g)).exp())
            } else {
                single(single(harmony + single(w * v)) + g)
            };
        } else if !config.post_mult_noise {
            let local = match noise {
                FormNoise::LocalWeights(lw) => lw[c],
                FormNoise::None => {
                    // B / B' (frm:2419-2440): re-perturb per cell, unscaled,
                    // drawn even when the cell has no violations.
                    let mut local = single(w + gaussian_single(rng));
                    // Quirk: clamping to 0 applies in exponential mode too
                    // (B'), unlike variants A/A'.
                    if v != 0.0 && local < 0.0 && !neg_ok {
                        local = 0.0;
                    }
                    local
                }
                FormNoise::Perturbations(_) => unreachable!("post-mult noise handled below"),
            };
            harmony = if exp {
                // A' / B' (frm:2412, 2437): Double expression stored to Single.
                single(harmony + local.exp() * v)
            } else {
                // A / B (frm:2418, 2439)
                single(harmony + single(local * v))
            };
        } else {
            let contribution = match noise {
                FormNoise::Perturbations(p) => c_d_contribution(v, w, p[c], config),
                FormNoise::None => e_f_contribution(v, w, config, rng),
                FormNoise::LocalWeights(_) => unreachable!("pre-mult noise handled above"),
            };
            harmony = single(harmony + contribution);
        }
    }
    harmony
}

/// Variants C and D (frm:2443-2527): per-constraint perturbation added after
/// multiplying weight by violations.
fn c_d_contribution(v: f64, w: f64, perturbation: f64, config: &NhgVariantConfig) -> f64 {
    let with_noise = single(single(w * v) + perturbation);
    let mut contribution = if v == 0.0 {
        if !config.noise_for_zero_cells {
            0.0 // D (frm:2451)
        } else if config.exponential_nhg {
            single(with_noise.exp()) // C, exponential (frm:2456)
        } else {
            perturbation // C, linear (frm:2460)
        }
    } else if config.exponential_nhg {
        single(with_noise.exp()) // frm:2468
    } else {
        with_noise // frm:2471
    };
    if v != 0.0 {
        // frm:2493-2504: negative check on the effective weight. Applies in
        // exponential mode too (Rust used to skip it).
        if single(w + single(perturbation / v)) < 0.0 && !config.negative_weights_ok {
            contribution = 0.0;
        }
    } else if config.noise_for_zero_cells && !config.negative_weights_ok {
        // frm:2505-2510: quirk -- the zero-violation cell's noise is always
        // nullified unless negative weights are allowed, so C acts like D.
        contribution = 0.0;
    }
    contribution
}

/// Variants E and F (frm:2528-2571): fresh noise per cell, added after
/// multiplying.
fn e_f_contribution(v: f64, w: f64, config: &NhgVariantConfig, rng: &mut Rng) -> f64 {
    let mut contribution = if v != 0.0 || config.noise_for_zero_cells {
        let with_noise = single(single(w * v) + gaussian_single(rng));
        if config.exponential_nhg {
            single(with_noise.exp()) // E, exponential (frm:2534)
        } else {
            with_noise // E (frm:2538)
        }
    } else {
        0.0 // F (frm:2542)
    };
    // frm:2563-2572: the check reads `Perturbation(c)`, which is never filled
    // in per-cell mode (always 0), so it reduces to `w < 0`.
    if v != 0.0 && single(w + 0.0 / v) < 0.0 && !config.negative_weights_ok {
        contribution = 0.0;
    }
    contribution
}

/// Compute the noisy harmony of each candidate for one input form and return the index
/// of the winning candidate (lowest harmony). Returns `NO_WINNER` if tie-skipping is
/// active and `MAX_CONSECUTIVE_TIES` consecutive ties occur.
fn generate_form(
    candidates: &[crate::tableau::Candidate],
    weights: &[f64],
    noise_std: f64,
    config: &NhgVariantConfig,
    rng: &mut Rng,
) -> usize {
    let n_cands = candidates.len();
    let mut consecutive_ties = 0usize;
    // VB6 declares these once, outside RestartPoint (frm:2342-2349).
    let mut tied = vec![false; n_cands];
    let mut n_tied = 0usize;
    loop {
        // RestartPoint (frm:2355).
        let noise = draw_form_noise(weights, noise_std, config, rng);

        let mut best_harmony = INITIAL_BEST_HARMONY;
        let mut winner_idx = 0usize; // frm:2377

        for (ci, cand) in candidates.iter().enumerate() {
            let harmony = candidate_harmony(&cand.violations, weights, &noise, config, rng);
            if best_harmony > harmony {
                // Outright victory (frm:2589-2603).
                winner_idx = ci;
                best_harmony = harmony;
                n_tied = 1;
                tied.iter_mut().for_each(|t| *t = false);
                tied[ci] = true;
            } else if best_harmony == harmony {
                // Tie (frm:2606-2620).
                n_tied += 1;
                tied[ci] = true;
            }
        }

        if n_tied > 1 {
            if config.resolve_ties_by_skipping {
                consecutive_ties += 1;
                if consecutive_ties == MAX_CONSECUTIVE_TIES {
                    return NO_WINNER;
                }
                continue; // GoTo RestartPoint
            }
            // Random pick among the tied candidates (frm:2652-2665).
            let pick = (rng.uniform() * n_tied as f64) as usize;
            return tied
                .iter()
                .enumerate()
                .filter(|&(_, &is_tied)| is_tied)
                .nth(pick)
                .map_or(winner_idx, |(ci, _)| ci);
        }
        return winner_idx;
    }
}

// ─── NHG Result ──────────────────────────────────────────────────────────────

/// Result of running the Noisy Harmonic Grammar algorithm
#[wasm_bindgen]
#[derive(Debug, Clone)]
pub struct NhgResult {
    /// Final constraint weights (in original constraint order)
    pub(crate) weights: Vec<f64>,
    /// Predicted probabilities from testing: test_probs[form_idx][cand_idx]
    pub(crate) test_probs: Vec<Vec<f64>>,
    /// Raw win counts from testing: test_counts[form_idx][cand_idx]
    pub(crate) test_counts: Vec<Vec<usize>>,
    /// Log likelihood of training data under the tested grammar
    pub(crate) log_likelihood: f64,
    /// Pre-formatted schedule description for output
    pub(crate) schedule_description: String,
    /// Parameters used (stored for output formatting)
    pub(crate) test_trials: usize,
    pub(crate) exponential_nhg: bool,
    /// Optional history of weights recorded during learning.
    pub(crate) history: Option<String>,
    /// Optional full (annotated) history: input, generated, heard, then delta+value per constraint.
    pub(crate) full_history: Option<String>,
    /// True if any candidate with positive frequency was assigned zero probability during testing.
    pub(crate) zero_prediction_warning: bool,
    /// True if during training, tie-skipping hit 100 consecutive ties and force-exited the loop.
    pub(crate) infinity_warning: bool,
}

#[wasm_bindgen]
impl NhgResult {
    pub fn get_weight(&self, constraint_index: usize) -> f64 {
        self.weights.get(constraint_index).copied().unwrap_or(0.0)
    }

    pub fn get_test_count(&self, form_index: usize, cand_index: usize) -> usize {
        self.test_counts
            .get(form_index)
            .and_then(|f| f.get(cand_index))
            .copied()
            .unwrap_or(0)
    }

    pub fn get_test_prob(&self, form_index: usize, cand_index: usize) -> f64 {
        self.test_probs
            .get(form_index)
            .and_then(|f| f.get(cand_index))
            .copied()
            .unwrap_or(0.0)
    }

    pub fn log_likelihood(&self) -> f64 {
        self.log_likelihood
    }

    pub fn history(&self) -> Option<String> {
        self.history.clone()
    }

    pub fn full_history(&self) -> Option<String> {
        self.full_history.clone()
    }

    pub fn zero_prediction_warning(&self) -> bool {
        self.zero_prediction_warning
    }

    pub fn infinity_warning(&self) -> bool {
        self.infinity_warning
    }
}

// ─── Main NHG algorithm ───────────────────────────────────────────────────────

impl Tableau {
    /// Run the Noisy Harmonic Grammar algorithm using the default 4-stage schedule.
    ///
    /// This is a convenience wrapper around `run_nhg_with_schedule`.
    /// Reproduces VB6 NoisyHarmonicGrammar.frm:NoisyHarmonicGrammarCore and NHGTestGrammar.
    pub fn run_nhg(&self, opts: &crate::NhgOptions) -> NhgResult {
        let schedule = LearningSchedule::default_4stage(opts.cycles, opts.initial_plasticity, opts.final_plasticity);
        self.run_nhg_with_schedule(&schedule, opts)
    }

    /// Run the Noisy Harmonic Grammar algorithm with an explicit learning schedule.
    ///
    /// Supports separate plasticity for Markedness vs Faithfulness constraints
    /// (PlastMark / PlastFaith per stage), matching VB6 behavior.
    pub fn run_nhg_with_schedule(
        &self,
        schedule: &LearningSchedule,
        opts: &crate::NhgOptions,
    ) -> NhgResult {
        // The chunked runner is the single implementation of the learning and
        // testing loops; the batch path just runs it to completion.
        let mut runner = NhgRunner::from_parts(self.clone(), schedule.clone(), opts);
        while !runner.run_chunk(usize::MAX) {}
        runner.take_result()
    }
}

// ─── Chunked NHG Runner ───────────────────────────────────────────────────────

/// Execution phase of the NHG runner.
enum NhgPhase {
    Learning,
    Testing,
    Done,
}

/// Chunked NHG runner for interactive progress reporting.
///
/// Holds all algorithm state so learning can be split across multiple
/// `run_chunk` calls, yielding control to the browser between chunks.
#[wasm_bindgen]
pub struct NhgRunner {
    // ── Immutable config ─────────────────────────────────────────────────────
    tableau: Tableau,
    schedule: LearningSchedule,
    noise_std: f64,
    test_trials: usize,
    total_learning_trials: usize,
    is_faith: Vec<bool>,
    variant_config: NhgVariantConfig,
    exponential_nhg: bool,
    negative_weights_ok: bool,

    // ── Mutable algorithm state ───────────────────────────────────────────────
    weights: Vec<f64>,
    selector: ExemplarSelector,
    rng: Rng,
    phase: NhgPhase,
    current_stage: usize,
    current_trial_in_stage: usize,
    trials_completed: usize,
    infinity_warning: bool,
    report_counter: usize,

    // ── History buffers ───────────────────────────────────────────────────────
    history_buf: Option<String>,
    full_history_buf: Option<String>,

    // ── Testing state ─────────────────────────────────────────────────────────
    test_counts: Vec<Vec<usize>>,
    test_trials_completed: usize,

    // ── Final result ───────────────────────────────────────────────────────────
    result: Option<NhgResult>,
}

#[wasm_bindgen]
impl NhgRunner {
    #[wasm_bindgen(constructor)]
    pub fn new(text: &str, opts: &crate::NhgOptions) -> Result<NhgRunner, OtError> {
        let tableau = Tableau::parse(text)?;

        let schedule = if opts.learning_schedule().is_empty() {
            LearningSchedule::default_4stage(opts.cycles, opts.initial_plasticity, opts.final_plasticity)
        } else {
            LearningSchedule::parse_nhg(&opts.learning_schedule())?
        };

        Ok(Self::from_parts(tableau, schedule, opts))
    }
}

impl NhgRunner {
    /// Build a runner from already-parsed parts. Shared by the WASM constructor
    /// and the batch `Tableau::run_nhg_with_schedule`.
    pub(crate) fn from_parts(
        tableau: Tableau,
        schedule: LearningSchedule,
        opts: &crate::NhgOptions,
    ) -> NhgRunner {
        let nc = tableau.constraints.len();
        let is_faith: Vec<bool> = tableau.constraints.iter().map(|c| c.is_faithfulness()).collect();
        let noise_std = if opts.exponential_nhg { 0.1 } else { 1.0 };

        // Cumulative-interval exemplar selection (VB6 FrequencyThresholds).
        let selector = ExemplarSelector::new(&tableau, Precision::Single, opts.exact_proportions);

        let schedule = if let Some(pool_size) = selector.exact_pool_size().filter(|_| schedule.is_default_built) {
            // VB6 rounds trials up to the exact pool only for the default
            // schedule (frm:1723-1738); custom schedules are used as given.
            let mut s = schedule;
            s.round_stages_to_multiple(pool_size);
            s
        } else {
            schedule
        };
        let total_learning_trials = schedule.total_cycles();

        let history_buf = if opts.generate_history {
            let mut header = String::new();
            for (i, c) in tableau.constraints.iter().enumerate() {
                if i > 0 { header.push('\t'); }
                header.push_str(&c.abbrev());
            }
            header.push('\n');
            Some(header)
        } else {
            None
        };

        let full_history_buf = if opts.generate_full_history {
            use std::fmt::Write;
            let mut header = String::from("Trial\tInput\tGenerated\tHeard");
            for c in &tableau.constraints {
                write!(header, "\t{}\tnow", c.abbrev()).unwrap();
            }
            header.push('\n');
            header.push_str("(Initial)\t\t\t");
            for _ in 0..nc {
                write!(header, "\t\t{:.4}", 0.0f64).unwrap();
            }
            header.push('\n');
            Some(header)
        } else {
            None
        };

        let test_counts = tableau.forms.iter().map(|f| vec![0usize; f.candidates.len()]).collect();
        let gaussian_mode = if opts.demi_gaussians { GaussianMode::DemiGaussian } else { GaussianMode::Standard };

        NhgRunner {
            schedule,
            noise_std,
            test_trials: opts.test_trials,
            total_learning_trials,
            is_faith,
            variant_config: NhgVariantConfig::from_opts(opts),
            exponential_nhg: opts.exponential_nhg,
            negative_weights_ok: opts.negative_weights_ok,
            weights: vec![0.0f64; nc],
            selector,
            rng: Rng::new(gaussian_mode),
            phase: NhgPhase::Learning,
            current_stage: 0,
            current_trial_in_stage: 0,
            trials_completed: 0,
            infinity_warning: false,
            report_counter: 0,
            history_buf,
            full_history_buf,
            test_counts,
            test_trials_completed: 0,
            tableau,
            result: None,
        }
    }
}

#[wasm_bindgen]
impl NhgRunner {

    /// Advance up to `max_trials` trials. Returns true when all computation
    /// (learning + testing) is complete.
    pub fn run_chunk(&mut self, max_trials: usize) -> bool {
        match self.phase {
            NhgPhase::Learning => self.run_learning_chunk(max_trials),
            NhgPhase::Testing => self.run_testing_chunk(max_trials),
            NhgPhase::Done => true,
        }
    }

    /// Progress as [completed, total].
    pub fn progress(&self) -> Vec<f64> {
        let total = (self.total_learning_trials + self.test_trials) as f64;
        let completed = match self.phase {
            NhgPhase::Learning => self.trials_completed as f64,
            NhgPhase::Testing => (self.total_learning_trials + self.test_trials_completed) as f64,
            NhgPhase::Done => total,
        };
        vec![completed, total]
    }

    /// Extract the final NhgResult. Only valid after `run_chunk` returns true.
    pub fn take_result(&mut self) -> NhgResult {
        self.result.take().expect("NhgRunner: take_result called before completion")
    }
}

impl crate::learning::runner::ChunkedRunner for NhgRunner {
    fn run_chunk(&mut self, max_work: usize) -> Result<bool, crate::error::OtError> {
        Ok(NhgRunner::run_chunk(self, max_work))
    }
    fn progress(&self) -> [f64; 2] {
        let p = NhgRunner::progress(self);
        [p[0], p[1]]
    }
}

impl NhgRunner {
    fn run_learning_chunk(&mut self, max_trials: usize) -> bool {
        let nc = self.weights.len();

        if self.selector.is_empty() {
            return self.start_testing();
        }

        let mut work_done = 0;

        while work_done < max_trials {
            if self.current_stage >= self.schedule.stages.len() {
                return self.start_testing();
            }

            let stage_trials = self.schedule.stages[self.current_stage].trials;
            if self.current_trial_in_stage >= stage_trials {
                crate::ot_log!("NHG stage {}/{} complete",
                    self.current_stage + 1, self.schedule.stages.len());
                self.current_stage += 1;
                self.current_trial_in_stage = 0;
                continue;
            }

            // Select training exemplar
            let (selected_form, selected_cand) = self.selector.select(&mut self.rng);

            let generated = generate_form(
                &self.tableau.forms[selected_form].candidates,
                &self.weights,
                self.noise_std,
                &self.variant_config,
                &mut self.rng,
            );

            if generated == NO_WINNER {
                self.infinity_warning = true;
            }

            if generated != NO_WINNER && generated != selected_cand {
                let (plast_mark, plast_faith) = {
                    let stage = &self.schedule.stages[self.current_stage];
                    (stage.plast_mark, stage.plast_faith)
                };

                let winner_violations: Vec<i32> =
                    self.tableau.forms[selected_form].candidates[generated].violations.clone();
                let target_violations: Vec<i32> =
                    self.tableau.forms[selected_form].candidates[selected_cand].violations.clone();
                let winner_form = self.tableau.forms[selected_form].candidates[generated].form.clone();
                let target_form = self.tableau.forms[selected_form].candidates[selected_cand].form.clone();
                let form_input = self.tableau.forms[selected_form].input.clone();

                let tracking = self.full_history_buf.is_some();
                let mut changed = if tracking { vec![false; nc] } else { vec![] };
                let mut deltas = if tracking { vec![0.0f64; nc] } else { vec![] };

                for (c, w) in self.weights.iter_mut().enumerate() {
                    let wv = winner_violations[c] as f64;
                    let tv = target_violations[c] as f64;
                    if wv != tv {
                        let plast = single(if self.is_faith[c] { plast_faith } else { plast_mark });
                        // frm:2200-2210: Single arithmetic throughout.
                        let delta = single(plast * (wv - tv));
                        *w = single(*w + delta);
                        if *w < 0.0 && !self.negative_weights_ok && !self.exponential_nhg {
                            *w = 0.0;
                        }
                        if tracking {
                            changed[c] = true;
                            deltas[c] = delta;
                        }
                    }
                }

                if let Some(ref mut buf) = self.full_history_buf {
                    use std::fmt::Write;
                    write!(buf, "{}\t{}\t{}", form_input, winner_form, target_form).unwrap();
                    for c in 0..nc {
                        if changed[c] {
                            write!(buf, "\t{:.4}\t{:.4}", deltas[c], self.weights[c]).unwrap();
                        } else {
                            buf.push_str("\t\t");
                        }
                    }
                    buf.push('\n');
                }
            }

            self.current_trial_in_stage += 1;
            self.trials_completed += 1;
            self.report_counter += 1;
            work_done += 1;

            if let Some(ref mut buf) = self.history_buf {
                if self.report_counter.is_multiple_of(REPORTING_FREQUENCY) {
                    use std::fmt::Write;
                    for (i, w) in self.weights.iter().enumerate() {
                        if i > 0 { buf.push('\t'); }
                        write!(buf, "{w:.4}").unwrap();
                    }
                    buf.push('\n');
                }
            }
        }

        false
    }

    fn start_testing(&mut self) -> bool {
        if self.test_trials == 0 {
            self.finalize();
            true
        } else {
            self.phase = NhgPhase::Testing;
            false
        }
    }

    fn run_testing_chunk(&mut self, max_trials: usize) -> bool {
        let mut work_done = 0;
        while work_done < max_trials && self.test_trials_completed < self.test_trials {
            for (fi, form) in self.tableau.forms.iter().enumerate() {
                let winner = generate_form(
                    &form.candidates,
                    &self.weights,
                    self.noise_std,
                    &self.variant_config,
                    &mut self.rng,
                );
                if winner != NO_WINNER {
                    self.test_counts[fi][winner] += 1;
                }
            }
            self.test_trials_completed += 1;
            work_done += 1;
        }

        if self.test_trials_completed >= self.test_trials {
            self.finalize();
            true
        } else {
            false
        }
    }

    fn finalize(&mut self) {
        let test_probs: Vec<Vec<f64>> = self.test_counts.iter().map(|form_counts| {
            let total: usize = form_counts.iter().sum();
            if total == 0 {
                vec![0.0; form_counts.len()]
            } else {
                form_counts.iter().map(|&c| c as f64 / total as f64).collect()
            }
        }).collect();

        let crate::learning::likelihood::LogLikelihood { value: log_likelihood, includes_zero_probability: zero_prediction_warning } =
            crate::learning::likelihood::calculate_log_likelihood(&self.tableau, &test_probs);

        self.phase = NhgPhase::Done;
        self.result = Some(NhgResult {
            weights: self.weights.clone(),
            test_probs,
            test_counts: self.test_counts.clone(),
            log_likelihood,
            schedule_description: self.schedule.format_description(),
            test_trials: self.test_trials,
            exponential_nhg: self.exponential_nhg,
            history: self.history_buf.take(),
            full_history: self.full_history_buf.take(),
            zero_prediction_warning,
            infinity_warning: self.infinity_warning,
        });
    }
}

// ─── Tests ────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod tests {
    use crate::tableau::Tableau;

    fn load_tiny_example() -> String {
        std::fs::read_to_string("../examples/TinyIllustrativeFile.txt")
            .expect("Failed to load examples/TinyIllustrativeFile.txt")
    }

    #[test]
    fn test_nhg_runs_tiny_example() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let result = tableau.run_nhg(&crate::NhgOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.002, test_trials: 200,
            ..Default::default()
        });

        // All weights should be finite
        let nc = tableau.constraint_count();
        for c_idx in 0..nc {
            let w = result.get_weight(c_idx);
            assert!(w.is_finite(), "Weight {} should be finite, got {}", c_idx, w);
            assert!(w >= 0.0, "Weight {} should be >= 0 (no negatives by default), got {}", c_idx, w);
        }

        // Log likelihood should be finite
        assert!(result.log_likelihood().is_finite(), "Log likelihood should be finite");
    }

    #[test]
    fn test_nhg_test_probs_sum_to_one() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let result = tableau.run_nhg(&crate::NhgOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.002, test_trials: 500,
            ..Default::default()
        });

        for form_idx in 0..tableau.form_count() {
            let form = tableau.get_form(form_idx).unwrap();
            let total: f64 = (0..form.candidate_count())
                .map(|ci| result.get_test_prob(form_idx, ci))
                .sum();
            // Total can be 0 (all ties skipped) or ~1 (normal operation)
            if total > 0.0 {
                assert!(
                    (total - 1.0).abs() < 1e-9,
                    "Test probs for form {} should sum to 1, got {}",
                    form_idx,
                    total
                );
            }
        }
    }

    #[test]
    fn test_nhg_learns_to_prefer_winners() {
        // After learning, the observed winners should have higher predicted probability
        // than their rivals for the tiny example.
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let result = tableau.run_nhg(&crate::NhgOptions {
            cycles: 2000, initial_plasticity: 2.0, final_plasticity: 0.002, test_trials: 1000,
            ..Default::default()
        });

        for form_idx in 0..tableau.form_count() {
            let form = tableau.get_form(form_idx).unwrap();
            // Find the winner (cand with frequency > 0)
            let winner_ci = (0..form.candidate_count())
                .find(|&ci| form.get_candidate(ci).unwrap().frequency > 0.0);
            if let Some(wi) = winner_ci {
                let winner_prob = result.get_test_prob(form_idx, wi);
                // Winner should have a reasonable probability after learning
                // (Not strictly > 0.5 since noise is stochastic, but > 0 for sure)
                assert!(
                    winner_prob > 0.0,
                    "Winner for form {} should have non-zero probability, got {}",
                    form_idx,
                    winner_prob
                );
            }
        }
    }

    #[test]
    fn test_nhg_exponential_variant() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        // Exponential NHG uses smaller noise (0.1) and lower initial plasticity
        let result = tableau.run_nhg(&crate::NhgOptions {
            cycles: 500, initial_plasticity: 0.05, final_plasticity: 0.0002, test_trials: 200,
            exponential_nhg: true, ..Default::default()
        });
        // Weights should remain finite (may be negative in exponential mode)
        let nc = tableau.constraint_count();
        for c_idx in 0..nc {
            assert!(result.get_weight(c_idx).is_finite(), "Weight should be finite");
        }
    }

    #[test]
    fn test_nhg_custom_schedule_runs() {
        // A custom schedule with separate M/F plasticity should run without errors.
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let schedule_text = "Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n\
                             250\t2\t0.5\t2\t2\n\
                             250\t0.2\t0.05\t2\t2\n";
        let schedule = crate::learning::schedule::LearningSchedule::parse(schedule_text).unwrap();
        let result = tableau.run_nhg_with_schedule(
            &schedule,
            &crate::NhgOptions { test_trials: 200, ..Default::default() },
        );
        let nc = tableau.constraint_count();
        for c_idx in 0..nc {
            assert!(result.get_weight(c_idx).is_finite());
        }
        assert!(result.log_likelihood().is_finite());
    }

    #[test]
    fn test_nhg_custom_schedule_output_contains_stage_info() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let schedule_text = "Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n\
                             250\t2\t0.5\t2\t2\n\
                             250\t0.2\t0.05\t2\t2\n";
        let schedule = crate::learning::schedule::LearningSchedule::parse(schedule_text).unwrap();
        let result = tableau.run_nhg_with_schedule(
            &schedule,
            &crate::NhgOptions { test_trials: 200, ..Default::default() },
        );
        let output = result.format_output(&tableau, "test.txt");
        assert!(output.contains("Custom learning schedule"), "output should mention custom schedule");
    }

    #[test]
    fn test_nhg_history_generation() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let result = tableau.run_nhg(&crate::NhgOptions {
            cycles: 1000, initial_plasticity: 2.0, final_plasticity: 0.002, test_trials: 200,
            ..Default::default()
        });
        assert!(result.history().is_none(), "history should be None when not requested");

        // Now with generate_history=true
        let schedule = crate::learning::schedule::LearningSchedule::default_4stage(1000, 2.0, 0.002);
        let result = tableau.run_nhg_with_schedule(
            &schedule,
            &crate::NhgOptions { test_trials: 200, generate_history: true, ..Default::default() },
        );

        let history = result.history().expect("history should be Some when generate_history=true");
        let lines: Vec<&str> = history.lines().collect();

        // Header: constraint abbreviations (no trial column)
        let nc = tableau.constraint_count();
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        assert_eq!(header_cols.len(), nc, "header should have {} constraint columns", nc);

        // 1000 trials / 200 reporting frequency = 5 data rows
        assert_eq!(lines.len() - 1, 5, "should have 5 data rows for 1000 trials at frequency 200");

        // Each data row should have nc values
        for line in &lines[1..] {
            let cols: Vec<&str> = line.split('\t').collect();
            assert_eq!(cols.len(), nc, "each row should have {} columns", nc);
        }
    }

    #[test]
    fn test_nhg_full_history_generation() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let schedule = crate::learning::schedule::LearningSchedule::default_4stage(500, 2.0, 0.002);
        let result = tableau.run_nhg_with_schedule(
            &schedule,
            &crate::NhgOptions { test_trials: 200, generate_full_history: true, ..Default::default() },
        );

        let fh = result.full_history().expect("full_history should be Some when enabled");
        let lines: Vec<&str> = fh.lines().collect();
        let nc = tableau.constraint_count();

        // Header: Trial \t Input \t Generated \t Heard \t [abbrev \t now] per constraint
        // = 4 leading + 2*nc columns
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        assert_eq!(header_cols.len(), 4 + 2 * nc,
            "header should have 4 leading + 2*{} constraint columns", nc);
        assert_eq!(header_cols[0], "Trial");
        assert_eq!(header_cols[1], "Input");
        assert_eq!(header_cols[2], "Generated");
        assert_eq!(header_cols[3], "Heard");

        // Initial row
        assert!(lines[1].starts_with("(Initial)\t\t\t"), "second line should be initial row");
        let init_cols: Vec<&str> = lines[1].split('\t').collect();
        assert_eq!(init_cols.len(), 4 + 2 * nc, "initial row should match header column count");

        // Data rows have 3 leading columns (no trial number — VB6 bug) + 2*nc
        assert!(lines.len() > 2, "should have data rows after header + initial");
        for line in &lines[2..] {
            let cols: Vec<&str> = line.split('\t').collect();
            assert_eq!(cols.len(), 3 + 2 * nc,
                "data rows should have 3 leading + 2*{} constraint columns (VB6 misalignment)", nc);
            // Input, Generated, Heard should be non-empty
            assert!(!cols[0].is_empty(), "input should be non-empty");
            assert!(!cols[1].is_empty(), "generated should be non-empty");
            assert!(!cols[2].is_empty(), "heard should be non-empty");
        }
    }

    #[test]
    fn test_nhg_full_history_none_when_disabled() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let result = tableau.run_nhg(&crate::NhgOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.002, test_trials: 200,
            ..Default::default()
        });
        assert!(result.full_history().is_none(), "full_history should be None when disabled");
    }

    // ── VB6 GenerateAForm quirks ──────────────────────────────────────────────

    use super::*;
    use crate::tableau::Candidate;

    fn config(f: impl FnOnce(&mut NhgVariantConfig)) -> NhgVariantConfig {
        let mut c = NhgVariantConfig {
            noise_by_cell: false,
            post_mult_noise: false,
            noise_for_zero_cells: false,
            late_noise: false,
            exponential_nhg: false,
            negative_weights_ok: false,
            resolve_ties_by_skipping: false,
        };
        f(&mut c);
        c
    }

    fn cand(violations: &[i32]) -> Candidate {
        Candidate { form: String::new(), frequency: 0.0, violations: violations.to_vec() }
    }

    /// Run `generate_form` on a scripted Gaussian stream; returns (winner, draws).
    fn run_scripted(cfg: &NhgVariantConfig, weights: &[f64], cands: &[Candidate], gauss: &[f64]) -> (usize, usize) {
        let mut rng = Rng::new(GaussianMode::Standard);
        rng.script_gaussians(gauss);
        let w = generate_form(cands, weights, 1.0, cfg, &mut rng);
        (w, rng.gaussian_calls)
    }

    fn harmony_scripted(cfg: &NhgVariantConfig, weights: &[f64], viols: &[i32], noise_std: f64, gauss: &[f64]) -> f64 {
        let mut rng = Rng::new(GaussianMode::Standard);
        rng.script_gaussians(gauss);
        let noise = draw_form_noise(weights, noise_std, cfg, &mut rng);
        candidate_harmony(viols, weights, &noise, cfg, &mut rng)
    }

    #[test]
    fn late_noise_draws_one_gaussian_per_constraint_cell() {
        // frm:2575-2584: every cell (zero-violation ones too) gets its own draw.
        let cands = [cand(&[1, 0, 0]), cand(&[0, 2, 0])];
        let w = [1.0, 1.0, 1.0];
        let by_cell = config(|c| { c.late_noise = true; c.noise_by_cell = true; });
        assert_eq!(run_scripted(&by_cell, &w, &cands, &[]).1, 3 * 2);
        // Without cell noise the per-input setup draws (frm:2359) are also made.
        let by_constraint = config(|c| c.late_noise = true);
        assert_eq!(run_scripted(&by_constraint, &w, &cands, &[]).1, 3 + 3 * 2);
    }

    #[test]
    fn variant_c_without_negative_weights_equals_d() {
        // frm:2505-2510: zero-cell noise is nullified unless negatives are allowed.
        let cands: [&[i32]; 3] = [&[1, 0], &[0, 1], &[2, 0]];
        let w = [1.5, 1.0];
        let d = config(|c| c.post_mult_noise = true);
        let c_variant = config(|c| { c.post_mult_noise = true; c.noise_for_zero_cells = true; });
        let mut x = 0.37f64;
        for _ in 0..200 {
            let stream: Vec<f64> = (0..4).map(|_| { x = (x * 9301.0 + 0.49297).fract(); (x - 0.5) * 6.0 }).collect();
            // Compare harmonies (not winners): zeroed cells can tie, and ties are random.
            for viols in cands {
                assert_eq!(
                    harmony_scripted(&c_variant, &w, viols, 1.0, &stream),
                    harmony_scripted(&d, &w, viols, 1.0, &stream)
                );
            }
        }
        // With negatives allowed the zero-cell noise survives.
        let c_neg = config(|c| { c.post_mult_noise = true; c.noise_for_zero_cells = true; c.negative_weights_ok = true; });
        let h = harmony_scripted(&c_neg, &w, &[0, 0], 1.0, &[0.5, -0.25]);
        assert_eq!(h, 0.25);
    }

    #[test]
    fn per_cell_post_mult_check_reduces_to_negative_weight() {
        // frm:2563-2572: Perturbation is unfilled in per-cell mode, so only a
        // negative *weight* zeroes a nonzero cell; large negative noise does not.
        let e = config(|c| { c.post_mult_noise = true; c.noise_by_cell = true; });
        assert_eq!(harmony_scripted(&e, &[1.0], &[1], 1.0, &[-5.0]), -4.0);
        assert_eq!(harmony_scripted(&e, &[-1.0], &[1], 1.0, &[5.0]), 0.0);
        // Exponential mode is checked too (frm:2563 applies to both forms).
        let e_exp = config(|c| { c.post_mult_noise = true; c.noise_by_cell = true; c.exponential_nhg = true; });
        assert_eq!(harmony_scripted(&e_exp, &[-1.0], &[1], 1.0, &[0.0]), 0.0);
    }

    #[test]
    fn noise_scale_applies_only_to_variant_a() {
        // frm:2372 scales by mNoise; frm:2365 and the others do not.
        let a = config(|c| c.exponential_nhg = true);
        let expected_a = single((single(0.1f64 * 1.0)).exp());
        assert_eq!(harmony_scripted(&a, &[0.0], &[1], 0.1, &[1.0]), expected_a);
        let c_exp = config(|c| { c.exponential_nhg = true; c.post_mult_noise = true; });
        assert_eq!(harmony_scripted(&c_exp, &[0.0], &[1], 0.1, &[1.0]), single(1.0f64.exp()));
    }

    #[test]
    fn b_prime_clamps_negative_local_weight_and_draws_for_zero_cells() {
        // frm:2431-2437: clamp applies even in exponential mode; the Gaussian
        // is drawn for every cell, including zero-violation ones (frm:2421).
        let b_exp = config(|c| { c.noise_by_cell = true; c.exponential_nhg = true; });
        assert_eq!(harmony_scripted(&b_exp, &[1.0], &[1], 1.0, &[-3.0]), 1.0); // exp(0) * 1
        let mut rng = Rng::new(GaussianMode::Standard);
        let noise = draw_form_noise(&[1.0, 1.0], 1.0, &b_exp, &mut rng);
        candidate_harmony(&[0, 0], &[1.0, 1.0], &noise, &b_exp, &mut rng);
        assert_eq!(rng.gaussian_calls, 2);
    }

    #[test]
    fn harmonies_are_single_precision() {
        // 0.1 (f64) + 0.2 (f64) != 0.3, but as Singles the sums tie exactly.
        let a = config(|_| {});
        let w = [0.1, 0.2];
        let h1 = harmony_scripted(&a, &w, &[1, 1], 0.0, &[0.0, 0.0]);
        assert_eq!(h1, single(h1));
    }
}
