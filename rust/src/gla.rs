//! Gradual Learning Algorithm (GLA)
//!
//! Online error-driven learner in two modes:
//!
//! **Stochastic OT** (Boersma 1997, Boersma & Hayes 2001): Each trial adds
//! Gaussian noise (σ=NoiseMark/NoiseFaith per schedule stage) to ranking values,
//! sorts constraints, evaluates candidates by strict domination, then adjusts
//! ranking values ±PlastMark/PlastFaith.
//!
//! **Online MaxEnt** (Jäger 2004): Each trial samples a candidate via
//! exp(−H)/Z probabilities, then adjusts weights by `plasticity × (gen_viols − obs_viols)`.
//!
//! Reproduces VB6 boersma.frm:GLACore, RankingValueAdjustment, MaxEntSampledCandidate,
//! GLATestGrammar, GenerateMaxEntPredictions.

use crate::error::OtError;
use wasm_bindgen::prelude::*;
use crate::learning::exemplars::{has_only_whole_frequencies, ExemplarSelector, Precision};
use crate::learning::rng::{Rng, GaussianMode};
use crate::learning::schedule::LearningSchedule;
use crate::learning::likelihood::calculate_log_likelihood;
use crate::tableau::Tableau;

// ─── OT Evaluation (Stochastic OT) ──────────────────────────────────────────
//
// Reproduces VB6 DetermineSelectionPointsAndSort + GenerateAFormStochasticOT.

/// Standard deviation of VB6 `Gaussian()` (boersma.frm:2919-2955): it returns
/// 2 x N(0,1), so evaluation noise is always 2, for every constraint and stage.
/// The schedule's noise columns are shown in progress only, never used.
const VB6_EVALUATION_NOISE_SD: f64 = 2.0;

/// Draw a noisy ranking (VB6 `LocalRankingValue = RankingValue + Gaussian`) and
/// return the constraint indices sorted from highest to lowest noisy value.
fn noisy_constraint_order(ranking_values: &[f64], rng: &mut Rng) -> Vec<usize> {
    let noisy_rv: Vec<f64> = ranking_values
        .iter()
        .map(|&rv| rv + VB6_EVALUATION_NOISE_SD * rng.gaussian())
        .collect();
    let mut sorted: Vec<usize> = (0..ranking_values.len()).collect();
    sorted.sort_by(|&a, &b| noisy_rv[b].partial_cmp(&noisy_rv[a]).unwrap_or(std::cmp::Ordering::Equal));
    sorted
}

/// King-of-the-hill OT evaluation under a constraint order (highest first).
fn evaluate_with_order(candidates: &[crate::tableau::Candidate], order: &[usize]) -> usize {
    let mut best = 0;
    for ci in 1..candidates.len() {
        for &c in order {
            let best_v = candidates[best].violations[c];
            let ci_v = candidates[ci].violations[c];
            if best_v > ci_v {
                best = ci;
                break;
            } else if best_v < ci_v {
                break;
            }
        }
    }
    best
}

/// One noisy stochastic-OT evaluation (VB6 FormAGrammarAgain + GenerateAFormForTest).
fn ot_evaluate(
    candidates: &[crate::tableau::Candidate],
    ranking_values: &[f64],
    rng: &mut Rng,
) -> usize {
    let order = noisy_constraint_order(ranking_values, rng);
    evaluate_with_order(candidates, &order)
}

/// VB6 boersma.frm:3445-3462. For each rival of the winner, the first
/// constraint (in `order`) that distinguishes them is marked active.
fn mark_active_constraints(
    candidates: &[crate::tableau::Candidate],
    winner: usize,
    order: &[usize],
    active: &mut [bool],
) {
    for rival in 0..candidates.len() {
        if rival == winner {
            continue;
        }
        for &c in order {
            match candidates[winner].violations[c].cmp(&candidates[rival].violations[c]) {
                std::cmp::Ordering::Less => {
                    active[c] = true;
                    break;
                }
                std::cmp::Ordering::Greater => break,
                std::cmp::Ordering::Equal => {}
            }
        }
    }
}

// ─── MaxEnt Sampling ─────────────────────────────────────────────────────────
//
// Reproduces VB6 boersma.frm:MaxEntSampledCandidate.

fn maxent_sample(
    candidates: &[crate::tableau::Candidate],
    weights: &[f64],
    rng: &mut Rng,
) -> usize {
    let nc = weights.len();

    // Compute exp(-harmony) for each candidate
    let e_harmonies: Vec<f64> = candidates.iter().map(|cand| {
        let h: f64 = (0..nc).map(|c| weights[c] * cand.violations[c] as f64).sum();
        (-h).exp()
    }).collect();

    let z: f64 = e_harmonies.iter().sum();

    // Sample proportionally to e_harmonies
    let r = rng.uniform() * z;
    let mut cumsum = 0.0;
    for (ci, &eh) in e_harmonies.iter().enumerate() {
        cumsum += eh;
        if cumsum >= r {
            return ci;
        }
    }
    candidates.len() - 1
}

// ─── MaxEnt Exact Probabilities ──────────────────────────────────────────────
//
// Reproduces VB6 boersma.frm:GenerateMaxEntPredictions.
// Returns predicted probability for each candidate in each form.

fn maxent_predictions(tableau: &Tableau, weights: &[f64]) -> Vec<Vec<f64>> {
    let nc = weights.len();
    tableau.forms.iter().map(|form| {
        let e_harmonies: Vec<f64> = form.candidates.iter().map(|cand| {
            let h: f64 = (0..nc).map(|c| weights[c] * cand.violations[c] as f64).sum();
            (-h).exp()
        }).collect();
        let z: f64 = e_harmonies.iter().sum();
        if z == 0.0 {
            vec![0.0; form.candidates.len()]
        } else {
            e_harmonies.iter().map(|&eh| eh / z).collect()
        }
    }).collect()
}

// ─── Magri Promotion Amount ───────────────────────────────────────────────────
//
// Reproduces VB6 boersma.frm:MagriPromotionAmount.
//
// Counts how many constraints prefer the generated form (would be promoted) and
// how many prefer the observed form (would be demoted), then returns:
//   NumberOfConstraintsDemoted / (NumberOfConstraintsPromoted + 1)
//
// Applied as a scalar multiplier on the promotion plasticity only (demotion is
// unmodified). The +1 in the denominator avoids division by zero.

fn magri_promotion_amount(
    gen_cand: &crate::tableau::Candidate,
    obs_cand: &crate::tableau::Candidate,
    nc: usize,
) -> f64 {
    let mut promoted = 0u32;
    let mut demoted = 0u32;
    for c in 0..nc {
        match gen_cand.violations[c].cmp(&obs_cand.violations[c]) {
            std::cmp::Ordering::Greater => promoted += 1,
            std::cmp::Ordering::Less => demoted += 1,
            std::cmp::Ordering::Equal => {}
        }
    }
    demoted as f64 / (promoted as f64 + 1.0)
}

// ─── A priori ranking enforcement ────────────────────────────────────────────
//
// Reproduces VB6 boersma.frm:AdjustAPrioriRankings_Up and :AdjustAPrioriRankings_Down.
//
// table[i][j] = true means constraint i a priori dominates constraint j (i >> j),
// so ranking_values[i] must be >= ranking_values[j] + gap.

/// Raise dominators until all a priori gaps are satisfied.
/// Called after a constraint is strengthened (raised). Loops until stable.
fn adjust_apriori_up(rv: &mut [f64], apriori: &[Vec<bool>], gap: f64) {
    let nc = rv.len();
    loop {
        let mut changed = false;
        for i in 0..nc {
            for j in 0..nc {
                if apriori[i][j] {
                    let margin = rv[i] - rv[j];
                    // VB6 uses gap - 0.0001 to avoid floating-point equality issues
                    if margin < gap - 0.0001 {
                        rv[i] = rv[j] + gap;
                        changed = true;
                    }
                }
            }
        }
        if !changed { break; }
    }
}

/// Lower dominated constraints until all a priori gaps are satisfied.
/// Called after a constraint is weakened (lowered). Loops until stable.
fn adjust_apriori_down(rv: &mut [f64], apriori: &[Vec<bool>], gap: f64) {
    let nc = rv.len();
    loop {
        let mut changed = false;
        for i in 0..nc {
            for j in 0..nc {
                if apriori[i][j] {
                    let margin = rv[i] - rv[j];
                    if margin < gap {
                        rv[j] = rv[i] - gap;
                        changed = true;
                    }
                }
            }
        }
        if !changed { break; }
    }
}

// ─── GLA Result ──────────────────────────────────────────────────────────────

/// Result of running the Gradual Learning Algorithm (GLA)
#[wasm_bindgen]
#[derive(Debug, Clone)]
pub struct GlaResult {
    /// Final ranking values (StochasticOT) or weights (MaxEnt)
    pub(crate) ranking_values: Vec<f64>,
    /// Predicted probabilities from testing: test_probs[form_idx][cand_idx]
    pub(crate) test_probs: Vec<Vec<f64>>,
    /// Log likelihood of training data under the tested grammar
    pub(crate) log_likelihood: f64,
    /// Whether this is MaxEnt mode (false = StochasticOT)
    pub(crate) maxent_mode: bool,
    /// Pre-formatted schedule description for output
    pub(crate) schedule_description: String,
    /// Parameters stored for output formatting
    pub(crate) test_trials: usize,
    /// Gaussian prior parameters (MaxEnt mode only)
    pub(crate) gaussian_prior: bool,
    pub(crate) sigma: f64,
    /// Whether the Magri update rule was active (StochasticOT only)
    pub(crate) magri_update_rule: bool,
    /// Whether negative weights were permitted
    pub(crate) negative_weights_ok: bool,
    /// Sum of squared error between input and generated proportions
    pub(crate) error_term: f64,
    /// VB6 mTotalNumberOfRivals: sum over forms of (candidates + 1)
    pub(crate) total_rivals: usize,
    /// Whether an attested candidate was predicted at probability 0 (replaced by .001)
    pub(crate) zero_probability_warning: bool,
    /// VB6 MsgBox-and-continue notices (not errors).
    pub(crate) warnings: Vec<String>,
    /// Learning tokens actually sampled per candidate (VB6 mActualFrequencyShare)
    pub(crate) actual_frequency_share: Vec<Vec<usize>>,
    /// Learning time in seconds
    pub(crate) learning_time_secs: f64,
    /// A priori ranking table used during learning (empty if none).
    pub(crate) apriori: Vec<Vec<bool>>,
    /// Minimum gap enforced between a priori ranked constraints.
    pub(crate) apriori_gap: f64,
    /// Optional history of ranking values/weights recorded during learning.
    pub(crate) history: Option<String>,
    /// Optional full (annotated) history: trial, input, generated, heard, values.
    pub(crate) full_history: Option<String>,
    /// Optional history of candidate probabilities at every trial (MaxEnt only).
    pub(crate) candidate_prob_history: Option<String>,
    /// Which constraints are active (cause the winner to defeat a rival).
    pub(crate) active_constraints: Vec<bool>,
}

impl GlaResult {
    /// Create a minimal GlaResult for formatting the pairwise probability table.
    pub(crate) fn for_pairwise_table(ranking_values: Vec<f64>) -> Self {
        Self {
            ranking_values,
            test_probs: Vec::new(),
            log_likelihood: 0.0,
            maxent_mode: false,
            schedule_description: String::new(),
            test_trials: 0,
            gaussian_prior: false,
            sigma: 0.0,
            magri_update_rule: false,
            negative_weights_ok: false,
            error_term: 0.0,
            total_rivals: 0,
            zero_probability_warning: false,
            warnings: Vec::new(),
            actual_frequency_share: Vec::new(),
            learning_time_secs: 0.0,
            apriori: Vec::new(),
            apriori_gap: 20.0,
            history: None,
            full_history: None,
            candidate_prob_history: None,
            active_constraints: Vec::new(),
        }
    }
}

#[wasm_bindgen]
impl GlaResult {
    pub fn get_ranking_value(&self, constraint_index: usize) -> f64 {
        self.ranking_values.get(constraint_index).copied().unwrap_or(0.0)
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

    pub fn is_maxent_mode(&self) -> bool {
        self.maxent_mode
    }

    pub fn gaussian_prior(&self) -> bool {
        self.gaussian_prior
    }

    pub fn sigma(&self) -> f64 {
        self.sigma
    }

    /// Notices VB6 shows in a MsgBox before carrying on (e.g. exact proportions
    /// disabled because a frequency is fractional).
    pub fn warnings(&self) -> Vec<String> {
        self.warnings.clone()
    }

    pub fn history(&self) -> Option<String> {
        self.history.clone()
    }

    pub fn full_history(&self) -> Option<String> {
        self.full_history.clone()
    }

    pub fn candidate_prob_history(&self) -> Option<String> {
        self.candidate_prob_history.clone()
    }

    pub fn get_active_constraint(&self, constraint_index: usize) -> bool {
        self.active_constraints.get(constraint_index).copied().unwrap_or(false)
    }



}

// ─── Main GLA Algorithm ───────────────────────────────────────────────────────

/// Parsed and validated inputs for a GLA run (shared by every WASM entry point).
pub(crate) struct GlaInputs {
    pub(crate) tableau: Tableau,
    pub(crate) schedule: LearningSchedule,
    pub(crate) apriori: Vec<Vec<bool>>,
}

impl GlaInputs {
    /// Parse the tableau, schedule and a priori text, then reject option/data
    /// combinations that crash VB6 (see [`Tableau::validate_gla_options`]).
    pub(crate) fn prepare(text: &str, opts: &crate::GlaOptions) -> Result<Self, OtError> {
        let tableau = Tableau::parse(text)?;
        let schedule = crate::options::build_gla_schedule(opts)?;
        let apriori = crate::options::parse_gla_apriori(&tableau, opts)?;
        tableau.validate_gla_options(opts)?;
        Ok(GlaInputs { tableau, schedule, apriori })
    }
}

impl Tableau {
    /// Reject inputs where VB6 GLA crashes.
    ///
    /// Exact proportions with whole-number frequencies reaches `Print #DebugFile` on a
    /// file that was never opened (`boersma.frm:2555`, runtime error 52). With a
    /// fractional frequency VB6 instead turns the option off (a warning, not an error).
    pub(crate) fn validate_gla_options(&self, opts: &crate::GlaOptions) -> Result<(), OtError> {
        if opts.exact_proportions && has_only_whole_frequencies(self) {
            return Err(OtError::GlaExactProportions);
        }
        Ok(())
    }
}

fn parse_apriori_from_opts(
    tableau: &Tableau,
    opts: &crate::GlaOptions,
) -> Result<Vec<Vec<bool>>, OtError> {
    let text = opts.apriori_text();
    if text.trim().is_empty() {
        return Ok(vec![]);
    }
    let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
    crate::apriori::parse_apriori(&text, &abbrevs)
}

/// Build a stripped-down GlaOptions for collate runs (no history, no schedule/apriori text).
fn collate_run_opts(opts: &crate::GlaOptions) -> crate::GlaOptions {
    crate::GlaOptions {
        maxent_mode: opts.maxent_mode,
        cycles: opts.cycles,
        initial_plasticity: opts.initial_plasticity,
        final_plasticity: opts.final_plasticity,
        test_trials: opts.test_trials,
        negative_weights_ok: opts.negative_weights_ok,
        gaussian_prior: opts.gaussian_prior,
        sigma: opts.sigma,
        magri_update_rule: opts.magri_update_rule,
        exact_proportions: opts.exact_proportions,
        apriori_gap: opts.apriori_gap,
        generate_history: false,
        generate_full_history: false,
        generate_candidate_prob_history: false,
        learning_schedule: String::new(),
        apriori_text: String::new(),
    }
}

// ─── GLA Learning Helpers ────────────────────────────────────────────────────

/// Grouped optional history buffers for the GLA learning loop.
struct HistoryBuffers {
    /// Ranking values after each mismatch (tab-separated, one row per mismatch).
    history: Option<String>,
    /// Annotated log: trial#, input, generated, heard, per-constraint values.
    full_history: Option<String>,
    /// MaxEnt only: predicted probabilities for every candidate at every trial.
    cand_prob: Option<String>,
}

/// Initialize the three optional history buffers with their header rows.
fn init_history_buffers(
    tableau: &Tableau,
    maxent_mode: bool,
    nc: usize,
    opts: &crate::GlaOptions,
) -> HistoryBuffers {
    use std::fmt::Write;

    let history = if opts.generate_history {
        let mut header = String::from("Trial");
        for c in &tableau.constraints {
            header.push('\t');
            header.push_str(&c.abbrev());
        }
        header.push('\n');
        Some(header)
    } else {
        None
    };

    let full_history = if opts.generate_full_history {
        let mut header = String::from("Trial #\tInput\tGenerated\tHeard");
        for c in &tableau.constraints {
            write!(header, "\t{}", c.abbrev()).unwrap();
        }
        header.push('\n');
        // Initial row: starting values before learning begins
        header.push_str("(Initial)\t\t\t");
        let initial_value = if maxent_mode { 0.0 } else { 100.0 };
        for _ in 0..nc {
            write!(header, "\t{initial_value:.4}").unwrap();
        }
        header.push('\n');
        Some(header)
    } else {
        None
    };

    let cand_prob = if maxent_mode && opts.generate_candidate_prob_history {
        let mut header = String::from("Trial #");
        for form in &tableau.forms {
            for cand in &form.candidates {
                write!(header, "\t/{}/ -> {}", form.input, cand.form).unwrap();
            }
        }
        header.push('\n');
        // Initial row: predictions with zero weights
        let zero_weights = vec![0.0; nc];
        let initial_preds = maxent_predictions(tableau, &zero_weights);
        header.push_str("(initial)");
        for form_preds in &initial_preds {
            for &p in form_preds {
                write!(header, "\t{}", p).unwrap();
            }
        }
        header.push('\n');
        Some(header)
    } else {
        None
    };

    HistoryBuffers { history, full_history, cand_prob }
}

/// Markedness/faithfulness plasticities in effect for the current schedule stage.
#[derive(Clone, Copy)]
struct Plasticity {
    mark: f64,
    faith: f64,
}

impl Plasticity {
    fn for_constraint(&self, is_faith: bool) -> f64 {
        if is_faith { self.faith } else { self.mark }
    }
}

/// Everything the ranking-value update and its history logging need to know
/// about the learner's configuration and the current stage.
struct UpdateRule<'a> {
    /// Per constraint: true if it is a faithfulness constraint.
    is_faith: &'a [bool],
    plasticity: Plasticity,
    maxent_mode: bool,
    gaussian_prior: bool,
    sigma: f64,
    negative_weights_ok: bool,
    magri_update_rule: bool,
}

/// One trial on which the generated form differed from the observed form.
#[derive(Clone, Copy)]
struct Mismatch {
    trial_number: usize,
    /// Index of the selected input form.
    form: usize,
    /// Candidate the grammar generated.
    generated: usize,
    /// Candidate that was observed (selected from the training data).
    observed: usize,
}

/// Update ranking values after a mismatch (generated != observed).
///
/// MaxEnt: likelihood-based gradient + optional Gaussian prior.
/// StochasticOT: ±plasticity with optional Magri update rule.
fn update_ranking_values(
    ranking_values: &mut [f64],
    gen_cand: &crate::tableau::Candidate,
    obs_cand: &crate::tableau::Candidate,
    rule: &UpdateRule,
) {
    let nc = ranking_values.len();
    if rule.maxent_mode {
        // MaxEnt update: reproduces VB6 RankingValueAdjustment (MaxEnt branch).
        // PriorBasedChange = plasticity * (weight - mu) / sigma² / 2  (mu=0)
        // The "/2" is "out of the blue" per the VB6 author's comment; reproduced for fidelity.
        let sigma_sq = rule.sigma * rule.sigma;
        for (c, rv) in ranking_values.iter_mut().enumerate() {
            let plast = rule.plasticity.for_constraint(rule.is_faith[c]);
            let gen_v = gen_cand.violations[c] as f64;
            let obs_v = obs_cand.violations[c] as f64;
            let likelihood_change = plast * (obs_v - gen_v);
            let prior_change = if rule.gaussian_prior {
                plast * *rv / sigma_sq / 2.0
            } else {
                0.0
            };
            *rv -= likelihood_change + prior_change;
            if !rule.negative_weights_ok && *rv < 0.0 {
                *rv = 0.0;
            }
        }
    } else {
        // StochasticOT update: ±plasticity per constraint.
        // Magri update rule: promotion scaled by demoted/promoted ratio.
        let promo_scale = if rule.magri_update_rule {
            magri_promotion_amount(gen_cand, obs_cand, nc)
        } else {
            1.0
        };
        for (c, rv) in ranking_values.iter_mut().enumerate() {
            let plast = rule.plasticity.for_constraint(rule.is_faith[c]);
            if gen_cand.violations[c] > obs_cand.violations[c] {
                *rv += plast * promo_scale;
            } else if gen_cand.violations[c] < obs_cand.violations[c] {
                *rv -= plast;
            }
        }
    }
}

/// Record mismatch to history buffer and full history buffer.
fn record_mismatch_histories(
    bufs: &mut HistoryBuffers,
    tableau: &Tableau,
    ranking_values: &[f64],
    mismatch: Mismatch,
    rule: &UpdateRule,
) {
    use std::fmt::Write;
    let Mismatch { trial_number, form: sel_form, generated, observed: sel_cand } = mismatch;

    if let Some(ref mut buf) = bufs.history {
        write!(buf, "{}", trial_number).unwrap();
        for rv in ranking_values.iter() {
            write!(buf, "\t{rv:.4}").unwrap();
        }
        buf.push('\n');
    }

    if let Some(ref mut buf) = bufs.full_history {
        // VB6 StochasticOT: per-constraint delta + value written first
        if !rule.maxent_mode {
            let gen_cand = &tableau.forms[sel_form].candidates[generated];
            let obs_cand = &tableau.forms[sel_form].candidates[sel_cand];
            for (c, rv) in ranking_values.iter().enumerate() {
                let gen_v = gen_cand.violations[c];
                let obs_v = obs_cand.violations[c];
                let plast = rule.plasticity.for_constraint(rule.is_faith[c]);
                if gen_v > obs_v {
                    write!(buf, "\t{plast}\t{:.4}", rv).unwrap();
                } else if gen_v < obs_v {
                    write!(buf, "\t-{plast}\t{:.4}", rv).unwrap();
                } else {
                    buf.push_str("\t\t");
                }
            }
        }
        // GLACore part: trial#, input, generated, heard, final values
        write!(buf, "{}\t{}\t{}\t{}",
            trial_number,
            tableau.forms[sel_form].input,
            tableau.forms[sel_form].candidates[generated].form,
            tableau.forms[sel_form].candidates[sel_cand].form,
        ).unwrap();
        for rv in ranking_values.iter() {
            write!(buf, "\t{rv:.4}").unwrap();
        }
        buf.push('\n');
    }
}

/// Record candidate probability history for a trial (MaxEnt only, every trial).
fn record_cand_prob_history(
    buf: &mut Option<String>,
    tableau: &Tableau,
    ranking_values: &[f64],
    trial_number: usize,
) {
    if let Some(ref mut buf) = buf {
        use std::fmt::Write;
        let preds = maxent_predictions(tableau, ranking_values);
        write!(buf, "{}", trial_number).unwrap();
        for form_preds in &preds {
            for &p in form_preds {
                write!(buf, "\t{}", p).unwrap();
            }
        }
        buf.push('\n');
    }
}

/// Compute the squared error between observed and predicted proportions.
///
/// Returns (error_term, total_rivals).
fn compute_error_term(tableau: &Tableau, test_probs: &[Vec<f64>]) -> (f64, usize) {
    let mut error_term = 0.0f64;
    let mut total_rivals: usize = 0;
    for (fi, form) in tableau.forms.iter().enumerate() {
        let total_freq: f64 = form.candidates.iter().map(|c| c.frequency).sum();
        // VB6 boersma.frm:3121 counts NumberOfRivals + 1 per form.
        total_rivals += form.candidates.len() + 1;
        for (ci, cand) in form.candidates.iter().enumerate() {
            let obs_prop = if total_freq > 0.0 {
                cand.frequency / total_freq
            } else {
                0.0
            };
            let gen_prop = test_probs[fi][ci];
            error_term += (obs_prop - gen_prop).powi(2);
        }
    }
    (error_term, total_rivals)
}

impl Tableau {
    /// Run the Gradual Learning Algorithm using the default 4-stage schedule.
    ///
    /// This is a convenience wrapper around `run_gla_with_schedule`.
    /// Reproduces VB6 boersma.frm:GLACore and related subroutines.
    pub fn run_gla(&self, opts: &crate::GlaOptions) -> GlaResult {
        let schedule = LearningSchedule::default_4stage(opts.cycles, opts.initial_plasticity, opts.final_plasticity);
        let apriori = parse_apriori_from_opts(self, opts)
            .expect("Invalid a priori rankings text in GlaOptions");
        self.run_gla_with_schedule(&schedule, &apriori, opts)
    }

    /// Run GLA `run_count` times and format results as `CollateRuns.txt` content.
    ///
    /// Reproduces VB6 `boersma.frm:MultipleRuns`. Each run appends:
    ///   - **G records**: `G\t{run}\t{constraint_abbrev}\t{ranking_value}` (one per constraint)
    ///   - **O records**: `O\t{run}\t{form_idx}\t{input}\t{rival_idx}\t{rival_form}\t{freq}\t{pct_gen}`
    ///     (one per non-first candidate per form; VB6 skips candidate 0, the winner)
    pub fn format_collate_runs_output(
        &self,
        run_count: usize,
        schedule: &LearningSchedule,
        apriori: &[Vec<bool>],
        opts: &crate::GlaOptions,
    ) -> String {
        let run_opts = collate_run_opts(opts);
        let mut out = String::new();
        for run_idx in 1..=run_count {
            let result = self.run_gla_with_schedule(schedule, apriori, &run_opts);
            crate::output::gla::append_collate_run(self, run_idx, &result, &mut out);
        }
        out
    }

    /// Run the Gradual Learning Algorithm with an explicit learning schedule.
    ///
    /// Supports separate plasticity for Markedness vs Faithfulness constraints
    /// (PlastMark / PlastFaith per stage), matching VB6 behavior.
    ///
    /// `apriori`: parsed a priori rankings table (empty = no a priori constraints).
    /// Reproduces VB6 boersma.frm:AdjustAPrioriRankings_Up / _Down.
    pub fn run_gla_with_schedule(
        &self,
        schedule: &LearningSchedule,
        apriori: &[Vec<bool>],
        opts: &crate::GlaOptions,
    ) -> GlaResult {
        // The chunked runner is the single implementation of the learning loop;
        // the batch path just runs it to completion.
        let mut runner = GlaRunner::from_parts(self.clone(), schedule.clone(), apriori.to_vec(), opts);
        while !runner.run_chunk(usize::MAX) {}
        runner.take_result()
    }
}

// ─── Chunked Runner ────────────────────────────────────────────────────────────
//
// Stateful GLA runner for chunked execution. Holds all algorithm state between
// `run_chunk` calls so the JS main thread can yield for UI updates.

/// Execution phase of the GLA runner.
enum GlaPhase {
    /// Learning phase: processing training trials.
    Learning,
    /// Testing phase: evaluating grammar with test trials (StochasticOT only).
    Testing,
    /// All computation complete.
    Done,
}

/// Chunked GLA runner for interactive progress reporting.
///
/// Holds all algorithm state so learning can be split across multiple
/// `run_chunk` calls, yielding control to the browser between chunks.
#[wasm_bindgen]
pub struct GlaRunner {
    // ── Immutable config ────────────────────────────────────────────────────
    tableau: Tableau,
    schedule: LearningSchedule,
    apriori: Vec<Vec<bool>>,
    maxent_mode: bool,
    test_trials: usize,
    negative_weights_ok: bool,
    gaussian_prior: bool,
    sigma: f64,
    magri_update_rule: bool,
    apriori_gap: f64,
    is_faith: Vec<bool>,
    total_learning_trials: usize,

    // ── Mutable algorithm state ─────────────────────────────────────────────
    ranking_values: Vec<f64>,
    selector: ExemplarSelector,
    rng: Rng,
    phase: GlaPhase,
    /// Current position: (stage_index, trial_within_stage)
    current_stage: usize,
    current_trial_in_stage: usize,
    trials_completed: usize,
    trial_number: usize,
    learning_start: chrono::DateTime<chrono::Utc>,

    // ── History buffers ─────────────────────────────────────────────────────
    bufs: HistoryBuffers,

    // ── Testing state (StochasticOT) ────────────────────────────────────────
    test_counts: Vec<Vec<usize>>,
    test_trials_completed: usize,
    /// Constraints decisive in any noisy test evaluation (VB6 mActive)
    test_active: Vec<bool>,
    /// Learning tokens sampled per candidate (VB6 mActualFrequencyShare)
    actual_frequency_share: Vec<Vec<usize>>,

    // ── Final result (populated during Done phase) ──────────────────────────
    result: Option<GlaResult>,
}

#[wasm_bindgen]
impl GlaRunner {
    #[wasm_bindgen(constructor)]
    pub fn new(text: &str, opts: &crate::GlaOptions) -> Result<GlaRunner, OtError> {
        let GlaInputs { tableau, schedule, apriori } = GlaInputs::prepare(text, opts)?;
        Ok(Self::from_parts(tableau, schedule, apriori, opts))
    }

    /// Advance up to `max_trials` trials. Returns true when all computation
    /// (learning + testing) is complete.
    pub fn run_chunk(&mut self, max_trials: usize) -> bool {
        match self.phase {
            GlaPhase::Learning => self.run_learning_chunk(max_trials),
            GlaPhase::Testing => self.run_testing_chunk(max_trials),
            GlaPhase::Done => true,
        }
    }

    /// Progress as [completed, total]. During learning, counts learning trials.
    /// During testing, adds test trials to the learning total.
    pub fn progress(&self) -> Vec<f64> {
        let total = (self.total_learning_trials + self.test_trials) as f64;
        let completed = match self.phase {
            GlaPhase::Learning => self.trials_completed as f64,
            GlaPhase::Testing => {
                (self.total_learning_trials + self.test_trials_completed) as f64
            }
            GlaPhase::Done => total,
        };
        vec![completed, total]
    }

    /// Extract the final GlaResult. Only valid after `run_chunk` returns true.
    /// Panics if called before completion.
    pub fn take_result(&mut self) -> GlaResult {
        self.result.take().expect("GlaRunner: take_result called before completion")
    }
}
impl GlaRunner {

    /// Build a runner from already-parsed parts. Shared by the WASM constructor
    /// and the batch `Tableau::run_gla_with_schedule`.
    pub(crate) fn from_parts(
        tableau: Tableau,
        schedule: LearningSchedule,
        apriori: Vec<Vec<bool>>,
        opts: &crate::GlaOptions,
    ) -> GlaRunner {
        let maxent_mode = opts.maxent_mode;
        let nc = tableau.constraints.len();
        let is_faith: Vec<bool> = tableau.constraints.iter().map(|c| c.is_faithfulness()).collect();

        // Cumulative-interval exemplar selection (VB6 FrequencyThresholds).
        let selector = ExemplarSelector::new(&tableau, Precision::Double, opts.exact_proportions);
        let pool_size = selector.exemplar_count();

        // Round schedule for exact proportions
        let schedule = if let Some(pool_size) = selector.exact_pool_size() {
            let mut s = schedule;
            s.round_stages_to_multiple(pool_size);
            s
        } else {
            schedule
        };

        let total_learning_trials = schedule.total_cycles();

        // Initialize ranking values / weights
        let initial_value = if maxent_mode { 0.0 } else { 100.0 };
        let mut ranking_values = vec![initial_value; nc];

        // Apply initial a priori enforcement
        if !apriori.is_empty() && !maxent_mode {
            adjust_apriori_up(&mut ranking_values, &apriori, opts.apriori_gap);
            adjust_apriori_down(&mut ranking_values, &apriori, opts.apriori_gap);
        }

        let bufs = init_history_buffers(&tableau, maxent_mode, nc, opts);

        crate::ot_log!("Starting GLA ({}) with {} constraints, {} training exemplars, {} cycles",
            if maxent_mode { "MaxEnt" } else { "StochasticOT" }, nc, pool_size, schedule.total_cycles());

        GlaRunner {
            schedule,
            apriori,
            maxent_mode,
            test_trials: if maxent_mode { 0 } else { opts.test_trials },
            negative_weights_ok: opts.negative_weights_ok,
            gaussian_prior: opts.gaussian_prior,
            sigma: opts.sigma,
            magri_update_rule: opts.magri_update_rule,
            apriori_gap: opts.apriori_gap,
            is_faith,
            total_learning_trials,
            ranking_values,
            rng: Rng::new(GaussianMode::Standard),
            phase: GlaPhase::Learning,
            current_stage: 0,
            current_trial_in_stage: 0,
            trials_completed: 0,
            trial_number: 0,
            learning_start: chrono::Utc::now(),
            bufs,
            test_counts: tableau.forms.iter().map(|f| vec![0usize; f.candidates.len()]).collect(),
            test_trials_completed: 0,
            test_active: vec![false; nc],
            actual_frequency_share: tableau.forms.iter().map(|f| vec![0usize; f.candidates.len()]).collect(),
            selector,
            tableau,
            result: None,
        }
    }

    /// Run up to `max_trials` learning trials. This is the one and only
    /// implementation of the GLA learning loop (the batch path calls it too).
    fn run_learning_chunk(&mut self, max_trials: usize) -> bool {
        if self.selector.is_empty() {
            return self.maybe_start_testing();
        }

        let mut work_done = 0;

        while work_done < max_trials {
            // Check if current stage is exhausted
            if self.current_stage >= self.schedule.stages.len() {
                return self.maybe_start_testing();
            }

            let stage = &self.schedule.stages[self.current_stage];
            if self.current_trial_in_stage >= stage.trials {
                crate::ot_log!("GLA stage {}/{} complete (plast_mark={:.4}, plast_faith={:.4})",
                    self.current_stage + 1, self.schedule.stages.len(),
                    stage.plast_mark, stage.plast_faith);
                self.current_stage += 1;
                self.current_trial_in_stage = 0;
                continue;
            }

            // ── Single trial ────────────────────────────────────────────────
            self.trial_number += 1;
            self.current_trial_in_stage += 1;
            self.trials_completed += 1;
            work_done += 1;

            let (sel_form, sel_cand) = self.selector.select(&mut self.rng);
            self.actual_frequency_share[sel_form][sel_cand] += 1;

            // Generate a form using the current grammar
            let generated = if self.maxent_mode {
                maxent_sample(
                    &self.tableau.forms[sel_form].candidates,
                    &self.ranking_values,
                    &mut self.rng,
                )
            } else {
                ot_evaluate(
                    &self.tableau.forms[sel_form].candidates,
                    &self.ranking_values,
                    &mut self.rng,
                )
            };

            // Update weights and record histories on mismatch
            if generated != sel_cand {
                let rule = UpdateRule {
                    is_faith: &self.is_faith,
                    plasticity: Plasticity { mark: stage.plast_mark, faith: stage.plast_faith },
                    maxent_mode: self.maxent_mode,
                    gaussian_prior: self.gaussian_prior,
                    sigma: self.sigma,
                    negative_weights_ok: self.negative_weights_ok,
                    magri_update_rule: self.magri_update_rule,
                };
                update_ranking_values(
                    &mut self.ranking_values,
                    &self.tableau.forms[sel_form].candidates[generated],
                    &self.tableau.forms[sel_form].candidates[sel_cand],
                    &rule,
                );
                let mismatch = Mismatch {
                    trial_number: self.trial_number,
                    form: sel_form,
                    generated,
                    observed: sel_cand,
                };
                record_mismatch_histories(
                    &mut self.bufs, &self.tableau, &self.ranking_values, mismatch, &rule,
                );
            }

            // Candidate probability history (every trial, not just mismatches)
            record_cand_prob_history(
                &mut self.bufs.cand_prob, &self.tableau, &self.ranking_values, self.trial_number,
            );
        }

        false // not done yet
    }

    fn maybe_start_testing(&mut self) -> bool {
        if self.maxent_mode || self.test_trials == 0 {
            // MaxEnt: exact predictions, no stochastic testing needed
            self.finalize();
            true
        } else {
            self.phase = GlaPhase::Testing;
            false
        }
    }

    fn run_testing_chunk(&mut self, max_trials: usize) -> bool {
        let mut work_done = 0;
        while work_done < max_trials && self.test_trials_completed < self.test_trials {
            for (fi, form) in self.tableau.forms.iter().enumerate() {
                let order = noisy_constraint_order(&self.ranking_values, &mut self.rng);
                let winner = evaluate_with_order(&form.candidates, &order);
                mark_active_constraints(&form.candidates, winner, &order, &mut self.test_active);
                self.test_counts[fi][winner] += 1;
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
        let learning_time_secs = {
            let elapsed = chrono::Utc::now() - self.learning_start;
            elapsed.num_milliseconds() as f64 / 1000.0
        };

        // Compute test probabilities
        let test_probs = if self.maxent_mode {
            maxent_predictions(&self.tableau, &self.ranking_values)
        } else {
            self.test_counts.iter().map(|form_counts| {
                let total: usize = form_counts.iter().sum();
                if total == 0 {
                    vec![0.0; form_counts.len()]
                } else {
                    form_counts.iter().map(|&c| c as f64 / total as f64).collect()
                }
            }).collect()
        };

        let (error_term, total_rivals) = compute_error_term(&self.tableau, &test_probs);
        let likelihood = calculate_log_likelihood(&self.tableau, &test_probs);
        let log_likelihood = likelihood.value;
        crate::ot_log!("GLA ({}) DONE: log_likelihood = {:.6}",
            if self.maxent_mode { "MaxEnt" } else { "StochasticOT" }, log_likelihood);

        self.phase = GlaPhase::Done;
        self.result = Some(GlaResult {
            ranking_values: self.ranking_values.clone(),
            test_probs,
            log_likelihood,
            maxent_mode: self.maxent_mode,
            schedule_description: self.schedule.format_description(),
            test_trials: self.test_trials,
            gaussian_prior: self.gaussian_prior,
            sigma: self.sigma,
            magri_update_rule: self.magri_update_rule,
            negative_weights_ok: self.negative_weights_ok,
            error_term,
            total_rivals,
            zero_probability_warning: likelihood.includes_zero_probability,
            warnings: self.selector.exact_fallback_warning().into_iter().collect(),
            actual_frequency_share: self.actual_frequency_share.clone(),
            learning_time_secs,
            apriori: self.apriori.clone(),
            apriori_gap: self.apriori_gap,
            history: self.bufs.history.take(),
            full_history: self.bufs.full_history.take(),
            candidate_prob_history: self.bufs.cand_prob.take(),
            // VB6 never sets mActive for MaxEnt (no noisy testing).
            active_constraints: self.test_active.clone(),
        });
    }
}

impl crate::learning::runner::ChunkedRunner for GlaRunner {
    fn run_chunk(&mut self, max_work: usize) -> Result<bool, crate::error::OtError> {
        Ok(GlaRunner::run_chunk(self, max_work))
    }

    fn progress(&self) -> [f64; 2] {
        let p = GlaRunner::progress(self);
        [p[0], p[1]]
    }
}

// ─── GlaMultipleRunsRunner ────────────────────────────────────────────────────

/// Chunked runner for the "Run N times & Download" (CollateRuns) workflow.
///
/// Each `run_chunk(max_runs)` call completes up to `max_runs` full GLA runs,
/// yielding control to the browser between calls for progress updates.
/// Progress is reported as [runs_completed, run_count].
#[wasm_bindgen]
pub struct GlaMultipleRunsRunner {
    tableau: Tableau,
    schedule: LearningSchedule,
    apriori: Vec<Vec<bool>>,
    run_opts: crate::GlaOptions,
    run_count: usize,
    runs_completed: usize,
    output: String,
}

#[wasm_bindgen]
impl GlaMultipleRunsRunner {
    #[wasm_bindgen(constructor)]
    pub fn new(text: &str, run_count: u32, opts: &crate::GlaOptions) -> Result<GlaMultipleRunsRunner, OtError> {
        let GlaInputs { tableau, schedule, apriori } = GlaInputs::prepare(text, opts)?;
        let run_opts = collate_run_opts(opts);
        let run_count = run_count as usize;

        Ok(GlaMultipleRunsRunner {
            tableau,
            schedule,
            apriori,
            run_opts,
            run_count,
            runs_completed: 0,
            output: String::new(),
        })
    }

    /// Run up to `max_runs` complete GLA runs. Returns true when all runs are done.
    pub fn run_chunk(&mut self, max_runs: usize) -> bool {
        let end = (self.runs_completed + max_runs).min(self.run_count);
        for run_idx in (self.runs_completed + 1)..=end {
            let result = self.tableau.run_gla_with_schedule(&self.schedule, &self.apriori, &self.run_opts);
            crate::output::gla::append_collate_run(&self.tableau, run_idx, &result, &mut self.output);
        }
        self.runs_completed = end;
        self.runs_completed >= self.run_count
    }

    /// Progress as [completed_runs, total_runs].
    pub fn progress(&self) -> Vec<f64> {
        vec![self.runs_completed as f64, self.run_count as f64]
    }

    /// Extract the final collated output. Only valid after `run_chunk` returns true.
    pub fn take_result(&mut self) -> String {
        std::mem::take(&mut self.output)
    }
}

impl crate::learning::runner::ChunkedRunner for GlaMultipleRunsRunner {
    fn run_chunk(&mut self, max_work: usize) -> Result<bool, crate::error::OtError> {
        Ok(GlaMultipleRunsRunner::run_chunk(self, max_work))
    }

    fn progress(&self) -> [f64; 2] {
        let p = GlaMultipleRunsRunner::progress(self);
        [p[0], p[1]]
    }
}

// ─── Tests ────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod tests {
    use crate::learning::schedule::LearningSchedule;
    use crate::tableau::Tableau;

    fn load_tiny() -> String {
        std::fs::read_to_string("../examples/TinyIllustrativeFile.txt")
            .expect("Failed to load examples/TinyIllustrativeFile.txt")
    }

    #[test]
    fn test_gla_sot_runs() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001, test_trials: 200,
            ..Default::default()
        });

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(result.get_ranking_value(c).is_finite(), "ranking value {} should be finite", c);
        }
        assert!(result.log_likelihood().is_finite());
    }

    #[test]
    fn test_gla_maxent_runs() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            maxent_mode: true, cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001,
            test_trials: 0, ..Default::default()
        });

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(result.get_ranking_value(c).is_finite(), "weight {} should be finite", c);
            assert!(result.get_ranking_value(c) >= 0.0, "weight {} should be >= 0 by default", c);
        }
        assert!(result.log_likelihood().is_finite());
    }

    #[test]
    fn test_gla_maxent_probs_sum_to_one() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            maxent_mode: true, cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001,
            test_trials: 0, ..Default::default()
        });

        for fi in 0..tableau.form_count() {
            let form = tableau.get_form(fi).unwrap();
            let total: f64 = (0..form.candidate_count())
                .map(|ci| result.get_test_prob(fi, ci))
                .sum();
            assert!((total - 1.0).abs() < 1e-9, "MaxEnt probs for form {} should sum to 1, got {}", fi, total);
        }
    }

    #[test]
    fn test_gla_sot_initial_values_100() {
        // StochasticOT should start at 100 (Boersma's canonical value)
        // After 0 cycles, values should still be 100
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            cycles: 0, initial_plasticity: 2.0, final_plasticity: 0.001, test_trials: 100,
            ..Default::default()
        });
        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert_eq!(result.get_ranking_value(c), 100.0,
                "StochasticOT should start at 100, got {}", result.get_ranking_value(c));
        }
    }

    #[test]
    fn test_gla_maxent_initial_values_zero() {
        // MaxEnt should start at 0
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            maxent_mode: true, cycles: 0, initial_plasticity: 2.0, final_plasticity: 0.001,
            test_trials: 0, ..Default::default()
        });
        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert_eq!(result.get_ranking_value(c), 0.0,
                "MaxEnt should start at 0, got {}", result.get_ranking_value(c));
        }
    }

    #[test]
    fn test_gla_maxent_gaussian_prior_runs() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            maxent_mode: true, cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001,
            test_trials: 0, gaussian_prior: true, ..Default::default()
        });

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(result.get_ranking_value(c).is_finite(), "weight {} should be finite with prior", c);
        }
        assert!(result.log_likelihood().is_finite());
        assert!(result.gaussian_prior(), "gaussian_prior() should be true");
        assert_eq!(result.sigma(), 1.0, "sigma() should be 1.0");
    }

    #[test]
    fn test_gla_sot_magri_update_rule_runs() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001, test_trials: 200,
            magri_update_rule: true, ..Default::default()
        });

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(result.get_ranking_value(c).is_finite(),
                "ranking value {} should be finite with Magri rule", c);
        }
        assert!(result.log_likelihood().is_finite());

        let output = result.format_output(&tableau, "test.txt");
        assert!(output.contains("The Magri update rule was employed."),
            "output should mention Magri update rule");
    }

    #[test]
    fn test_gla_custom_schedule_runs() {
        // A custom schedule with separate M/F plasticity should run without errors
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule_text = "Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n\
                             250\t2\t0.5\t2\t2\n\
                             250\t0.2\t0.05\t2\t2\n";
        let schedule = LearningSchedule::parse(schedule_text).unwrap();
        let result = tableau.run_gla_with_schedule(
            &schedule,
            &[],
            &crate::GlaOptions { test_trials: 200, ..Default::default() },
        );

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(result.get_ranking_value(c).is_finite());
        }
    }

    #[test]
    fn test_gla_multiple_runs_format() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule = LearningSchedule::default_4stage(500, 2.0, 0.001);
        let output = tableau.format_collate_runs_output(
            3,
            &schedule,
            &[],
            &crate::GlaOptions { test_trials: 200, ..Default::default() },
        );

        let nc = tableau.constraint_count();
        let lines: Vec<&str> = output.lines().collect();

        // Count G records
        let g_lines: Vec<&&str> = lines.iter().filter(|l| l.starts_with("G\t")).collect();
        assert_eq!(g_lines.len(), 3 * nc, "should have run_count * nc G records");

        // Count O records (one per rival per form across all runs)
        let o_lines: Vec<&&str> = lines.iter().filter(|l| l.starts_with("O\t")).collect();
        assert!(!o_lines.is_empty(), "should have O records");

        // G records have 4 tab-separated fields
        for line in &g_lines {
            let fields: Vec<&str> = line.split('\t').collect();
            assert_eq!(fields.len(), 4, "G record should have 4 fields: {}", line);
        }

        // O records have 8 tab-separated fields
        for line in &o_lines {
            let fields: Vec<&str> = line.split('\t').collect();
            assert_eq!(fields.len(), 8, "O record should have 8 fields: {}", line);
        }

        // Run indices go from 1 to 3
        for run_idx in 1..=3 {
            let run_str = run_idx.to_string();
            let has_run = lines
                .iter()
                .any(|l| l.starts_with("G\t") && l.split('\t').nth(1) == Some(&run_str));
            assert!(has_run, "should have G records for run {}", run_idx);
        }
    }

    #[test]
    fn test_gla_sot_pairwise_probabilities_structure() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001, test_trials: 200,
            ..Default::default()
        });

        let table = result.format_pairwise_probabilities(&tableau, 5);
        assert!(table.contains("5. Ranking Value to Ranking Probability Conversion"));
        assert!(table.contains("outranking the constraint in the column headings"));

        // Should contain constraint abbreviations
        for c in &tableau.constraints {
            assert!(table.contains(&c.abbrev()), "table should contain abbrev {}", c.abbrev());
        }

        // Should contain probability values (at least "0.5" somewhere)
        assert!(table.contains("0.5") || table.contains("0.9") || table.contains(">.999999"),
            "table should contain probability values");
    }

    #[test]
    fn test_gla_sot_pairwise_probabilities_json() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001, test_trials: 200,
            ..Default::default()
        });

        let json_str = result.pairwise_probabilities_json(&tableau);
        let parsed: serde_json::Value = serde_json::from_str(&json_str).unwrap();

        let headers = parsed["headers"].as_array().unwrap();
        assert_eq!(headers.len(), tableau.constraints.len());

        let matrix = parsed["matrix"].as_array().unwrap();
        // Matrix has n-1 rows (all but last constraint)
        assert_eq!(matrix.len(), tableau.constraints.len() - 1);
        // Each row has n-1 columns (all but first constraint)
        for row in matrix {
            assert_eq!(row.as_array().unwrap().len(), tableau.constraints.len() - 1);
        }

        // Upper triangle should have probability values, lower triangle empty strings
        let first_row = matrix[0].as_array().unwrap();
        assert!(!first_row[0].as_str().unwrap().is_empty(), "first cell should be a probability");

        // Every header should be a constraint abbreviation
        let abbrevs: Vec<String> = (0..tableau.constraints.len())
            .map(|i| tableau.constraints[i].abbrev())
            .collect();
        for h in headers {
            assert!(abbrevs.contains(&h.as_str().unwrap().to_string()));
        }
    }

    #[test]
    fn test_gla_sot_format_output_includes_pairwise() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001, test_trials: 200,
            ..Default::default()
        });

        let output = result.format_output(&tableau, "test.txt");
        assert!(output.contains("5. Ranking Value to Ranking Probability Conversion"),
            "Stochastic OT output should include pairwise probability section");
    }

    #[test]
    fn test_gla_sot_format_output_includes_testing_details() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001, test_trials: 200,
            ..Default::default()
        });

        let output = result.format_output(&tableau, "test.txt");
        assert!(output.contains("3. Testing the Grammar: Details"),
            "Stochastic OT output should include testing details section");
        assert!(output.contains("The grammar was tested for 200 cycles."),
            "should show test cycle count");
        assert!(output.contains("Average error per candidate:"),
            "should show average error");
        assert!(output.contains("Learning time:"),
            "should show learning time");
        assert!(output.contains("Negative weights were not permitted."),
            "should show negative weights status");
    }

    #[test]
    fn test_gla_maxent_format_output_excludes_testing_details() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            maxent_mode: true, cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001,
            test_trials: 0, ..Default::default()
        });

        let output = result.format_output(&tableau, "test.txt");
        assert!(!output.contains("Testing the Grammar: Details"),
            "MaxEnt output should NOT include testing details section");
    }

    #[test]
    fn test_gla_maxent_format_output_excludes_pairwise() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            maxent_mode: true, cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001,
            test_trials: 0, ..Default::default()
        });

        let output = result.format_output(&tableau, "test.txt");
        assert!(!output.contains("Ranking Value to Ranking Probability Conversion"),
            "MaxEnt output should NOT include pairwise probability section");
    }

    #[test]
    fn test_gla_custom_schedule_output_contains_stage_info() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule_text = "Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n\
                             250\t2\t0.5\t2\t2\n\
                             250\t0.2\t0.05\t2\t2\n";
        let schedule = LearningSchedule::parse(schedule_text).unwrap();
        let result = tableau.run_gla_with_schedule(
            &schedule,
            &[],
            &crate::GlaOptions { test_trials: 200, ..Default::default() },
        );
        let output = result.format_output(&tableau, "test.txt");

        // Custom schedule should mention stages in the output
        assert!(output.contains("Custom learning schedule"), "output should mention custom schedule");
        assert!(output.contains("PlastMark"), "output should show PlastMark column");
    }

    #[test]
    fn test_gla_sot_exact_proportions_runs() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001, test_trials: 200,
            exact_proportions: true, ..Default::default()
        });

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(result.get_ranking_value(c).is_finite(),
                "ranking value {} should be finite with exact proportions", c);
        }
        assert!(result.log_likelihood().is_finite());
    }

    #[test]
    fn test_gla_maxent_exact_proportions_runs() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            maxent_mode: true, cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001,
            test_trials: 0, exact_proportions: true, ..Default::default()
        });

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(result.get_ranking_value(c).is_finite(),
                "weight {} should be finite with exact proportions", c);
        }
        assert!(result.log_likelihood().is_finite());
    }

    #[test]
    fn test_gla_sot_history_generation() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule = LearningSchedule::default_4stage(500, 2.0, 0.001);
        let result = tableau.run_gla_with_schedule(
            &schedule,
            &[],
            &crate::GlaOptions { test_trials: 200, generate_history: true, ..Default::default() },
        );

        let history = result.history().expect("history should be Some when generate_history=true");
        let lines: Vec<&str> = history.lines().collect();

        // Header should start with "Trial" and contain constraint abbreviations
        assert!(lines[0].starts_with("Trial\t"), "header should start with Trial");
        let nc = tableau.constraint_count();
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        assert_eq!(header_cols.len(), nc + 1, "header should have Trial + {} constraint columns", nc);

        // Should have at least some data rows (mismatches)
        assert!(lines.len() > 1, "history should have data rows");

        // Each data row should have trial number + nc values
        for line in &lines[1..] {
            let cols: Vec<&str> = line.split('\t').collect();
            assert_eq!(cols.len(), nc + 1, "each row should have {} columns, got {}", nc + 1, cols.len());
            // Trial number should parse as integer
            cols[0].parse::<usize>().expect("trial number should be an integer");
        }
    }

    #[test]
    fn test_gla_history_none_when_disabled() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001, test_trials: 200,
            ..Default::default()
        });
        assert!(result.history().is_none(), "history should be None when generate_history=false");
    }

    #[test]
    fn test_gla_full_history_generation() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule = LearningSchedule::default_4stage(500, 2.0, 0.001);
        let result = tableau.run_gla_with_schedule(
            &schedule,
            &[],
            &crate::GlaOptions { test_trials: 200, generate_full_history: true, ..Default::default() },
        );

        let fh = result.full_history().expect("full_history should be Some when enabled");
        let lines: Vec<&str> = fh.lines().collect();
        let nc = tableau.constraint_count();

        // Header: Trial # \t Input \t Generated \t Heard \t [constraints...]
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        assert_eq!(header_cols.len(), nc + 4, "header should have 4 leading + {} constraint columns", nc);
        assert_eq!(header_cols[0], "Trial #");
        assert_eq!(header_cols[1], "Input");
        assert_eq!(header_cols[2], "Generated");
        assert_eq!(header_cols[3], "Heard");

        // Initial row
        assert!(lines[1].starts_with("(Initial)\t\t\t"), "second line should be initial row");
        let init_cols: Vec<&str> = lines[1].split('\t').collect();
        assert_eq!(init_cols.len(), nc + 4, "initial row should have same column count as header");

        // Data rows (at least some mismatches should occur)
        // StochasticOT: per-constraint delta+value (2 cols each) written first by
        // RankingValueAdjustment, then trial/input/gen/heard + final values by GLACore.
        // Total columns = nc*2 (deltas) + 4 (trial info) + nc (final values) = nc*3 + 4.
        let expected_data_cols = nc * 3 + 4;
        assert!(lines.len() > 2, "should have data rows after header + initial");
        for line in &lines[2..] {
            let cols: Vec<&str> = line.split('\t').collect();
            assert_eq!(cols.len(), expected_data_cols,
                "each data row should have {} columns (nc*3+4), got {}", expected_data_cols, cols.len());
        }
    }

    #[test]
    fn test_gla_full_history_none_when_disabled() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001, test_trials: 200,
            ..Default::default()
        });
        assert!(result.full_history().is_none(), "full_history should be None when disabled");
    }

    #[test]
    fn test_gla_candidate_prob_history_maxent() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let total_cycles = 10;
        let schedule = LearningSchedule::default_4stage(total_cycles, 2.0, 0.001);
        let total_trials = schedule.total_cycles();
        let result = tableau.run_gla_with_schedule(
            &schedule,
            &[],
            &crate::GlaOptions {
                maxent_mode: true, test_trials: 0, generate_candidate_prob_history: true,
                ..Default::default()
            },
        );

        let cph = result.candidate_prob_history()
            .expect("candidate_prob_history should be Some when enabled in MaxEnt mode");
        let lines: Vec<&str> = cph.lines().collect();

        // Header: Trial # + one column per candidate across all forms
        assert!(lines[0].starts_with("Trial #\t"), "header should start with Trial #");
        let total_cands: usize = (0..tableau.form_count())
            .map(|fi| tableau.get_form(fi).unwrap().candidate_count())
            .sum();
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        assert_eq!(header_cols.len(), total_cands + 1,
            "header should have Trial # + {} candidate columns", total_cands);

        // Each header column (except first) should contain " -> "
        for col in &header_cols[1..] {
            assert!(col.contains(" -> "), "column '{}' should contain ' -> '", col);
        }

        // Initial row
        assert!(lines[1].starts_with("(initial)"), "second line should be initial row");

        // Data rows: one per trial (not just mismatches)
        let data_lines = lines.len() - 2; // minus header and initial
        assert_eq!(data_lines, total_trials,
            "should have one data row per trial ({}), got {}", total_trials, data_lines);

        // Each data row should have correct column count
        for line in &lines[2..] {
            let cols: Vec<&str> = line.split('\t').collect();
            assert_eq!(cols.len(), total_cands + 1);
            cols[0].parse::<usize>().expect("trial number should be an integer");
        }
    }

    #[test]
    fn test_gla_candidate_prob_history_none_when_disabled() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_gla(&crate::GlaOptions {
            maxent_mode: true, cycles: 50, initial_plasticity: 2.0, final_plasticity: 0.001,
            test_trials: 0, ..Default::default()
        });
        assert!(result.candidate_prob_history().is_none(),
            "candidate_prob_history should be None when not requested");
    }

    #[test]
    fn test_gla_candidate_prob_history_none_for_stochastic_ot() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule = LearningSchedule::default_4stage(10, 2.0, 0.001);
        // Even with generate_candidate_prob_history=true, SOT should not produce it
        let result = tableau.run_gla_with_schedule(
            &schedule,
            &[],
            &crate::GlaOptions {
                test_trials: 200, generate_candidate_prob_history: true,
                ..Default::default()
            },
        );
        assert!(result.candidate_prob_history().is_none(),
            "candidate_prob_history should be None in Stochastic OT mode");
    }

    #[test]
    fn test_gla_apriori_enforces_initial_gap() {
        // VB6 v2.7: a priori enforcement only happens during initialization, not
        // during learning. Verify the initial ranking values satisfy the gap.
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let nc = tableau.constraint_count();
        if nc < 2 {
            return; // Need at least 2 constraints
        }

        // table[0][1] = true means constraint 0 a priori dominates constraint 1
        let mut apriori = vec![vec![false; nc]; nc];
        apriori[0][1] = true;

        let gap = 20.0;
        // Use 0 cycles so we only get initialization, not learning
        let result = tableau.run_gla_with_schedule(
            &crate::learning::schedule::LearningSchedule::default_4stage(0, 2.0, 0.001),
            &apriori,
            &crate::GlaOptions { test_trials: 0, apriori_gap: gap, ..Default::default() },
        );

        let rv0 = result.get_ranking_value(0);
        let rv1 = result.get_ranking_value(1);
        assert!(
            rv0 - rv1 >= gap - 0.001,
            "initial a priori gap not satisfied: rv[0]={rv0:.3}, rv[1]={rv1:.3}, required gap={gap}"
        );
    }

    #[test]
    fn test_gla_runner_completes() {
        let text = load_tiny();
        let opts = crate::GlaOptions {
            cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001, test_trials: 200,
            ..Default::default()
        };
        let mut runner = super::GlaRunner::new(&text, &opts).unwrap();

        // Run in small chunks until done
        let mut iterations = 0;
        while !runner.run_chunk(100) {
            iterations += 1;
            let p = runner.progress();
            assert!(p[0] <= p[1], "completed should not exceed total");
            assert!(iterations < 10_000, "should complete in bounded iterations");
        }
        assert!(iterations > 0, "should take multiple chunks");

        let result = runner.take_result();
        let nc = Tableau::parse(&text).unwrap().constraint_count();
        for c in 0..nc {
            assert!(result.get_ranking_value(c).is_finite());
        }
        assert!(result.log_likelihood().is_finite());
    }

    #[test]
    fn test_gla_runner_maxent_completes() {
        let text = load_tiny();
        let opts = crate::GlaOptions {
            maxent_mode: true, cycles: 500, initial_plasticity: 2.0, final_plasticity: 0.001,
            test_trials: 0, ..Default::default()
        };
        let mut runner = super::GlaRunner::new(&text, &opts).unwrap();

        while !runner.run_chunk(100) {}

        let result = runner.take_result();
        assert!(result.log_likelihood().is_finite());
        assert!(result.is_maxent_mode());
    }

    /// Two candidates for one input, observed 70/30. Candidate "A" (70) violates
    /// C1 only; candidate "B" (30) violates C2 only. Both online and batch MaxEnt
    /// must therefore give C2 a larger weight than C1.
    const SEVENTY_THIRTY_TABLEAU: &str =
        "\t\t\tC1\tC2\n\t\t\tC1\tC2\nx\tA\t70\t1\t\n\tB\t30\t\t1\n";

    /// Regression test for the online MaxEnt sign bug: run through the chunked
    /// runner (the web path) it must move weights toward the batch optimum.
    #[test]
    fn test_gla_runner_maxent_approaches_batch_maxent() {
        let tableau = Tableau::parse(SEVENTY_THIRTY_TABLEAU).unwrap();

        // Batch MaxEnt optimum: P(A) = 0.7, so w(C2) - w(C1) = ln(7/3) ~ 0.85.
        let batch = tableau.run_maxent(&crate::MaxEntOptions { iterations: 500, ..Default::default() }).unwrap();
        assert!(batch.get_weight(1) > batch.get_weight(0));
        assert!((batch.get_predicted_prob(0, 0) - 0.7).abs() < 0.02);

        let opts = crate::GlaOptions {
            maxent_mode: true, cycles: 20_000, initial_plasticity: 0.5, final_plasticity: 0.01,
            test_trials: 0, ..Default::default()
        };
        let mut runner = super::GlaRunner::new(SEVENTY_THIRTY_TABLEAU, &opts).unwrap();
        while !runner.run_chunk(1_000) {}
        let online = runner.take_result();

        assert!(
            online.get_ranking_value(1) > online.get_ranking_value(0),
            "online MaxEnt should weight C2 above C1 (sign bug?): {} vs {}",
            online.get_ranking_value(0), online.get_ranking_value(1),
        );
        let p_a = online.get_test_prob(0, 0);
        assert!((p_a - 0.7).abs() < 0.12, "online P(A) = {p_a}, expected near 0.7");
    }

    /// One form, winner "x" violates only C2, rival "y" violates only C1.
    fn two_candidate_tableau() -> Tableau {
        Tableau::parse("\t\t\tC1\tC2\n\t\t\tC1\tC2\na\tx\t1\t\t1\n\ty\t1\t1\t\n").unwrap()
    }

    #[test]
    fn test_active_constraint_is_the_one_decisive_under_that_order() {
        let tableau = two_candidate_tableau();
        let candidates = &tableau.forms[0].candidates;
        // C1 >> C2: x wins, C1 is decisive.
        let mut active = vec![false; 2];
        let winner = super::evaluate_with_order(candidates, &[0, 1]);
        assert_eq!(winner, 0);
        super::mark_active_constraints(candidates, winner, &[0, 1], &mut active);
        assert_eq!(active, vec![true, false]);
        // Another noisy evaluation with C2 >> C1: y wins, C2 decisive; marks accumulate.
        let winner = super::evaluate_with_order(candidates, &[1, 0]);
        assert_eq!(winner, 1);
        super::mark_active_constraints(candidates, winner, &[1, 0], &mut active);
        assert_eq!(active, vec![true, true]);
    }

    #[test]
    fn test_error_denominator_counts_candidates_plus_forms() {
        let tableau = two_candidate_tableau();
        let (_, total_rivals) = super::compute_error_term(&tableau, &[vec![0.5, 0.5]]);
        assert_eq!(total_rivals, 3); // 2 candidates + 1 form (VB6 boersma.frm:3121)
    }

    /// VB6 crash site: exact proportions with whole frequencies (`boersma.frm:2555`).
    #[test]
    fn test_exact_proportions_with_whole_frequencies_is_an_error() {
        let opts = crate::GlaOptions { exact_proportions: true, ..Default::default() };
        let err = super::GlaInputs::prepare(SEVENTY_THIRTY_TABLEAU, &opts).err().unwrap();
        assert_eq!(err.code(), "gla_exact_proportions");
        assert_eq!(super::GlaRunner::new(SEVENTY_THIRTY_TABLEAU, &opts).err().unwrap().code(), "gla_exact_proportions");
    }

    /// Fractional frequencies: VB6 shows a MsgBox and continues, so this is a warning.
    #[test]
    fn test_exact_proportions_with_fractional_frequencies_warns() {
        let text = "\t\t\tC1\tC2\n\t\t\tC1\tC2\nx\tA\t0.5\t1\t\n\tB\t0.25\t\t1\n";
        let opts = crate::GlaOptions {
            cycles: 100, test_trials: 10, exact_proportions: true, ..Default::default()
        };
        let mut runner = super::GlaRunner::new(text, &opts).unwrap();
        while !runner.run_chunk(1_000) {}
        assert_eq!(runner.take_result().warnings().len(), 1);
    }
}
