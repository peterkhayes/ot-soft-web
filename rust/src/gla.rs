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

use crate::duplicates::{MergedFrequency, duplicate_violations_warning};
use crate::error::OtError;
use crate::learning::exemplars::{ExemplarSelector, Precision, has_only_whole_frequencies};
use crate::learning::initial_rankings::{InitialRankingSpec, InitialValues, initial_values};
use crate::learning::likelihood::calculate_log_likelihood;
use crate::learning::rng::{GaussianMode, Rng};
use crate::learning::schedule::LearningSchedule;
use crate::options::AxisMode;
use crate::options::DuplicateHandling;
use crate::output::text_print::four_dec_places;
use crate::tableau::Tableau;
use crate::vb6::num::{print_double, print_single, str_double, to_single};
use crate::vb6::sort::descending_slot_order;
use wasm_bindgen::prelude::*;

/// Field separator of the history files (VB6 `vbTab`).
const TAB: char = '\t';

// ─── OT Evaluation (Stochastic OT) ──────────────────────────────────────────
//
// Reproduces VB6 DetermineSelectionPointsAndSort + GenerateAFormStochasticOT.

/// Standard deviation of VB6 `Gaussian()` (boersma.frm:2919-2955): it returns
/// 2 x N(0,1), so evaluation noise is always 2, for every constraint and stage.
/// The schedule's noise columns are shown in progress only, never used.
const VB6_EVALUATION_NOISE_SD: f64 = 2.0;

/// Draw a noisy ranking (VB6 `LocalRankingValue = RankingValue + Gaussian`) and
/// return the constraint indices sorted from highest to lowest noisy value.
///
/// Reproduces `DetermineSelectionPointsAndSort` (`boersma.frm:2489-2526`) and
/// `FormAGrammarAgain` (`:3393-3420`): one Gaussian per constraint, in
/// constraint order, then VB6's exchange sort.
fn noisy_constraint_order(ranking_values: &[f64], rng: &mut Rng) -> Vec<usize> {
    let noisy_rv: Vec<f64> = ranking_values
        .iter()
        .map(|&rv| rv + VB6_EVALUATION_NOISE_SD * rng.gaussian())
        .collect();
    descending_slot_order(&noisy_rv)
}

/// King-of-the-hill OT evaluation under a constraint order (highest first).
/// VB6 `GenerateAFormStochasticOT` (`boersma.frm:2592-2616`) / `GenerateAFormForTest`.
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
// Reproduces VB6 boersma.frm:MaxEntSampledCandidate (2627-2689). Its local
// arrays (Harmony, eHarmony, Probability, Z, the random number and the running
// total) are all `Single`, so each intermediate is rounded to f32.

/// VB6 `Harmony`/`eHarmony`/`Probability` for one form (`:2640-2667`), as `Single`s.
///
/// Fails with [`OtError::GlaMaxEntZeroNormalizer`] where VB6 has `If Z = 0 Then Stop` (`:2667`),
/// and with [`OtError::GlaMaxEntExpOverflow`] where `Exp(-harmony)` overflows the `Single` it is
/// stored in (runtime error 6; only possible with negative weights).
fn maxent_single_probabilities(
    input: &str,
    candidates: &[crate::tableau::Candidate],
    weights: &[f64],
) -> Result<Vec<f64>, OtError> {
    let e_harmonies = candidates
        .iter()
        .map(|cand| {
            let harmony = weights
                .iter()
                .zip(&cand.violations)
                .fold(0.0, |h, (&w, &v)| to_single(h + f64::from(v) * w));
            let exponential = (-harmony).exp();
            if exponential > f64::from(f32::MAX) {
                return Err(OtError::GlaMaxEntExpOverflow {
                    input: input.to_string(),
                });
            }
            Ok(to_single(exponential))
        })
        .collect::<Result<Vec<f64>, OtError>>()?;
    let z = e_harmonies.iter().fold(0.0, |z, &e| to_single(z + e));
    if z == 0.0 {
        return Err(OtError::GlaMaxEntZeroNormalizer {
            input: input.to_string(),
        });
    }
    Ok(e_harmonies.iter().map(|&e| to_single(e / z)).collect())
}

/// VB6 accumulation loop (`:2675-2688`): the first candidate whose running
/// `Single` total reaches `draw`. Fails with [`OtError::GlaMaxEntSamplingFellThrough`]
/// where VB6 falls out of the loop to `Stop`.
fn sample_by_accumulated_probability(
    input: &str,
    probabilities: &[f64],
    draw: f64,
) -> Result<usize, OtError> {
    let mut accumulated = 0.0;
    for (ci, &p) in probabilities.iter().enumerate() {
        accumulated = to_single(accumulated + p);
        if accumulated >= draw {
            return Ok(ci);
        }
    }
    Err(OtError::GlaMaxEntSamplingFellThrough {
        input: input.to_string(),
    })
}

/// Sample a candidate of `form` from the MaxEnt grammar. The RNG is drawn only
/// after the `Z = 0` check, as in VB6, and the draw is a `Single` (`Rnd()`).
fn maxent_sample(
    form: &crate::tableau::InputForm,
    weights: &[f64],
    rng: &mut Rng,
) -> Result<usize, OtError> {
    let probabilities = maxent_single_probabilities(&form.input, &form.candidates, weights)?;
    let draw = to_single(rng.uniform());
    sample_by_accumulated_probability(&form.input, &probabilities, draw)
}

// ─── MaxEnt Exact Probabilities ──────────────────────────────────────────────
//
// Reproduces VB6 boersma.frm:GenerateMaxEntPredictions.
// Returns predicted probability for each candidate in each form, as the `Single`s VB6 stores
// in `mPercentageGenerated` (same arithmetic as the sampler). VB6 ends the program on `Z = 0`
// (`Close: End`) and crashes on `Exp` overflow; both are errors here.

fn maxent_predictions(tableau: &Tableau, weights: &[f64]) -> Result<Vec<Vec<f64>>, OtError> {
    tableau
        .forms
        .iter()
        .map(|form| maxent_single_probabilities(&form.input, &form.candidates, weights))
        .collect()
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
// Reproduces VB6 boersma.frm:AdjustAPrioriRankings_Up (2118). VB6 calls it once, at
// initialization (1436), in both Stochastic OT and MaxEnt modes. The in-learning calls
// (`AdjustAPrioriRankings_Up/_Down`, 2869 and 2888) are commented out, and
// `AdjustAPrioriRankings_Down` (2169) is never called, so it is not ported.
//
// table[i][j] = true means constraint i a priori dominates constraint j (i >> j),
// so ranking_values[i] must be >= ranking_values[j] + gap.

/// Raise dominators until all a priori gaps are satisfied. Loops until stable.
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
        if !changed {
            break;
        }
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
    /// The learning schedule in effect (after any exact-proportions rounding), for the
    /// "Schedule for GLA Parameters" table.
    pub(crate) schedule: LearningSchedule,
    /// VB6 `mReportedNumberOfDataPresentations`: the total shown as "learning trials".
    pub(crate) reported_learning_trials: usize,
    /// Whether data were presented in exact proportions (after VB6's fallback to off).
    pub(crate) exact_proportions: bool,
    /// What was done about candidates with identical violations. Per-candidate data here refer
    /// to [`GlaResult::effective_tableau`].
    pub(crate) duplicates: DuplicateHandling,
    /// Initial values before any a priori adjustment (VB6 `mInitialRankingValue`).
    pub(crate) initial_values: Vec<f64>,
    /// VB6 `InitialRankingChoice = AllSame`: the report then skips the initial-values table.
    pub(crate) initial_values_all_same: bool,
    /// Candidates generated per form in the grammar test (VB6 `mNumberGenerated`).
    pub(crate) test_counts: Vec<Vec<usize>>,
    /// Settings of the approximate tableaux (see [`crate::GlaOptions`]).
    pub(crate) include_tableaux: bool,
    pub(crate) axis_mode: AxisMode,
    pub(crate) sort_candidates_by_harmony: bool,
    /// Parameters stored for output formatting
    pub(crate) test_trials: usize,
    /// Gaussian prior (MaxEnt mode only) and its per-constraint mu / sigma (VB6 mMu, mSigma).
    pub(crate) gaussian_prior: bool,
    pub(crate) prior_mu: Vec<f64>,
    pub(crate) prior_sigma: Vec<f64>,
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
            schedule: LearningSchedule::default_4stage(0, 0.0, 0.0),
            reported_learning_trials: 0,
            exact_proportions: false,
            duplicates: DuplicateHandling::Ignore,
            initial_values: Vec::new(),
            initial_values_all_same: true,
            test_counts: Vec::new(),
            include_tableaux: false,
            axis_mode: AxisMode::default(),
            sort_candidates_by_harmony: true,
            test_trials: 0,
            gaussian_prior: false,
            prior_mu: Vec::new(),
            prior_sigma: Vec::new(),
            magri_update_rule: false,
            negative_weights_ok: false,
            error_term: 0.0,
            total_rivals: 0,
            zero_probability_warning: false,
            warnings: Vec::new(),
            actual_frequency_share: Vec::new(),
            learning_time_secs: 0.0,
            history: None,
            full_history: None,
            candidate_prob_history: None,
            active_constraints: Vec::new(),
        }
    }
}

#[wasm_bindgen]
impl GlaResult {
    /// The tableau the run worked on, whose candidates the per-candidate results refer to:
    /// `tableau` (as parsed) with duplicates merged if the options said so.
    pub fn effective_tableau(&self, tableau: &Tableau) -> Tableau {
        tableau.with_gla_duplicates_handled(self.duplicates)
    }

    pub fn get_ranking_value(&self, constraint_index: usize) -> f64 {
        self.ranking_values
            .get(constraint_index)
            .copied()
            .unwrap_or(0.0)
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

    /// The report's log-likelihood "Caution" line, when attested values got zero probability.
    pub fn likelihood_caution(&self) -> Option<String> {
        self.zero_probability_warning
            .then(|| crate::learning::likelihood::ZERO_PROBABILITY_CAUTION.to_string())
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
        self.active_constraints
            .get(constraint_index)
            .copied()
            .unwrap_or(false)
    }
}

// ─── Main GLA Algorithm ───────────────────────────────────────────────────────

/// Parsed and validated inputs for a GLA run (shared by every WASM entry point).
pub(crate) struct GlaInputs {
    /// As parsed: the runner merges duplicates, and reports need the original.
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
        let apriori = crate::options::parse_gla_apriori(&tableau, opts)?.table;
        tableau.validate_gla_options(opts)?;
        Ok(GlaInputs {
            tableau,
            schedule,
            apriori,
        })
    }
}

impl Tableau {
    /// Reject inputs where VB6 GLA crashes.
    ///
    /// Exact proportions with whole-number frequencies reaches `Print #DebugFile` on a
    /// file that was never opened (`boersma.frm:2555`, runtime error 52). With a
    /// fractional frequency VB6 instead turns the option off (a warning, not an error).
    pub(crate) fn validate_gla_options(&self, opts: &crate::GlaOptions) -> Result<(), OtError> {
        // VB6 checks the frequencies after merging, which can make them whole.
        if opts.exact_proportions
            && has_only_whole_frequencies(&self.with_gla_duplicates_handled(opts.duplicates))
        {
            return Err(OtError::GlaExactProportions);
        }
        Ok(())
    }

    /// The tableau GLA learns from once the duplicate-violations prompt is answered. Merged
    /// frequencies are summed, unlike in [`Tableau::with_duplicates_handled`].
    fn with_gla_duplicates_handled(&self, handling: DuplicateHandling) -> Tableau {
        match handling {
            DuplicateHandling::Ignore => self.clone(),
            DuplicateHandling::Merge => self.amalgamated(MergedFrequency::Sum),
        }
    }
}

/// Build a stripped-down GlaOptions for collate runs (no history, no schedule/apriori text).
fn collate_run_opts(opts: &crate::GlaOptions) -> crate::GlaOptions {
    crate::GlaOptions {
        generate_history: false,
        generate_full_history: false,
        generate_candidate_prob_history: false,
        learning_schedule: String::new(),
        apriori_text: String::new(),
        ..opts.clone()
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
///
/// `initial_values` are the ranking values/weights before the a priori adjustment: VB6 opens
/// the candidate-probability file (and records its first row) before applying a priori
/// rankings (`boersma.frm:1370-1436`). The full history's "(Initial)" row is added later by
/// [`record_initial_row`], once the a priori adjustment has been applied.
fn init_history_buffers(
    tableau: &Tableau,
    maxent_mode: bool,
    initial_values: &[f64],
    opts: &crate::GlaOptions,
) -> Result<HistoryBuffers, OtError> {
    // `OpenSimpleHistoryFile`: "Trial", then a tab before each abbreviation.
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
        // `OpenFullHistoryFile`: every heading, abbreviations included, is followed by a tab.
        let mut header = String::from("Trial #\tInput\tGenerated\tHeard\t");
        for c in &tableau.constraints {
            header.push_str(&c.abbrev());
            header.push(TAB);
        }
        header.push('\n');
        Some(header)
    } else {
        None
    };

    let cand_prob = if maxent_mode && opts.generate_candidate_prob_history {
        // `OpenCandidateHistoryFile`: each candidate is headed "input -> candidate".
        let mut header = String::from("Trial #");
        for form in &tableau.forms {
            for cand in &form.candidates {
                header.push(TAB);
                header.push_str(&format!("{} -> {}", form.input, cand.form));
            }
        }
        header.push('\n');
        // Initial row: predictions under the initial weights
        header.push_str("(initial)");
        header.push_str(&candidate_probability_cells(&maxent_predictions(
            tableau,
            initial_values,
        )?));
        header.push('\n');
        Some(header)
    } else {
        None
    };

    Ok(HistoryBuffers {
        history,
        full_history,
        cand_prob,
    })
}

/// `Print #file, vbTab; mPercentageGenerated(...)` for every candidate: a tab, then the `Single`
/// as `Print` writes it.
fn candidate_probability_cells(predictions: &[Vec<f64>]) -> String {
    predictions
        .iter()
        .flatten()
        .map(|&p| format!("{TAB}{}", print_single(p as f32)))
        .collect()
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
    /// Per-constraint prior mean and sigma (VB6 `mMu`, `mSigma`).
    prior_mu: &'a [f64],
    prior_sigma: &'a [f64],
    negative_weights_ok: bool,
    magri_update_rule: bool,
}

/// One completed trial: what was selected, what the grammar generated.
#[derive(Clone, Copy)]
struct TrialRecord {
    trial_number: usize,
    /// Index of the selected input form.
    form: usize,
    /// Candidate the grammar generated.
    generated: usize,
    /// Candidate that was observed (selected from the training data).
    observed: usize,
}

/// Update ranking values after a mismatch (generated != observed).
/// Reproduces VB6 `RankingValueAdjustment` (`boersma.frm:2693`).
///
/// MaxEnt: likelihood-based gradient + optional Gaussian prior.
/// StochasticOT: ±plasticity with optional Magri update rule.
///
/// Returns `Err(constraint_index)` where VB6 divides by zero: the prior's `mSigma ^ 2` is 0
/// (runtime error 11, `:2742`/`:2752`).
fn update_ranking_values(
    ranking_values: &mut [f64],
    gen_cand: &crate::tableau::Candidate,
    obs_cand: &crate::tableau::Candidate,
    rule: &UpdateRule,
) -> Result<(), usize> {
    let nc = ranking_values.len();
    if rule.maxent_mode {
        // MaxEnt update (`:2725-2770`). VB6 holds LikelihoodBasedChange, PriorBasedChange and
        // RankingValueChange in `Single` variables, so each is rounded to f32 before the
        // (Double) weight is updated.
        // PriorBasedChange = plasticity * (weight - mu) / sigma² / 2  (per-constraint mu, sigma)
        // The "/2" is "out of the blue" per the VB6 author's comment; reproduced for fidelity.
        for (c, rv) in ranking_values.iter_mut().enumerate() {
            let plast = rule.plasticity.for_constraint(rule.is_faith[c]);
            let gen_v = gen_cand.violations[c] as f64;
            let obs_v = obs_cand.violations[c] as f64;
            let likelihood_change = to_single(plast * (obs_v - gen_v));
            let prior_change = if rule.gaussian_prior {
                let sigma_sq = rule.prior_sigma[c] * rule.prior_sigma[c];
                if sigma_sq == 0.0 {
                    return Err(c);
                }
                to_single(plast * (*rv - rule.prior_mu[c]) / sigma_sq / 2.0)
            } else {
                0.0
            };
            let change = to_single(likelihood_change + prior_change);
            *rv -= change;
            if !rule.negative_weights_ok && *rv < 0.0 {
                *rv = 0.0;
            }
        }
    } else {
        // StochasticOT update (`:2775-2845`): ±plasticity per constraint.
        // Magri update rule: promotion scaled by demoted/promoted ratio
        // (`PromotionAmount` is a `Single`).
        let promo_scale = if rule.magri_update_rule {
            to_single(magri_promotion_amount(gen_cand, obs_cand, nc))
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
    Ok(())
}

/// Add the "(Initial)" row of the full history (VB6 `RecordInitialRankingValues`,
/// `boersma.frm:2209`): the actual starting values, after any a priori adjustment. VB6 prints
/// four tabs, then each `Double` as `Print` writes it, tab-terminated.
fn record_initial_row(bufs: &mut HistoryBuffers, initial_values: &[f64]) {
    if let Some(ref mut buf) = bufs.full_history {
        buf.push_str("(Initial)\t\t\t\t");
        for &v in initial_values {
            buf.push_str(&print_double(v));
            buf.push(TAB);
        }
        buf.push('\n');
    }
}

/// StochasticOT full history: the per-constraint change columns that VB6
/// `RankingValueAdjustment` prints (`:2780-2835`) before the trial's own row. Written on
/// mismatched trials only, after the update. `Print` of a `Double` brings its sign slot and
/// trailing space (`\t 2 \t 102 `); a demotion prints the plasticity as `-` + `Trim(Str())`.
fn record_mismatch_deltas(
    bufs: &mut HistoryBuffers,
    tableau: &Tableau,
    ranking_values: &[f64],
    trial: TrialRecord,
    rule: &UpdateRule,
) {
    let Some(ref mut buf) = bufs.full_history else {
        return;
    };
    if rule.maxent_mode {
        return;
    }
    let candidates = &tableau.forms[trial.form].candidates;
    let gen_cand = &candidates[trial.generated];
    let obs_cand = &candidates[trial.observed];
    for (c, &rv) in ranking_values.iter().enumerate() {
        let gen_v = gen_cand.violations[c];
        let obs_v = obs_cand.violations[c];
        let plast = rule.plasticity.for_constraint(rule.is_faith[c]);
        buf.push(TAB);
        match gen_v.cmp(&obs_v) {
            std::cmp::Ordering::Greater => {
                buf.push_str(&print_double(plast));
                buf.push(TAB);
                buf.push_str(&print_double(rv));
            }
            std::cmp::Ordering::Less => {
                buf.push('-');
                buf.push_str(str_double(plast).trim());
                buf.push(TAB);
                buf.push_str(&print_double(rv));
            }
            std::cmp::Ordering::Equal => buf.push(TAB),
        }
    }
}

/// `Trim(Str(trial))`.
fn trial_label(trial_number: usize) -> String {
    trial_number.to_string()
}

/// `FourDecPlaces` of each ranking value, each preceded by a tab.
fn four_dec_cells(ranking_values: &[f64]) -> String {
    ranking_values
        .iter()
        .map(|&rv| format!("{TAB}{}", four_dec_places(rv)))
        .collect()
}

/// Record a completed trial in the History and FullHistory files. VB6 GLACore
/// (`boersma.frm:2386-2413`) writes a row on *every* trial, matched or not.
fn record_trial_histories(
    bufs: &mut HistoryBuffers,
    tableau: &Tableau,
    ranking_values: &[f64],
    trial: TrialRecord,
) {
    let TrialRecord {
        trial_number,
        form,
        generated,
        observed,
    } = trial;

    if let Some(ref mut buf) = bufs.history {
        buf.push_str(&trial_label(trial_number));
        buf.push_str(&four_dec_cells(ranking_values));
        buf.push('\n');
    }

    if let Some(ref mut buf) = bufs.full_history {
        let form = &tableau.forms[form];
        buf.push_str(&trial_label(trial_number));
        for text in [
            &form.input,
            &form.candidates[generated].form,
            &form.candidates[observed].form,
        ] {
            buf.push(TAB);
            buf.push_str(text);
        }
        buf.push_str(&four_dec_cells(ranking_values));
        buf.push('\n');
    }
}

/// Record candidate probability history for a trial (MaxEnt only, every trial).
fn record_cand_prob_history(
    buf: &mut Option<String>,
    tableau: &Tableau,
    ranking_values: &[f64],
    trial_number: usize,
) -> Result<(), OtError> {
    if let Some(buf) = buf {
        buf.push_str(&trial_label(trial_number));
        buf.push_str(&candidate_probability_cells(&maxent_predictions(
            tableau,
            ranking_values,
        )?));
        buf.push('\n');
    }
    Ok(())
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
    /// Run the Gradual Learning Algorithm with the schedule `opts` describes
    /// (its custom `learning_schedule`, else the default 4-stage schedule).
    /// Reproduces VB6 boersma.frm:GLACore and related subroutines.
    pub fn run_gla(&self, opts: &crate::GlaOptions) -> Result<GlaResult, OtError> {
        let schedule = crate::options::build_gla_schedule(opts)?;
        let apriori = crate::options::parse_gla_apriori(self, opts)?.table;
        self.run_gla_with_schedule(&schedule, &apriori, opts)
    }

    /// Run GLA `run_count` times and format results as `CollateRuns.txt` content.
    ///
    /// Reproduces VB6 `boersma.frm:MultipleRuns`. Each run appends:
    ///   - **G records**: `G\t{run}\t{constraint_name}\t{ranking_value}` (one per constraint)
    ///   - **O records**: `O\t{run}\t{form_idx}\t{input}\t{rival_idx}\t{rival_form}\t{freq}\t{pct_gen}`
    ///     (one per candidate per form, numbered from 1)
    pub fn format_collate_runs_output(
        &self,
        run_count: usize,
        schedule: &LearningSchedule,
        apriori: &[Vec<bool>],
        opts: &crate::GlaOptions,
    ) -> Result<String, OtError> {
        let run_opts = collate_run_opts(opts);
        let mut out = String::new();
        for run_idx in 1..=run_count {
            let result = self.run_gla_with_schedule(schedule, apriori, &run_opts)?;
            crate::output::gla::append_collate_run(self, run_idx, &result, &mut out);
        }
        Ok(out)
    }

    /// Run the Gradual Learning Algorithm with an explicit learning schedule.
    ///
    /// Supports separate plasticity for Markedness vs Faithfulness constraints
    /// (PlastMark / PlastFaith per stage), matching VB6 behavior.
    ///
    /// `apriori`: parsed a priori rankings table (empty = no a priori constraints).
    /// Reproduces VB6 boersma.frm:AdjustAPrioriRankings_Up.
    ///
    /// Fails where VB6 crashes mid-run (see [`OtError::GlaMaxEntZeroNormalizer`]).
    pub fn run_gla_with_schedule(
        &self,
        schedule: &LearningSchedule,
        apriori: &[Vec<bool>],
        opts: &crate::GlaOptions,
    ) -> Result<GlaResult, OtError> {
        // The chunked runner is the single implementation of the learning loop;
        // the batch path just runs it to completion.
        let mut runner =
            GlaRunner::from_parts(self.clone(), schedule.clone(), apriori.to_vec(), opts)?;
        while !runner.run_chunk(usize::MAX)? {}
        Ok(runner.take_result())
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

/// Run settings carried unchanged into [`GlaResult`] for the report.
struct ReportSetup {
    duplicates: DuplicateHandling,
    reported_learning_trials: usize,
    exact_proportions: bool,
    initial_values: Vec<f64>,
    initial_values_all_same: bool,
    include_tableaux: bool,
    axis_mode: AxisMode,
    sort_candidates_by_harmony: bool,
}

/// Chunked GLA runner for interactive progress reporting.
///
/// Holds all algorithm state so learning can be split across multiple
/// `run_chunk` calls, yielding control to the browser between chunks.
#[wasm_bindgen]
pub struct GlaRunner {
    // ── Immutable config ────────────────────────────────────────────────────
    /// With duplicates merged if the options say so (see [`GlaResult::effective_tableau`]).
    tableau: Tableau,
    /// The duplicate-violations prompt, if VB6 would show it.
    duplicate_warnings: Vec<String>,
    schedule: LearningSchedule,
    /// MsgBox texts from reading the a priori file (see `GlaResult::warnings`).
    apriori_warnings: Vec<String>,
    maxent_mode: bool,
    test_trials: usize,
    negative_weights_ok: bool,
    gaussian_prior: bool,
    prior_mu: Vec<f64>,
    prior_sigma: Vec<f64>,
    magri_update_rule: bool,
    is_faith: Vec<bool>,
    total_learning_trials: usize,
    /// What the report needs to say about the run's setup (see [`GlaResult`]).
    report_setup: ReportSetup,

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
        let GlaInputs {
            tableau,
            schedule,
            apriori,
        } = GlaInputs::prepare(text, opts)?;
        Self::from_parts(tableau, schedule, apriori, opts)
    }

    /// Advance up to `max_trials` trials. Returns true when all computation
    /// (learning + testing) is complete.
    ///
    /// Fails where VB6 crashes mid-run (online MaxEnt sampling, `boersma.frm:2667`, `:2688`);
    /// the runner must not be used afterwards.
    pub fn run_chunk(&mut self, max_trials: usize) -> Result<bool, OtError> {
        match self.phase {
            GlaPhase::Learning => self.run_learning_chunk(max_trials),
            GlaPhase::Testing => self.run_testing_chunk(max_trials),
            GlaPhase::Done => Ok(true),
        }
    }

    /// Progress as [completed, total]. During learning, counts learning trials.
    /// During testing, adds test trials to the learning total.
    pub fn progress(&self) -> Vec<f64> {
        let total = (self.total_learning_trials + self.test_trials) as f64;
        let completed = match self.phase {
            GlaPhase::Learning => self.trials_completed as f64,
            GlaPhase::Testing => (self.total_learning_trials + self.test_trials_completed) as f64,
            GlaPhase::Done => total,
        };
        vec![completed, total]
    }

    /// The progress box (VB6 `GLAReportProgress`, then `GLATestGrammar`'s test progress).
    /// Online MaxEnt has no testing phase, so its box keeps the last learning report.
    pub fn progress_text(&self) -> String {
        match self.phase {
            GlaPhase::Testing | GlaPhase::Done if !self.maxent_mode => {
                crate::output::gla::testing_progress_text(
                    self.test_trials_completed,
                    self.test_trials,
                )
            }
            _ => crate::output::gla::learning_progress_text(
                &crate::output::gla::GlaProgress {
                    cycle: self.trials_completed,
                    reported_total: self.report_setup.reported_learning_trials,
                    stage: self.schedule.current_stage(self.current_stage),
                    custom_schedule: !self.schedule.is_default_built,
                    maxent: self.maxent_mode,
                    ranking_values: &self.ranking_values,
                },
                &self.tableau,
            ),
        }
    }

    /// Extract the final GlaResult. Only valid after `run_chunk` returns true.
    /// Panics if called before completion.
    pub fn take_result(&mut self) -> GlaResult {
        self.result
            .take()
            .expect("GlaRunner: take_result called before completion")
    }
}
impl GlaRunner {
    /// Like [`GlaRunner::new`], but drawing from the given VB6 `Rnd` state, to replay a VB6 run
    /// whose post-`Randomize` state is known (seed recovery).
    pub fn with_vb_rnd(
        text: &str,
        opts: &crate::GlaOptions,
        rnd: crate::vb6::rnd::VbRnd,
    ) -> Result<GlaRunner, OtError> {
        let mut runner = Self::new(text, opts)?;
        runner.rng = Rng::from_vb_rnd(GaussianMode::Standard, rnd);
        Ok(runner)
    }

    /// The full history written so far (`None` unless requested), for comparing a partial
    /// replay against a VB6 FullHistory file.
    pub fn full_history_so_far(&self) -> Option<&str> {
        self.bufs.full_history.as_deref()
    }

    /// Build a runner from already-parsed parts. Shared by the WASM constructor
    /// and the batch `Tableau::run_gla_with_schedule`.
    pub(crate) fn from_parts(
        tableau: Tableau,
        schedule: LearningSchedule,
        apriori: Vec<Vec<bool>>,
        opts: &crate::GlaOptions,
    ) -> Result<GlaRunner, OtError> {
        let maxent_mode = opts.maxent_mode;
        let nc = tableau.constraints.len();
        // `GLATestGrammar` divides the generated counts by their total, 0 / 0 without test trials.
        if !maxent_mode && opts.test_trials == 0 {
            return Err(OtError::GlaNoTestTrials);
        }
        // `GLAPreliminaries` handles duplicates before anything else reads the candidates.
        let duplicate_warnings = duplicate_violations_warning(&tableau);
        let tableau = tableau.with_gla_duplicates_handled(opts.duplicates);
        let is_faith: Vec<bool> = tableau
            .constraints
            .iter()
            .map(|c| c.is_faithfulness())
            .collect();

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
        // VB6 reports the typed cycle count for the default schedule (not 4 x floor(cycles / 4)),
        // the stage total for a custom one, and the rounded total under exact proportions.
        let reported_learning_trials = if schedule.is_default_built
            && selector.exact_pool_size().is_none()
            && opts.cycles / 4 * 4 == total_learning_trials
        {
            opts.cycles
        } else {
            total_learning_trials
        };

        // Initialize ranking values / weights (`InitialRankingValues`, `boersma.frm:1458`; VB6
        // runs it after FrequencyThresholds and before the history files are opened).
        let InitialValues {
            values: mut ranking_values,
            mu: prior_mu,
            sigma: prior_sigma,
        } = initial_values(&InitialRankingSpec {
            choice: opts.initial_rankings,
            custom_mark: opts.custom_rank_mark,
            custom_faith: opts.custom_rank_faith,
            file_text: &opts.initial_rankings_text,
            is_faith: &is_faith,
            maxent_mode,
            gaussian_prior: opts.gaussian_prior,
        })?;
        let initial_values_before_apriori = ranking_values.clone();

        // History files are opened first (`boersma.frm:1370-1400`), then a priori rankings are
        // applied once, via AdjustAPrioriRankings_Up only, in MaxEnt mode too (`:1436`).
        let mut bufs = init_history_buffers(&tableau, maxent_mode, &ranking_values, opts)?;
        if !apriori.is_empty() {
            adjust_apriori_up(&mut ranking_values, &apriori, opts.apriori_gap);
        }
        record_initial_row(&mut bufs, &ranking_values);

        crate::ot_log!(
            "Starting GLA ({}) with {} constraints, {} training exemplars, {} cycles",
            if maxent_mode {
                "MaxEnt"
            } else {
                "StochasticOT"
            },
            nc,
            pool_size,
            schedule.total_cycles()
        );

        Ok(GlaRunner {
            schedule,
            duplicate_warnings,
            apriori_warnings: crate::options::parse_gla_apriori(&tableau, opts)?.warnings,
            maxent_mode,
            test_trials: if maxent_mode { 0 } else { opts.test_trials },
            negative_weights_ok: opts.negative_weights_ok,
            gaussian_prior: opts.gaussian_prior,
            prior_mu,
            prior_sigma,
            magri_update_rule: opts.magri_update_rule,
            is_faith,
            total_learning_trials,
            report_setup: ReportSetup {
                duplicates: opts.duplicates,
                reported_learning_trials,
                exact_proportions: selector.exact_pool_size().is_some(),
                initial_values: initial_values_before_apriori,
                initial_values_all_same: crate::learning::initial_rankings::effective_choice(
                    opts.initial_rankings,
                    opts.gaussian_prior,
                ) == crate::InitialRankings::AllSame,
                include_tableaux: opts.include_tableaux && !maxent_mode,
                axis_mode: opts.axis_mode,
                sort_candidates_by_harmony: opts.sort_candidates_by_harmony,
            },
            ranking_values,
            rng: Rng::new(GaussianMode::Standard),
            phase: GlaPhase::Learning,
            current_stage: 0,
            current_trial_in_stage: 0,
            trials_completed: 0,
            trial_number: 0,
            learning_start: chrono::Utc::now(),
            bufs,
            test_counts: tableau
                .forms
                .iter()
                .map(|f| vec![0usize; f.candidates.len()])
                .collect(),
            test_trials_completed: 0,
            test_active: vec![false; nc],
            actual_frequency_share: tableau
                .forms
                .iter()
                .map(|f| vec![0usize; f.candidates.len()])
                .collect(),
            selector,
            tableau,
            result: None,
        })
    }

    /// Run up to `max_trials` learning trials. This is the one and only
    /// implementation of the GLA learning loop (the batch path calls it too).
    ///
    /// Transcribes VB6 `GLACore` (`boersma.frm:2316-2478`) in its order, which
    /// fixes the order of RNG draws: (Stochastic OT) the noisy grammar first, then the
    /// exemplar, then (MaxEnt) the sampling draw.
    fn run_learning_chunk(&mut self, max_trials: usize) -> Result<bool, OtError> {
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
                crate::ot_log!(
                    "GLA stage {}/{} complete (plast_mark={:.4}, plast_faith={:.4})",
                    self.current_stage + 1,
                    self.schedule.stages.len(),
                    stage.plast_mark,
                    stage.plast_faith
                );
                self.current_stage += 1;
                self.current_trial_in_stage = 0;
                continue;
            }

            // ── Single trial ────────────────────────────────────────────────
            self.trial_number += 1;
            self.current_trial_in_stage += 1;
            self.trials_completed += 1;
            work_done += 1;

            // Stochastic OT forms its noisy grammar before choosing the exemplar
            // (`DetermineSelectionPointsAndSort` `:2489`, before SelectExemplars `:2528`; the task notes `2373` before `2380`).
            let noisy_order = (!self.maxent_mode)
                .then(|| noisy_constraint_order(&self.ranking_values, &mut self.rng));

            let (sel_form, sel_cand) = self.selector.select(&mut self.rng);
            self.actual_frequency_share[sel_form][sel_cand] += 1;

            // Generate a form using the current grammar
            let form = &self.tableau.forms[sel_form];
            let generated = match &noisy_order {
                Some(order) => evaluate_with_order(&form.candidates, order),
                None => maxent_sample(form, &self.ranking_values, &mut self.rng)?,
            };

            let rule = UpdateRule {
                is_faith: &self.is_faith,
                plasticity: Plasticity {
                    mark: stage.plast_mark,
                    faith: stage.plast_faith,
                },
                maxent_mode: self.maxent_mode,
                gaussian_prior: self.gaussian_prior,
                prior_mu: &self.prior_mu,
                prior_sigma: &self.prior_sigma,
                negative_weights_ok: self.negative_weights_ok,
                magri_update_rule: self.magri_update_rule,
            };
            let trial = TrialRecord {
                trial_number: self.trial_number,
                form: sel_form,
                generated,
                observed: sel_cand,
            };

            // RankingValueAdjustment does nothing when generated == observed.
            if generated != sel_cand {
                update_ranking_values(
                    &mut self.ranking_values,
                    &form.candidates[generated],
                    &form.candidates[sel_cand],
                    &rule,
                )
                .map_err(|c| OtError::GlaPriorSigmaZero {
                    constraint: self.tableau.constraints[c].abbrev(),
                })?;
                record_mismatch_deltas(
                    &mut self.bufs,
                    &self.tableau,
                    &self.ranking_values,
                    trial,
                    &rule,
                );
            }

            // History rows are written on every trial (`:2386-2413`), then the
            // candidate probabilities (MaxEnt only).
            record_trial_histories(&mut self.bufs, &self.tableau, &self.ranking_values, trial);
            record_cand_prob_history(
                &mut self.bufs.cand_prob,
                &self.tableau,
                &self.ranking_values,
                self.trial_number,
            )?;
        }

        Ok(false) // not done yet
    }

    fn maybe_start_testing(&mut self) -> Result<bool, OtError> {
        if self.maxent_mode {
            // MaxEnt: exact predictions, no stochastic testing needed
            self.finalize()?;
            Ok(true)
        } else {
            self.phase = GlaPhase::Testing;
            Ok(false)
        }
    }

    fn run_testing_chunk(&mut self, max_trials: usize) -> Result<bool, OtError> {
        let mut work_done = 0;
        while work_done < max_trials && self.test_trials_completed < self.test_trials {
            // VB6 GLATestGrammar forms one noisy grammar per trial (FormAGrammarAgain, `:3393`)
            // and uses it for every form (`:3179-3200`).
            let order = noisy_constraint_order(&self.ranking_values, &mut self.rng);
            for (fi, form) in self.tableau.forms.iter().enumerate() {
                let winner = evaluate_with_order(&form.candidates, &order);
                mark_active_constraints(&form.candidates, winner, &order, &mut self.test_active);
                self.test_counts[fi][winner] += 1;
            }
            self.test_trials_completed += 1;
            work_done += 1;
        }

        if self.test_trials_completed >= self.test_trials {
            self.finalize()?;
            Ok(true)
        } else {
            Ok(false)
        }
    }

    /// The grammar's predicted proportions, stored as `Single`s like VB6 `mPercentageGenerated`:
    /// exact MaxEnt probabilities, or each form's generated counts over their total.
    fn predicted_proportions(&self) -> Result<Vec<Vec<f64>>, OtError> {
        if self.maxent_mode {
            return maxent_predictions(&self.tableau, &self.ranking_values);
        }
        Ok(self
            .test_counts
            .iter()
            .map(|form_counts| {
                let total: usize = form_counts.iter().sum();
                form_counts
                    .iter()
                    .map(|&c| {
                        if total == 0 {
                            0.0
                        } else {
                            to_single(c as f64 / total as f64)
                        }
                    })
                    .collect()
            })
            .collect())
    }

    fn finalize(&mut self) -> Result<(), OtError> {
        let learning_time_secs = {
            let elapsed = chrono::Utc::now() - self.learning_start;
            elapsed.num_milliseconds() as f64 / 1000.0
        };

        let test_probs = self.predicted_proportions()?;
        let (error_term, total_rivals) = compute_error_term(&self.tableau, &test_probs);
        let likelihood = calculate_log_likelihood(&self.tableau, &test_probs);
        let log_likelihood = likelihood.value;
        crate::ot_log!(
            "GLA ({}) DONE: log_likelihood = {:.6}",
            if self.maxent_mode {
                "MaxEnt"
            } else {
                "StochasticOT"
            },
            log_likelihood
        );

        let setup = &self.report_setup;
        self.phase = GlaPhase::Done;
        self.result = Some(GlaResult {
            ranking_values: self.ranking_values.clone(),
            test_probs,
            log_likelihood,
            maxent_mode: self.maxent_mode,
            schedule: self.schedule.clone(),
            reported_learning_trials: setup.reported_learning_trials,
            exact_proportions: setup.exact_proportions,
            duplicates: setup.duplicates,
            initial_values: setup.initial_values.clone(),
            initial_values_all_same: setup.initial_values_all_same,
            test_counts: self.test_counts.clone(),
            include_tableaux: setup.include_tableaux,
            axis_mode: setup.axis_mode,
            sort_candidates_by_harmony: setup.sort_candidates_by_harmony,
            test_trials: self.test_trials,
            gaussian_prior: self.gaussian_prior,
            prior_mu: self.prior_mu.clone(),
            prior_sigma: self.prior_sigma.clone(),
            magri_update_rule: self.magri_update_rule,
            negative_weights_ok: self.negative_weights_ok,
            error_term,
            total_rivals,
            zero_probability_warning: likelihood.includes_zero_probability,
            warnings: self
                .duplicate_warnings
                .iter()
                .chain(&self.apriori_warnings)
                .cloned()
                .chain(self.selector.exact_fallback_warning())
                .collect(),
            actual_frequency_share: self.actual_frequency_share.clone(),
            learning_time_secs,
            history: self.bufs.history.take(),
            full_history: self.bufs.full_history.take(),
            candidate_prob_history: self.bufs.cand_prob.take(),
            // VB6 never sets mActive for MaxEnt (no noisy testing).
            active_constraints: self.test_active.clone(),
        });
        Ok(())
    }
}

impl crate::learning::runner::ChunkedRunner for GlaRunner {
    fn run_chunk(&mut self, max_work: usize) -> Result<bool, OtError> {
        GlaRunner::run_chunk(self, max_work)
    }

    fn progress(&self) -> [f64; 2] {
        let p = GlaRunner::progress(self);
        [p[0], p[1]]
    }

    fn progress_text(&self) -> String {
        GlaRunner::progress_text(self)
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
    pub fn new(
        text: &str,
        run_count: u32,
        opts: &crate::GlaOptions,
    ) -> Result<GlaMultipleRunsRunner, OtError> {
        let GlaInputs {
            tableau,
            schedule,
            apriori,
        } = GlaInputs::prepare(text, opts)?;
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
    /// Fails where a run crashes VB6 (see [`GlaRunner::run_chunk`]).
    pub fn run_chunk(&mut self, max_runs: usize) -> Result<bool, OtError> {
        let end = (self.runs_completed + max_runs).min(self.run_count);
        for run_idx in (self.runs_completed + 1)..=end {
            let result = self.tableau.run_gla_with_schedule(
                &self.schedule,
                &self.apriori,
                &self.run_opts,
            )?;
            crate::output::gla::append_collate_run(
                &self.tableau,
                run_idx,
                &result,
                &mut self.output,
            );
        }
        self.runs_completed = end;
        Ok(self.runs_completed >= self.run_count)
    }

    /// Progress as [completed_runs, total_runs].
    pub fn progress(&self) -> Vec<f64> {
        vec![self.runs_completed as f64, self.run_count as f64]
    }

    /// Empty: each run is a batch run, so there is no per-run state to show (VB6 shows each
    /// run's own `GLAReportProgress`); the window reports the run count itself.
    pub fn progress_text(&self) -> String {
        String::new()
    }

    /// Extract the final collated output. Only valid after `run_chunk` returns true.
    pub fn take_result(&mut self) -> String {
        std::mem::take(&mut self.output)
    }
}

impl crate::learning::runner::ChunkedRunner for GlaMultipleRunsRunner {
    fn run_chunk(&mut self, max_work: usize) -> Result<bool, OtError> {
        GlaMultipleRunsRunner::run_chunk(self, max_work)
    }

    fn progress(&self) -> [f64; 2] {
        let p = GlaMultipleRunsRunner::progress(self);
        [p[0], p[1]]
    }

    fn progress_text(&self) -> String {
        GlaMultipleRunsRunner::progress_text(self)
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

    /// A real VB6 2.7 run (smoke_gla_sot_history: TinyIllustrativeFile, 2000 trials,
    /// plasticity 2 to 0.002) seeded by `Randomize` to `0x65EE00`, recovered with
    /// `make gla-seed-recovery`: replaying that state picks VB6's exemplars. Exemplar choice
    /// depends only on the random draws, so this pins `Rnd`, `Randomize` and the draws per trial.
    #[test]
    fn vb6_rnd_state_replays_vb6_exemplar_sequence() {
        const VB6_INPUTS: &str = "at at at a tat at tat tat tat at tat at a a at tat tat tat at \
            tat at tat tat a at a at a at a a tat tat tat at a a at tat a";
        let opts = crate::GlaOptions {
            cycles: 2000,
            initial_plasticity: 2.0,
            final_plasticity: 0.002,
            generate_full_history: true,
            ..Default::default()
        };
        let rnd = crate::vb6::rnd::VbRnd::randomize_candidate(0x65EE);
        let mut runner = super::GlaRunner::with_vb_rnd(&load_tiny(), &opts, rnd).unwrap();
        let expected: Vec<&str> = VB6_INPUTS.split_whitespace().collect();
        runner.run_chunk(expected.len()).unwrap();
        let nc = runner.ranking_values.len();
        // Each row ends with input, generated, heard, then one value per constraint
        // (mismatched trials start with change columns).
        let inputs: Vec<&str> = runner
            .full_history_so_far()
            .unwrap()
            .lines()
            .skip(2)
            .map(|l| {
                let cells: Vec<&str> = l.split('\t').collect();
                cells[cells.len() - 3 - nc]
            })
            .collect();
        assert_eq!(inputs, expected);
    }

    #[test]
    fn test_gla_sot_runs() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 200,
                ..Default::default()
            })
            .unwrap();

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(
                result.get_ranking_value(c).is_finite(),
                "ranking value {} should be finite",
                c
            );
        }
        assert!(result.log_likelihood().is_finite());
    }

    #[test]
    fn test_gla_maxent_runs() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                maxent_mode: true,
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 0,
                ..Default::default()
            })
            .unwrap();

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(
                result.get_ranking_value(c).is_finite(),
                "weight {} should be finite",
                c
            );
            assert!(
                result.get_ranking_value(c) >= 0.0,
                "weight {} should be >= 0 by default",
                c
            );
        }
        assert!(result.log_likelihood().is_finite());
    }

    #[test]
    fn test_gla_maxent_probs_sum_to_one() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                maxent_mode: true,
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 0,
                ..Default::default()
            })
            .unwrap();

        for fi in 0..tableau.form_count() {
            let form = tableau.get_form(fi).unwrap();
            let total: f64 = (0..form.candidate_count())
                .map(|ci| result.get_test_prob(fi, ci))
                .sum();
            assert!(
                (total - 1.0).abs() < 1e-6,
                "MaxEnt probs for form {} should sum to 1, got {}",
                fi,
                total
            );
        }
    }

    #[test]
    fn test_gla_sot_initial_values_100() {
        // StochasticOT should start at 100 (Boersma's canonical value)
        // After 0 cycles, values should still be 100
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                cycles: 0,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 100,
                ..Default::default()
            })
            .unwrap();
        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert_eq!(
                result.get_ranking_value(c),
                100.0,
                "StochasticOT should start at 100, got {}",
                result.get_ranking_value(c)
            );
        }
    }

    #[test]
    fn test_gla_maxent_initial_values_zero() {
        // MaxEnt should start at 0
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                maxent_mode: true,
                cycles: 0,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 0,
                ..Default::default()
            })
            .unwrap();
        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert_eq!(
                result.get_ranking_value(c),
                0.0,
                "MaxEnt should start at 0, got {}",
                result.get_ranking_value(c)
            );
        }
    }

    /// ModelParameters.txt text giving every constraint the same value, mu and sigma.
    fn model_parameters(tableau: &Tableau, value: f64, mu: f64, sigma: &str) -> String {
        let rows: String = tableau
            .constraints
            .iter()
            .map(|c| format!("{}\t{value}\t{mu}\t{sigma}\n", c.abbrev()))
            .collect();
        format!("Constraint\tInitial value\tMu\tSigma\n{rows}")
    }

    #[test]
    fn test_gla_maxent_gaussian_prior_reads_per_constraint_values_from_file() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let opts = crate::GlaOptions {
            maxent_mode: true,
            cycles: 0,
            test_trials: 0,
            gaussian_prior: true,
            initial_rankings_text: model_parameters(&tableau, 7.0, 2.0, "3"),
            ..Default::default()
        };
        let result = tableau.run_gla(&opts).unwrap();
        assert!(result.gaussian_prior);
        for c in 0..tableau.constraint_count() {
            assert_eq!(result.get_ranking_value(c), 7.0);
            assert_eq!((result.prior_mu[c], result.prior_sigma[c]), (2.0, 3.0));
        }
    }

    /// Prior pulls weights toward mu: with mu far above the start, learning raises them.
    #[test]
    fn test_gla_maxent_prior_update_uses_per_constraint_mu() {
        let tableau = two_candidate_tableau();
        let (x, y) = (
            &tableau.forms[0].candidates[0],
            &tableau.forms[0].candidates[0],
        );
        let is_faith = [false, false];
        let rule = super::UpdateRule {
            is_faith: &is_faith,
            plasticity: super::Plasticity {
                mark: 1.0,
                faith: 1.0,
            },
            maxent_mode: true,
            gaussian_prior: true,
            prior_mu: &[10.0, 0.0],
            prior_sigma: &[1.0, 2.0],
            negative_weights_ok: true,
            magri_update_rule: false,
        };
        let mut weights = [0.0, 8.0];
        super::update_ranking_values(&mut weights, x, y, &rule).unwrap();
        // change = plast * (w - mu) / sigma^2 / 2; weight -= change.
        assert_eq!(weights, [5.0, 7.0]);
    }

    /// VB6 divides by zero when the prior's sigma is 0 (blank column in the file).
    #[test]
    fn test_gla_maxent_prior_with_zero_sigma_is_an_error() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let opts = crate::GlaOptions {
            maxent_mode: true,
            cycles: 500,
            test_trials: 0,
            gaussian_prior: true,
            initial_rankings_text: model_parameters(&tableau, 0.0, 0.0, ""),
            ..Default::default()
        };
        assert_eq!(
            tableau.run_gla(&opts).unwrap_err().code(),
            "gla_prior_sigma_zero"
        );
    }

    #[test]
    fn test_gla_sot_magri_update_rule_runs() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 200,
                magri_update_rule: true,
                ..Default::default()
            })
            .unwrap();

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(
                result.get_ranking_value(c).is_finite(),
                "ranking value {} should be finite with Magri rule",
                c
            );
        }
        assert!(result.log_likelihood().is_finite());

        let output = result.format_output(&tableau, "test.txt");
        assert!(
            output.contains("The Magri update rule was employed."),
            "output should mention Magri update rule"
        );
    }

    #[test]
    fn test_gla_custom_schedule_runs() {
        // A custom schedule with separate M/F plasticity should run without errors
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule_text = "Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n\
                             250\t2\t0.5\t2\t2\n\
                             250\t0.2\t0.05\t2\t2\n";
        let schedule = LearningSchedule::parse(schedule_text).unwrap();
        let result = tableau
            .run_gla_with_schedule(
                &schedule,
                &[],
                &crate::GlaOptions {
                    test_trials: 200,
                    ..Default::default()
                },
            )
            .unwrap();

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(result.get_ranking_value(c).is_finite());
        }
    }

    #[test]
    fn test_gla_multiple_runs_format() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule = LearningSchedule::default_4stage(500, 2.0, 0.001);
        let output = tableau
            .format_collate_runs_output(
                3,
                &schedule,
                &[],
                &crate::GlaOptions {
                    test_trials: 200,
                    ..Default::default()
                },
            )
            .unwrap();

        let nc = tableau.constraint_count();
        let lines: Vec<&str> = output.lines().collect();

        // Count G records
        let g_lines: Vec<&&str> = lines.iter().filter(|l| l.starts_with("G\t")).collect();
        assert_eq!(
            g_lines.len(),
            3 * nc,
            "should have run_count * nc G records"
        );

        // Count O records (one per rival per form across all runs)
        let o_lines: Vec<&&str> = lines.iter().filter(|l| l.starts_with("O\t")).collect();
        // VB6 loops over every candidate of every form (`boersma.frm:1137-1156`).
        let total_candidates: usize = tableau.forms.iter().map(|f| f.candidates.len()).sum();
        assert_eq!(
            o_lines.len(),
            3 * total_candidates,
            "one O record per candidate per run"
        );
        assert!(
            o_lines.iter().any(|l| l.split('\t').nth(4) == Some(" 1 ")),
            "candidates are numbered from 1"
        );
        assert!(o_lines.iter().all(|l| l.split('\t').nth(4) != Some(" 0 ")));
        // Proportions generated, not percentages.
        for line in &o_lines {
            let p: f64 = line.split('\t').nth(7).unwrap().trim().parse().unwrap();
            assert!((0.0..=1.0).contains(&p), "proportion out of range: {line}");
        }
        // G records carry the full constraint name, not the abbreviation.
        let first = &tableau.constraints[0];
        assert!(
            g_lines
                .iter()
                .any(|l| l.split('\t').nth(2) == Some(first.full_name().as_str()))
        );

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
        let result = tableau
            .run_gla(&crate::GlaOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 200,
                ..Default::default()
            })
            .unwrap();

        let table = result.format_pairwise_section(
            &tableau,
            &mut crate::output::text_print::SectionCounter::starting_after(4),
        );
        assert!(table.contains("5. Ranking Value to Ranking Probability Conversion"));
        assert!(table.contains("outranking the \nconstraint in the column headings"));

        // Should contain constraint abbreviations
        for c in &tableau.constraints {
            assert!(
                table.contains(&c.abbrev()),
                "table should contain abbrev {}",
                c.abbrev()
            );
        }

        // Should contain probability values (at least "0.5" somewhere)
        assert!(
            table.contains("0.5") || table.contains("0.9") || table.contains(">.999999"),
            "table should contain probability values"
        );
    }

    #[test]
    fn test_gla_sot_pairwise_probabilities_json() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 200,
                ..Default::default()
            })
            .unwrap();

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
        assert!(
            !first_row[0].as_str().unwrap().is_empty(),
            "first cell should be a probability"
        );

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
        let result = tableau
            .run_gla(&crate::GlaOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 200,
                ..Default::default()
            })
            .unwrap();

        let output = result.format_output(&tableau, "test.txt");
        assert!(
            output.contains("3. Ranking Value to Ranking Probability Conversion"),
            "Stochastic OT output should include pairwise probability section"
        );
    }

    #[test]
    fn test_gla_sot_format_output_includes_testing_details() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 200,
                ..Default::default()
            })
            .unwrap();

        let output = result.format_output(&tableau, "test.txt");
        assert!(
            output.contains("5. Testing the Grammar:  Details"),
            "Stochastic OT output should include testing details section"
        );
        assert!(
            output.contains("The grammar was tested for 200 cycles."),
            "should show test cycle count"
        );
        assert!(
            output.contains("Average error per candidate:"),
            "should show average error"
        );
        assert!(
            output.contains("Learning time:"),
            "should show learning time"
        );
        assert!(
            output.contains("Negative weights were not permitted."),
            "should show negative weights status"
        );
    }

    #[test]
    fn test_gla_maxent_format_output_excludes_testing_details() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                maxent_mode: true,
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 0,
                ..Default::default()
            })
            .unwrap();

        let output = result.format_output(&tableau, "test.txt");
        assert!(
            !output.contains("Testing the Grammar:  Details"),
            "MaxEnt output should NOT include testing details section"
        );
    }

    #[test]
    fn test_gla_maxent_format_output_excludes_pairwise() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                maxent_mode: true,
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 0,
                ..Default::default()
            })
            .unwrap();

        let output = result.format_output(&tableau, "test.txt");
        assert!(
            !output.contains("Ranking Value to Ranking Probability Conversion"),
            "MaxEnt output should NOT include pairwise probability section"
        );
    }

    #[test]
    fn test_gla_custom_schedule_output_contains_stage_info() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule_text = "Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n\
                             250\t2\t0.5\t2\t2\n\
                             250\t0.2\t0.05\t2\t2\n";
        let schedule = LearningSchedule::parse(schedule_text).unwrap();
        let result = tableau
            .run_gla_with_schedule(
                &schedule,
                &[],
                &crate::GlaOptions {
                    test_trials: 200,
                    ..Default::default()
                },
            )
            .unwrap();
        let output = result.format_output(&tableau, "test.txt");

        // Custom schedule should mention stages in the output
        assert!(
            output.contains("Schedule for GLA Parameters"),
            "output should show the schedule table"
        );
        assert!(
            output.contains("PlastMark"),
            "output should show PlastMark column"
        );
        assert!(output.contains("There were a total of 500 learning trials."));
    }

    #[test]
    fn test_gla_sot_exact_proportions_runs() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 200,
                exact_proportions: true,
                ..Default::default()
            })
            .unwrap();

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(
                result.get_ranking_value(c).is_finite(),
                "ranking value {} should be finite with exact proportions",
                c
            );
        }
        assert!(result.log_likelihood().is_finite());
    }

    #[test]
    fn test_gla_maxent_exact_proportions_runs() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                maxent_mode: true,
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 0,
                exact_proportions: true,
                ..Default::default()
            })
            .unwrap();

        let nc = tableau.constraint_count();
        for c in 0..nc {
            assert!(
                result.get_ranking_value(c).is_finite(),
                "weight {} should be finite with exact proportions",
                c
            );
        }
        assert!(result.log_likelihood().is_finite());
    }

    #[test]
    fn test_gla_sot_history_generation() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule = LearningSchedule::default_4stage(500, 2.0, 0.001);
        let result = tableau
            .run_gla_with_schedule(
                &schedule,
                &[],
                &crate::GlaOptions {
                    test_trials: 200,
                    generate_history: true,
                    ..Default::default()
                },
            )
            .unwrap();

        let history = result
            .history()
            .expect("history should be Some when generate_history=true");
        let lines: Vec<&str> = history.lines().collect();

        // Header should start with "Trial" and contain constraint abbreviations
        assert!(
            lines[0].starts_with("Trial\t"),
            "header should start with Trial"
        );
        let nc = tableau.constraint_count();
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        assert_eq!(
            header_cols.len(),
            nc + 1,
            "header should have Trial + {} constraint columns",
            nc
        );

        // VB6 writes a row on every trial, not only on mismatches (`boersma.frm:2386-2413`).
        assert_eq!(
            lines.len(),
            1 + schedule.total_cycles(),
            "one history row per trial"
        );

        // Each data row should have trial number + nc values
        for line in &lines[1..] {
            let cols: Vec<&str> = line.split('\t').collect();
            assert_eq!(
                cols.len(),
                nc + 1,
                "each row should have {} columns, got {}",
                nc + 1,
                cols.len()
            );
            // Trial number should parse as integer
            cols[0]
                .parse::<usize>()
                .expect("trial number should be an integer");
        }
    }

    #[test]
    fn test_gla_history_none_when_disabled() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 200,
                ..Default::default()
            })
            .unwrap();
        assert!(
            result.history().is_none(),
            "history should be None when generate_history=false"
        );
    }

    #[test]
    fn test_gla_full_history_generation() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule = LearningSchedule::default_4stage(500, 2.0, 0.001);
        let result = tableau
            .run_gla_with_schedule(
                &schedule,
                &[],
                &crate::GlaOptions {
                    test_trials: 200,
                    generate_full_history: true,
                    ..Default::default()
                },
            )
            .unwrap();

        let fh = result
            .full_history()
            .expect("full_history should be Some when enabled");
        let lines: Vec<&str> = fh.lines().collect();
        let nc = tableau.constraint_count();

        // Header: Trial # \t Input \t Generated \t Heard \t [constraints...]
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        assert_eq!(
            header_cols.len(),
            nc + 5,
            "header should have 4 leading + {} constraint columns and a trailing tab",
            nc
        );
        assert_eq!(header_cols[nc + 4], "");
        assert_eq!(header_cols[0], "Trial #");
        assert_eq!(header_cols[1], "Input");
        assert_eq!(header_cols[2], "Generated");
        assert_eq!(header_cols[3], "Heard");

        // Initial row
        assert!(
            lines[1].starts_with("(Initial)\t\t\t"),
            "second line should be initial row"
        );
        let init_cols: Vec<&str> = lines[1].split('\t').collect();
        assert_eq!(
            init_cols.len(),
            nc + 5,
            "initial row should have same column count as header"
        );

        // One row per trial. Matched trials print only trial/input/generated/heard + values
        // (nc + 4 columns); mismatched StochasticOT trials print per-constraint deltas first.
        assert_eq!(
            lines.len(),
            2 + schedule.total_cycles(),
            "one full-history row per trial"
        );
        let matched_cols = nc + 4;
        let mismatched_cols = nc * 3 + 4;
        let mut saw_matched = false;
        let mut saw_mismatched = false;
        for line in &lines[2..] {
            let cols: Vec<&str> = line.split('\t').collect();
            if cols.len() == matched_cols {
                saw_matched = true;
                assert_eq!(cols[2], cols[3], "matched trial: generated == heard");
            } else {
                saw_mismatched = true;
                assert_eq!(
                    cols.len(),
                    mismatched_cols,
                    "unexpected column count in {line:?}"
                );
            }
        }
        assert!(saw_matched && saw_mismatched);
    }

    #[test]
    fn test_gla_full_history_none_when_disabled() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 200,
                ..Default::default()
            })
            .unwrap();
        assert!(
            result.full_history().is_none(),
            "full_history should be None when disabled"
        );
    }

    #[test]
    fn test_gla_candidate_prob_history_maxent() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let total_cycles = 10;
        let schedule = LearningSchedule::default_4stage(total_cycles, 2.0, 0.001);
        let total_trials = schedule.total_cycles();
        let result = tableau
            .run_gla_with_schedule(
                &schedule,
                &[],
                &crate::GlaOptions {
                    maxent_mode: true,
                    test_trials: 0,
                    generate_candidate_prob_history: true,
                    ..Default::default()
                },
            )
            .unwrap();

        let cph = result
            .candidate_prob_history()
            .expect("candidate_prob_history should be Some when enabled in MaxEnt mode");
        let lines: Vec<&str> = cph.lines().collect();

        // Header: Trial # + one column per candidate across all forms
        assert!(
            lines[0].starts_with("Trial #\t"),
            "header should start with Trial #"
        );
        let total_cands: usize = (0..tableau.form_count())
            .map(|fi| tableau.get_form(fi).unwrap().candidate_count())
            .sum();
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        assert_eq!(
            header_cols.len(),
            total_cands + 1,
            "header should have Trial # + {} candidate columns",
            total_cands
        );

        // Each header column (except first) should contain " -> "
        for col in &header_cols[1..] {
            assert!(
                col.contains(" -> "),
                "column '{}' should contain ' -> '",
                col
            );
        }

        // Initial row
        assert!(
            lines[1].starts_with("(initial)"),
            "second line should be initial row"
        );

        // Data rows: one per trial (not just mismatches)
        let data_lines = lines.len() - 2; // minus header and initial
        assert_eq!(
            data_lines, total_trials,
            "should have one data row per trial ({}), got {}",
            total_trials, data_lines
        );

        // Each data row should have correct column count
        for line in &lines[2..] {
            let cols: Vec<&str> = line.split('\t').collect();
            assert_eq!(cols.len(), total_cands + 1);
            cols[0]
                .parse::<usize>()
                .expect("trial number should be an integer");
        }
    }

    #[test]
    fn test_gla_candidate_prob_history_none_when_disabled() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau
            .run_gla(&crate::GlaOptions {
                maxent_mode: true,
                cycles: 50,
                initial_plasticity: 2.0,
                final_plasticity: 0.001,
                test_trials: 0,
                ..Default::default()
            })
            .unwrap();
        assert!(
            result.candidate_prob_history().is_none(),
            "candidate_prob_history should be None when not requested"
        );
    }

    #[test]
    fn test_gla_candidate_prob_history_none_for_stochastic_ot() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let schedule = LearningSchedule::default_4stage(10, 2.0, 0.001);
        // Even with generate_candidate_prob_history=true, SOT should not produce it
        let result = tableau
            .run_gla_with_schedule(
                &schedule,
                &[],
                &crate::GlaOptions {
                    test_trials: 200,
                    generate_candidate_prob_history: true,
                    ..Default::default()
                },
            )
            .unwrap();
        assert!(
            result.candidate_prob_history().is_none(),
            "candidate_prob_history should be None in Stochastic OT mode"
        );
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
        let result = tableau
            .run_gla_with_schedule(
                &crate::learning::schedule::LearningSchedule::default_4stage(0, 2.0, 0.001),
                &apriori,
                &crate::GlaOptions {
                    test_trials: 1,
                    apriori_gap: gap,
                    ..Default::default()
                },
            )
            .unwrap();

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
            cycles: 500,
            initial_plasticity: 2.0,
            final_plasticity: 0.001,
            test_trials: 200,
            ..Default::default()
        };
        let mut runner = super::GlaRunner::new(&text, &opts).unwrap();

        // Run in small chunks until done
        let mut iterations = 0;
        while !runner.run_chunk(100).unwrap() {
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
            maxent_mode: true,
            cycles: 500,
            initial_plasticity: 2.0,
            final_plasticity: 0.001,
            test_trials: 0,
            ..Default::default()
        };
        let mut runner = super::GlaRunner::new(&text, &opts).unwrap();

        while !runner.run_chunk(100).unwrap() {}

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
        let batch = tableau
            .run_maxent(&crate::MaxEntOptions {
                iterations: 500,
                ..Default::default()
            })
            .unwrap();
        assert!(batch.get_weight(1) > batch.get_weight(0));
        assert!((batch.get_predicted_prob(0, 0) - 0.7).abs() < 0.02);

        let opts = crate::GlaOptions {
            maxent_mode: true,
            cycles: 20_000,
            initial_plasticity: 0.5,
            final_plasticity: 0.01,
            test_trials: 0,
            ..Default::default()
        };
        let mut runner = super::GlaRunner::new(SEVENTY_THIRTY_TABLEAU, &opts).unwrap();
        while !runner.run_chunk(1_000).unwrap() {}
        let online = runner.take_result();

        assert!(
            online.get_ranking_value(1) > online.get_ranking_value(0),
            "online MaxEnt should weight C2 above C1 (sign bug?): {} vs {}",
            online.get_ranking_value(0),
            online.get_ranking_value(1),
        );
        let p_a = online.get_test_prob(0, 0);
        assert!(
            (p_a - 0.7).abs() < 0.12,
            "online P(A) = {p_a}, expected near 0.7"
        );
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
        let opts = crate::GlaOptions {
            exact_proportions: true,
            ..Default::default()
        };
        let err = super::GlaInputs::prepare(SEVENTY_THIRTY_TABLEAU, &opts)
            .err()
            .unwrap();
        assert_eq!(err.code(), "gla_exact_proportions");
        assert_eq!(
            super::GlaRunner::new(SEVENTY_THIRTY_TABLEAU, &opts)
                .err()
                .unwrap()
                .code(),
            "gla_exact_proportions"
        );
    }

    /// Fractional frequencies: VB6 shows a MsgBox and continues, so this is a warning.
    #[test]
    fn test_exact_proportions_with_fractional_frequencies_warns() {
        let text = "\t\t\tC1\tC2\n\t\t\tC1\tC2\nx\tA\t0.5\t1\t\n\tB\t0.25\t\t1\n";
        let opts = crate::GlaOptions {
            cycles: 100,
            test_trials: 10,
            exact_proportions: true,
            ..Default::default()
        };
        let mut runner = super::GlaRunner::new(text, &opts).unwrap();
        while !runner.run_chunk(1_000).unwrap() {}
        assert_eq!(runner.take_result().warnings().len(), 1);
    }

    // ── MaxEnt sampling crash sites (boersma.frm:2667, :2688) ──────────────────

    /// A harmony of 105 underflows `Exp(-105)` to 0 as a VB6 `Single` (not as an f64).
    #[test]
    fn test_maxent_single_underflow_hits_z_equals_zero() {
        let tableau = two_candidate_tableau();
        let form = &tableau.forms[0];
        let err =
            super::maxent_single_probabilities(&form.input, &form.candidates, &[105.0, 105.0])
                .unwrap_err();
        assert_eq!(err.code(), "gla_maxent_zero_normalizer");
        let ok =
            super::maxent_single_probabilities(&form.input, &form.candidates, &[5.0, 0.0]).unwrap();
        assert!((ok.iter().sum::<f64>() - 1.0).abs() < 1e-6);
    }

    #[test]
    fn test_maxent_sampling_picks_by_accumulated_probability_or_falls_through() {
        use super::sample_by_accumulated_probability as sample;
        assert_eq!(sample("x", &[0.25, 0.75], 0.5).unwrap(), 1);
        assert_eq!(sample("x", &[0.25, 0.75], 0.25).unwrap(), 0);
        // Accumulated probability short of the draw: VB6 falls out of the loop to `Stop`.
        assert_eq!(
            sample("x", &[0.3, 0.3], 0.9).unwrap_err().code(),
            "gla_maxent_sampling_fell_through"
        );
    }

    /// The runner reports the crash through `run_chunk`.
    #[test]
    fn test_runner_returns_error_when_maxent_normalizer_underflows() {
        let tableau = two_candidate_tableau();
        let opts = crate::GlaOptions {
            maxent_mode: true,
            cycles: 10,
            test_trials: 0,
            ..Default::default()
        };
        let schedule = LearningSchedule::default_4stage(10, 2.0, 0.001);
        let mut runner = super::GlaRunner::from_parts(tableau, schedule, vec![], &opts).unwrap();
        runner.ranking_values = vec![105.0; 2];
        assert_eq!(
            runner.run_chunk(5).unwrap_err().code(),
            "gla_maxent_zero_normalizer"
        );
    }

    // ── Fidelity of the learning loop ──────────────────────────────────────────

    /// MaxEnt: RankingValueChange is a `Single` (`boersma.frm:2693`), so a plasticity of 0.1
    /// moves the weight by `0.1f32`, not by the f64 `0.1`.
    #[test]
    fn test_maxent_update_rounds_change_to_single() {
        let tableau = two_candidate_tableau();
        let (x, y) = (
            &tableau.forms[0].candidates[0],
            &tableau.forms[0].candidates[1],
        );
        let is_faith = [false, false];
        let rule = super::UpdateRule {
            is_faith: &is_faith,
            plasticity: super::Plasticity {
                mark: 0.1,
                faith: 0.1,
            },
            maxent_mode: true,
            gaussian_prior: false,
            prior_mu: &[0.0, 0.0],
            prior_sigma: &[1.0, 1.0],
            negative_weights_ok: true,
            magri_update_rule: false,
        };
        let mut weights = [0.0, 0.0];
        super::update_ranking_values(&mut weights, x, y, &rule).unwrap();
        // generated = x, observed = y: weight -= plast * (observed - generated violations).
        assert_eq!(weights[0], -f64::from(0.1f32));
        assert_eq!(weights[1], f64::from(0.1f32));
    }

    /// Stochastic OT draws one noisy ranking per learning trial.
    #[test]
    fn test_sot_learning_draws_one_noisy_grammar_per_trial() {
        let opts = crate::GlaOptions {
            cycles: 10,
            test_trials: 1,
            ..Default::default()
        };
        let schedule = LearningSchedule::default_4stage(10, 2.0, 0.001);
        let mut runner =
            super::GlaRunner::from_parts(two_candidate_tableau(), schedule, vec![], &opts).unwrap();
        assert!(runner.run_chunk(3).is_ok());
        assert_eq!(runner.rng.gaussian_calls, 3 * 2, "nc Gaussians per trial");
    }

    /// GLATestGrammar forms one noisy grammar per test trial and shares it across forms.
    #[test]
    fn test_testing_shares_one_noisy_grammar_across_forms() {
        let text =
            "\t\t\tC1\tC2\n\t\t\tC1\tC2\na\tx\t1\t\t1\n\ty\t1\t1\t\nb\tx\t1\t\t1\n\ty\t1\t1\t\n";
        let opts = crate::GlaOptions {
            cycles: 0,
            test_trials: 7,
            ..Default::default()
        };
        let schedule = LearningSchedule::default_4stage(0, 2.0, 0.001);
        let mut runner = super::GlaRunner::new(text, &opts).unwrap();
        runner.schedule = schedule;
        while !runner.run_chunk(1_000).unwrap() {}
        assert_eq!(
            runner.rng.gaussian_calls,
            7 * 2,
            "nc Gaussians per test trial, not per form"
        );
        // Same grammar for both forms, so both forms produce the same candidate each trial.
        let result = runner.take_result();
        assert_eq!(result.get_test_prob(0, 0), result.get_test_prob(1, 0));
    }

    /// A priori rankings apply once at initialization, in MaxEnt mode too, and the history's
    /// "(Initial)" row shows the adjusted values (VB6 `RecordInitialRankingValues`).
    #[test]
    fn test_apriori_applies_to_maxent_and_initial_history_row_shows_values() {
        let tableau = two_candidate_tableau();
        let apriori = vec![vec![false, true], vec![false, false]];
        let result = tableau
            .run_gla_with_schedule(
                &LearningSchedule::default_4stage(0, 2.0, 0.001),
                &apriori,
                &crate::GlaOptions {
                    maxent_mode: true,
                    test_trials: 0,
                    apriori_gap: 20.0,
                    generate_full_history: true,
                    ..Default::default()
                },
            )
            .unwrap();
        assert_eq!(result.get_ranking_value(0), 20.0);
        assert_eq!(result.get_ranking_value(1), 0.0);
        let history = result.full_history().unwrap();
        assert_eq!(
            history.lines().nth(1).unwrap(),
            "(Initial)\t\t\t\t 20 \t 0 \t"
        );
    }

    #[test]
    fn test_collate_run_opts_keeps_options_and_drops_history() {
        let opts = crate::GlaOptions {
            custom_rank_mark: 3.5,
            magri_update_rule: true,
            generate_full_history: true,
            ..Default::default()
        };
        let run_opts = super::collate_run_opts(&opts);
        assert_eq!(run_opts.custom_rank_mark, 3.5);
        assert!(run_opts.magri_update_rule);
        assert!(!run_opts.generate_full_history);
    }

    /// The progress box at cycle 0 matches the shipped VB6 exe (tour screenshot 40), then shows
    /// `GLATestGrammar`'s test progress.
    #[test]
    fn progress_text_reports_learning_then_testing() {
        let text = load_tiny();
        let opts = crate::GlaOptions {
            cycles: 4,
            initial_plasticity: 0.01,
            final_plasticity: 0.0001,
            test_trials: 1000,
            ..Default::default()
        };
        let mut runner = super::GlaRunner::new(&text, &opts).unwrap();
        assert_eq!(
            runner.progress_text(),
            "Completed learning cycle # 0 / 4 \n\
             Plasticity is currently 0.0100.\n\
             Noise is currently 2.0000.\n\
             Current ranking values:\n\
             100.000       *No Onset\n\
             100.000       *Coda\n\
             100.000       Max(t)\n\
             100.000       Dep(?)\n"
        );
        runner.run_chunk(4).unwrap();
        assert!(
            runner
                .progress_text()
                .starts_with("Completed learning cycle # 4 / 4 \n")
        );
        runner.run_chunk(1).unwrap(); // Learning ends; testing starts.
        assert_eq!(runner.progress_text(), "Testing the grammar...\n");
        runner.run_chunk(500).unwrap();
        assert_eq!(
            runner.progress_text(),
            "Completed 500 test trials / 1000 \n"
        );
    }
}
