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
use crate::learning::exemplars::{ExemplarSelector, Precision};
use crate::learning::rng::{GaussianMode, Rng};
use crate::learning::schedule::LearningSchedule;
use crate::options::{AxisMode, InitialRankings};
use crate::tableau::Tableau;
use crate::vb6::num::{print_single, to_single};
use wasm_bindgen::prelude::*;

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
/// VB6 `gReportingFrequency` default: the history is written (and the counter reset) once the
/// counter, which runs 0..=200, has passed this value, so every 201st trial (frm:2024-2044).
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

/// Module-level monitoring variables VB6 updates while generating forms, in learning and in
/// testing (`mNumberOfTimesWeightsWentBelowZero` and friends), plus the warning flags.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct NhgStats {
    /// `mNumberOfTimesWeightsWentBelowZero`.
    pub(crate) below_zero: usize,
    /// `mNumberOfChancesForWeightsToGoBelowZero`.
    pub(crate) below_zero_chances: usize,
    /// `mNumberOfTies`.
    pub(crate) ties: usize,
    /// `mNumberOfChancesForTie`.
    pub(crate) tie_chances: usize,
    /// `mTieWarning`: a tie occurred in Exponential NHG.
    pub(crate) tie_warning: bool,
    /// `mInfinityWarning`: tie-skipping gave up after 100 consecutive ties.
    pub(crate) infinity_warning: bool,
}

impl NhgStats {
    /// Record one chance for a weight to go negative, and whether it did.
    fn record_weight_check(&mut self, went_below_zero: bool) {
        self.below_zero_chances += 1;
        if went_below_zero {
            self.below_zero += 1;
        }
    }
}

/// Noise variant configuration — extracted from NhgOptions to share between
/// the batch runner and NhgRunner.
#[derive(Debug, Clone)]
pub(crate) struct NhgVariantConfig {
    pub(crate) noise_by_cell: bool,
    pub(crate) post_mult_noise: bool,
    pub(crate) noise_for_zero_cells: bool,
    pub(crate) late_noise: bool,
    pub(crate) exponential_nhg: bool,
    pub(crate) negative_weights_ok: bool,
    pub(crate) resolve_ties_by_skipping: bool,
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

/// The grammar a form is generated from: current weights, noise scale and variant.
struct Grammar<'a> {
    weights: &'a [f64],
    noise_std: f64,
    config: &'a NhgVariantConfig,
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
fn draw_form_noise(grammar: &Grammar, rng: &mut Rng, stats: &mut NhgStats) -> FormNoise {
    let config = grammar.config;
    if config.noise_by_cell {
        return FormNoise::None;
    }
    if config.post_mult_noise {
        // frm:2363-2366: unscaled Gaussian (mNoise is NOT applied here).
        FormNoise::Perturbations(
            grammar
                .weights
                .iter()
                .map(|_| gaussian_single(rng))
                .collect(),
        )
    } else {
        // frm:2368-2390: mNoise applies only here (variant A / A').
        FormNoise::LocalWeights(
            grammar
                .weights
                .iter()
                .map(|&w| {
                    let mut local = single(w + single(grammar.noise_std * gaussian_single(rng)));
                    stats.record_weight_check(local < 0.0);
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
/// VB6 types: weight times violations (`Single * Long`) and `Exp()` are `Double`s, and the
/// result is only rounded when stored into a `Single`.
fn candidate_harmony(
    violations: &[i32],
    grammar: &Grammar,
    noise: &FormNoise,
    rng: &mut Rng,
    stats: &mut NhgStats,
) -> f64 {
    let config = grammar.config;
    let exp = config.exponential_nhg;
    let neg_ok = config.negative_weights_ok;
    let mut harmony = 0.0f64;
    for (c, &w) in grammar.weights.iter().enumerate() {
        let v = violations[c] as f64;
        if config.late_noise {
            // G (frm:2575-2584): a fresh Gaussian for every constraint cell,
            // zero-violation cells included; variance = number of constraints.
            let g = gaussian_single(rng);
            harmony = if exp {
                single(harmony + (w * v + g).exp())
            } else {
                single(harmony + w * v + g)
            };
        } else if !config.post_mult_noise {
            let local = match noise {
                FormNoise::LocalWeights(lw) => lw[c],
                FormNoise::None => {
                    // B / B' (frm:2419-2440): re-perturb per cell, unscaled,
                    // drawn even when the cell has no violations.
                    let mut local = single(w + gaussian_single(rng));
                    if v != 0.0 {
                        stats.record_weight_check(local < 0.0);
                        // Quirk: clamping to 0 applies in exponential mode too
                        // (B'), unlike variants A/A'.
                        if local < 0.0 && !neg_ok {
                            local = 0.0;
                        }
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
                single(harmony + local * v)
            };
        } else {
            let contribution = match noise {
                FormNoise::Perturbations(p) => c_d_contribution(v, w, p[c], config, stats),
                FormNoise::None => e_f_contribution(v, w, config, rng, stats),
                FormNoise::LocalWeights(_) => unreachable!("pre-mult noise handled above"),
            };
            harmony = single(harmony + contribution);
        }
    }
    harmony
}

/// Variants C and D (frm:2443-2527): per-constraint perturbation added after
/// multiplying weight by violations.
fn c_d_contribution(
    v: f64,
    w: f64,
    perturbation: f64,
    config: &NhgVariantConfig,
    stats: &mut NhgStats,
) -> f64 {
    let with_noise = w * v + perturbation;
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
        single(with_noise) // frm:2471
    };
    // frm:2483: every cell is a chance, whatever its violations.
    stats.below_zero_chances += 1;
    if v != 0.0 {
        // frm:2493-2504: negative check on the effective weight. Applies in
        // exponential mode too (Rust used to skip it).
        if w + perturbation / v < 0.0 {
            stats.below_zero += 1;
            if !config.negative_weights_ok {
                contribution = 0.0;
            }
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
fn e_f_contribution(
    v: f64,
    w: f64,
    config: &NhgVariantConfig,
    rng: &mut Rng,
    stats: &mut NhgStats,
) -> f64 {
    let mut contribution = if v != 0.0 || config.noise_for_zero_cells {
        let with_noise = w * v + gaussian_single(rng);
        if config.exponential_nhg {
            single(with_noise.exp()) // E, exponential (frm:2534)
        } else {
            single(with_noise) // E (frm:2538)
        }
    } else {
        0.0 // F (frm:2542)
    };
    // frm:2535: every cell is a chance, whatever its violations.
    stats.below_zero_chances += 1;
    // frm:2563-2572: the check reads `Perturbation(c)`, which is never filled
    // in per-cell mode (always 0), so it reduces to `w < 0`.
    if v != 0.0 && w < 0.0 {
        stats.below_zero += 1;
        if !config.negative_weights_ok {
            contribution = 0.0;
        }
    }
    contribution
}

/// Compute the noisy harmony of each candidate for one input form and return the index
/// of the winning candidate (lowest harmony). Returns `NO_WINNER` if tie-skipping is
/// active and `MAX_CONSECUTIVE_TIES` consecutive ties occur.
fn generate_form(
    candidates: &[crate::tableau::Candidate],
    grammar: &Grammar,
    rng: &mut Rng,
    stats: &mut NhgStats,
) -> usize {
    let config = grammar.config;
    let n_cands = candidates.len();
    let mut consecutive_ties = 0usize;
    // VB6 declares these once, outside RestartPoint (frm:2342-2349).
    let mut tied = vec![false; n_cands];
    let mut n_tied = 0usize;
    let mut ties_on_iteration = 0usize;
    loop {
        // RestartPoint (frm:2355).
        let noise = draw_form_noise(grammar, rng, stats);

        let mut best_harmony = INITIAL_BEST_HARMONY;
        let mut winner_idx = 0usize; // frm:2377

        for (ci, cand) in candidates.iter().enumerate() {
            let harmony = candidate_harmony(&cand.violations, grammar, &noise, rng, stats);
            stats.tie_chances += 1; // frm:2588
            if best_harmony > harmony {
                // Outright victory (frm:2589-2603).
                winner_idx = ci;
                best_harmony = harmony;
                ties_on_iteration = 0;
                n_tied = 1;
                tied.iter_mut().for_each(|t| *t = false);
                tied[ci] = true;
            } else if best_harmony == harmony {
                // Tie (frm:2606-2620).
                if config.exponential_nhg {
                    stats.tie_warning = true;
                }
                ties_on_iteration += 1;
                n_tied += 1;
                tied[ci] = true;
            }
        }

        if n_tied > 1 {
            stats.ties += ties_on_iteration; // frm:2632
            if config.resolve_ties_by_skipping {
                consecutive_ties += 1;
                if consecutive_ties == MAX_CONSECUTIVE_TIES {
                    stats.infinity_warning = true;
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

/// Run settings the report echoes back ("Parameter Values Used").
#[derive(Debug, Clone)]
pub(crate) struct NhgReportParams {
    pub(crate) config: NhgVariantConfig,
    pub(crate) demi_gaussians: bool,
    /// `mNoise`: 0.1 for Exponential NHG, else 1.
    pub(crate) noise: f64,
    /// `mnuExactProportions.Checked` at the end of the run (cleared when VB6 falls back).
    pub(crate) exact_proportions: bool,
    pub(crate) initial_weights_mode: InitialRankings,
    pub(crate) schedule: LearningSchedule,
    /// `mReportedNumberOfDataPresentations`.
    pub(crate) reported_learning_trials: usize,
    /// `gCyclesToTest`.
    pub(crate) test_trials: usize,
    /// `mnuIncludeTableaux.Checked`.
    pub(crate) include_tableaux: bool,
    pub(crate) axis_mode: AxisMode,
    pub(crate) sort_candidates_by_harmony: bool,
}

/// Result of running the Noisy Harmonic Grammar algorithm
#[wasm_bindgen]
#[derive(Debug, Clone)]
pub struct NhgResult {
    /// Final constraint weights (in original constraint order)
    pub(crate) weights: Vec<f64>,
    /// Weights before learning (`mInitialWeight`)
    pub(crate) initial_weights: Vec<f64>,
    /// A priori rankings in effect (`gAPrioriRankingsTable`); empty when none.
    pub(crate) apriori: Vec<Vec<bool>>,
    /// Predicted probabilities from testing: test_probs[form_idx][cand_idx]
    pub(crate) test_probs: Vec<Vec<f64>>,
    /// Raw win counts from testing: test_counts[form_idx][cand_idx]
    pub(crate) test_counts: Vec<Vec<usize>>,
    /// How often each candidate was drawn as a training exemplar (`mActualFrequencyShare`)
    pub(crate) training_counts: Vec<Vec<usize>>,
    /// Log likelihood of training data under the tested grammar
    pub(crate) log_likelihood: f64,
    /// Summed squared error between input and generated proportions (`mErrorTerm`)
    pub(crate) error_term: f64,
    /// Denominator of the average error (`mTotalNumberOfRivals`)
    pub(crate) total_number_of_rivals: usize,
    /// Seconds spent learning (`mTimeMarker`)
    pub(crate) learning_time_secs: f64,
    /// Settings echoed by the report
    pub(crate) params: NhgReportParams,
    /// Monitoring counters and warning flags
    pub(crate) stats: NhgStats,
    /// Optional history of weights recorded during learning.
    pub(crate) history: Option<String>,
    /// Optional full (annotated) history: input, generated, heard, then plasticity+value per constraint.
    pub(crate) full_history: Option<String>,
    /// True if any candidate with positive frequency was assigned zero probability during testing.
    pub(crate) zero_prediction_warning: bool,
    /// VB6 MsgBox-and-continue cautions, in the order VB6 raised them.
    pub(crate) warnings: Vec<String>,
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

    /// Cautions VB6 showed in a MsgBox before carrying on (e.g. exact proportions requested
    /// with fractional frequencies).
    pub fn warnings(&self) -> Vec<String> {
        self.warnings.clone()
    }
}

// ─── Options validation and initial weights ───────────────────────────────────

/// Exponential NHG refuses an upper plasticity at or above this (frm:1150).
const MAX_EXPONENTIAL_UPPER_PLASTICITY: f64 = 0.5;

/// VB6 MsgBox shown (and the run continued) when every noise choice cancels out (frm:1167).
const NONSTOCHASTIC_WARNING: &str = "Caution:  by the choices you have made, the result will be non-stochastic (noise has no effect, one single winner per input).";

/// VB6 MsgBox shown once, at the first tie in Exponential NHG (frm:2616).
const EXPONENTIAL_TIE_WARNING: &str = "Caution:  a candidate has just yield two tied winners. A possible cause of this in Exponential HNG is that a weight has gone so low that its exponentiated version is represented as zero by the programming language; though there can be other causes. In any event, the result of this run should not be considered reliable.";

/// Margin tolerance of VB6 `AdjustAPrioriRankings_Up` ("Amazingly, the addition of x to y ...").
const APRIORI_MARGIN_TOLERANCE: f64 = 0.0001;

/// One raise made by `AdjustAPrioriRankings_Up`.
#[derive(Debug, Clone, PartialEq)]
struct AprioriRaise {
    /// The constraint that was raised.
    higher: usize,
    /// The constraint it must dominate.
    lower: usize,
    /// `mNumericalEquivalentOfStrictRanking - Margin`: how far the weight rose.
    delta: f64,
    /// The raised constraint's weight afterwards.
    new_weight: f64,
}

/// VB6 `AdjustAPrioriRankings_Up` (frm:1800): raise each dominating constraint until it exceeds
/// every constraint it dominates by `gap`, repeating until nothing changes. Returns the raises in
/// order (for the full history). Terminates because the table has been vetted as acyclic.
fn adjust_apriori_up(weights: &mut [f64], apriori: &[Vec<bool>], gap: f64) -> Vec<AprioriRaise> {
    let gap = single(gap);
    let mut raises = Vec::new();
    loop {
        let mut keep_going = false;
        for higher in 0..weights.len() {
            for lower in 0..weights.len() {
                if !apriori[higher][lower] {
                    continue;
                }
                let margin = single(weights[higher] - weights[lower]);
                if margin < gap - APRIORI_MARGIN_TOLERANCE {
                    weights[higher] = single(weights[lower] + gap);
                    keep_going = true;
                    raises.push(AprioriRaise {
                        higher,
                        lower,
                        delta: single(gap - margin),
                        new_weight: weights[higher],
                    });
                }
            }
        }
        if !keep_going {
            return raises;
        }
    }
}

/// The "Apriori" rows `AdjustAPrioriRankings_Up` writes to the full history (frm:1827-1840).
fn format_apriori_history_rows(tableau: &Tableau, raises: &[AprioriRaise]) -> String {
    use std::fmt::Write;
    let mut out = String::new();
    for raise in raises {
        write!(
            out,
            "Apriori\t{} >> {}\t",
            tableau.constraints[raise.higher].abbrev(),
            tableau.constraints[raise.lower].abbrev()
        )
        .unwrap();
        for c in 0..tableau.constraints.len() {
            if c == raise.higher {
                write!(
                    out,
                    "\t{}\t{}",
                    print_single(raise.delta as f32),
                    print_single(raise.new_weight as f32)
                )
                .unwrap();
            } else {
                out.push_str("\t\t");
            }
        }
        out.push('\n');
    }
    out
}

/// Check the options VB6 vets before running (`RunNoisyHarmonicGrammar`).
pub(crate) fn validate_nhg_options(opts: &crate::NhgOptions) -> Result<(), OtError> {
    // The VB6 check reads the plasticity text box, which a custom schedule replaces by "(cust.)".
    let uses_plasticity_box = opts.learning_schedule.trim().is_empty();
    if opts.exponential_nhg
        && uses_plasticity_box
        && opts.initial_plasticity >= MAX_EXPONENTIAL_UPPER_PLASTICITY
    {
        return Err(OtError::NhgExponentialPlasticityTooHigh {
            plasticity: opts.initial_plasticity,
        });
    }
    Ok(())
}

/// Weights each constraint starts with (VB6 `InitialWeights`, frm:1394-1450).
fn initial_weights(tableau: &Tableau, opts: &crate::NhgOptions) -> Result<Vec<f64>, OtError> {
    let n = tableau.constraints.len();
    match opts.initial_weights_mode {
        InitialRankings::AllSame => Ok(vec![0.0; n]),
        InitialRankings::MarkednessFaithfulness => Ok(tableau
            .constraints
            .iter()
            .map(|c| {
                single(if c.is_faithfulness() {
                    opts.initial_weight_faith
                } else {
                    opts.initial_weight_mark
                })
            })
            .collect()),
        mode @ (InitialRankings::FullyCustomized | InitialRankings::ValuesFromPreviousRun) => {
            let text = opts.initial_weights_text();
            if text.trim().is_empty() {
                let source = if mode == InitialRankings::FullyCustomized {
                    "customized initial weights"
                } else {
                    "previous run"
                };
                return Err(OtError::NhgInitialWeightsMissing { source });
            }
            parse_initial_weights(&text, n)
        }
    }
}

/// Read one `abbreviation<TAB>weight` line per constraint (frm:1441-1446).
pub(crate) fn parse_initial_weights(text: &str, constraints: usize) -> Result<Vec<f64>, OtError> {
    let lines: Vec<&str> = text.lines().collect();
    if lines.len() < constraints {
        return Err(OtError::NhgInitialWeightsTooShort {
            lines: lines.len(),
            constraints,
        });
    }
    Ok(lines[..constraints]
        .iter()
        .map(|line| {
            let line = line.trim_matches(' ');
            // `s.Residue`: everything after the first tab, or nothing.
            let residue = line.split_once('\t').map_or("", |(_, rest)| rest);
            single(crate::vb6::num::val(residue.trim_matches(' ')))
        })
        .collect())
}

/// The frequency of each candidate as a share of its form's total (`PercentageInInput`),
/// accumulated in `Single` like VB6; all zero when the form has no frequency.
pub(crate) fn input_proportions(form: &crate::tableau::InputForm) -> Vec<f32> {
    let total = form
        .candidates
        .iter()
        .fold(0.0f32, |sum, c| sum + c.frequency as f32);
    form.candidates
        .iter()
        .map(|c| {
            if total > 0.0 {
                c.frequency as f32 / total
            } else {
                0.0
            }
        })
        .collect()
}

/// Initial-weights file in VB6's layout (`abbreviation<TAB>100`), a template for the
/// customized option.
pub(crate) fn initial_weights_template(tableau: &Tableau) -> String {
    tableau
        .constraints
        .iter()
        .map(|c| {
            format!(
                "{}\t{}\n",
                c.abbrev(),
                crate::options::DEFAULT_CUSTOM_INITIAL_WEIGHT
            )
        })
        .collect()
}

#[wasm_bindgen]
impl Tableau {
    /// Starting text for a customized initial-weights file: one `abbreviation<TAB>100` line
    /// per constraint (VB6 `MakeFileForFullyCustomizedInitialWeights`).
    pub fn nhg_initial_weights_template(&self) -> String {
        initial_weights_template(self)
    }
}

// ─── Main NHG algorithm ───────────────────────────────────────────────────────

impl Tableau {
    /// Run the Noisy Harmonic Grammar algorithm with the schedule `opts` describes
    /// (its custom `learning_schedule`, else the default 4-stage schedule).
    /// Reproduces VB6 NoisyHarmonicGrammar.frm:NoisyHarmonicGrammarCore and NHGTestGrammar.
    pub fn run_nhg(&self, opts: &crate::NhgOptions) -> Result<NhgResult, OtError> {
        let schedule = crate::options::build_nhg_schedule(opts)?;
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
    ) -> Result<NhgResult, OtError> {
        // The chunked runner is the single implementation of the learning and
        // testing loops; the batch path just runs it to completion.
        let mut runner = NhgRunner::from_parts(self.clone(), schedule.clone(), opts)?;
        while !runner.run_chunk(usize::MAX) {}
        Ok(runner.take_result())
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
    initial_weights: Vec<f64>,
    /// A priori table (empty when none in effect).
    apriori: Vec<Vec<bool>>,
    params: NhgReportParams,

    // ── Mutable algorithm state ───────────────────────────────────────────────
    weights: Vec<f64>,
    selector: ExemplarSelector,
    rng: Rng,
    phase: NhgPhase,
    current_stage: usize,
    current_trial_in_stage: usize,
    trials_completed: usize,
    stats: NhgStats,
    /// VB6 `DummyCounter` of `NoisyHarmonicGrammarCore`: history is written when it passes
    /// `REPORTING_FREQUENCY`.
    history_counter: usize,
    /// VB6 `TotalCycles`, the progress box's cycle: `REPORTING_FREQUENCY` more each time the
    /// history counter wraps (every 201st trial), so it trails the trial count.
    reported_cycles: usize,
    training_counts: Vec<Vec<usize>>,
    learning_start: chrono::DateTime<chrono::Utc>,
    learning_time_secs: f64,
    warnings: Vec<String>,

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
        let schedule = crate::options::build_nhg_schedule(opts)?;
        Self::from_parts(tableau, schedule, opts)
    }
}

impl NhgRunner {
    /// Build a runner from already-parsed parts. Shared by the WASM constructor
    /// and the batch `Tableau::run_nhg_with_schedule`.
    pub(crate) fn from_parts(
        tableau: Tableau,
        schedule: LearningSchedule,
        opts: &crate::NhgOptions,
    ) -> Result<NhgRunner, OtError> {
        validate_nhg_options(opts)?;
        let is_faith: Vec<bool> = tableau
            .constraints
            .iter()
            .map(|c| c.is_faithfulness())
            .collect();
        let noise_std = if opts.exponential_nhg { 0.1 } else { 1.0 };
        let variant_config = NhgVariantConfig::from_opts(opts);
        let initial_weights = initial_weights(&tableau, opts)?;
        let use_apriori = !opts.apriori_text.trim().is_empty();

        let mut warnings = Vec::new();
        if variant_config.post_mult_noise
            && variant_config.noise_for_zero_cells
            && !variant_config.noise_by_cell
            && !variant_config.late_noise
            && variant_config.negative_weights_ok
        {
            warnings.push(NONSTOCHASTIC_WARNING.to_string());
        }

        // Cumulative-interval exemplar selection (VB6 FrequencyThresholds).
        let selector = ExemplarSelector::new(&tableau, Precision::Single, opts.exact_proportions);
        warnings.extend(selector.exact_fallback_warning());

        // A priori rankings (frm:1351-1369). VB6 keeps `mUseAPrioriRankings` on even when it
        // gives up on the file, so the learning loop's `Stop` is reached either way.
        let crate::apriori::AprioriRankings {
            table: apriori,
            warnings: apriori_warnings,
            ..
        } = crate::options::parse_nhg_apriori(&tableau, opts)?;
        warnings.extend(apriori_warnings);
        let mut weights = initial_weights.clone();
        let apriori_raises = if apriori.is_empty() {
            Vec::new()
        } else {
            adjust_apriori_up(&mut weights, &apriori, opts.apriori_gap)
        };

        let schedule = if let Some(pool_size) = selector
            .exact_pool_size()
            .filter(|_| schedule.is_default_built)
        {
            // VB6 rounds trials up to the exact pool only for the default
            // schedule (frm:1723-1738); custom schedules are used as given.
            let mut s = schedule;
            s.round_stages_to_multiple(pool_size);
            s
        } else {
            schedule
        };
        let total_learning_trials = schedule.total_cycles();
        if use_apriori && total_learning_trials > 0 && !selector.is_empty() {
            return Err(OtError::NhgAprioriNotImplemented);
        }
        // Quirk (frm:1738-1741): the default schedule reports the cycles box as typed (even when
        // it is not a multiple of 4), unless exact proportions rounded it.
        let reported_learning_trials =
            if schedule.is_default_built && selector.exact_pool_size().is_none() {
                opts.cycles
            } else {
                total_learning_trials
            };

        let history_buf = opts.generate_history.then(|| {
            let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
            format!("{}\n", abbrevs.join("\t"))
        });

        let full_history_buf = opts.generate_full_history.then(|| {
            use std::fmt::Write;
            // frm:1485-1500, 1909-1921: header and "(Initial)" row both end in a tab.
            let mut header = String::from("Trial\tInput\tGenerated\tHeard\t");
            if use_apriori {
                header.push_str("Adj. Num\t");
            }
            for c in &tableau.constraints {
                write!(header, "{}\tnow\t", c.abbrev()).unwrap();
            }
            header.push('\n');
            header.push_str(&format_apriori_history_rows(&tableau, &apriori_raises));
            header.push_str("(Initial)\t\t\t\t");
            for &w in &weights {
                write!(header, "\t{}\t", print_single(w as f32)).unwrap();
            }
            header.push('\n');
            header
        });

        let test_counts = tableau
            .forms
            .iter()
            .map(|f| vec![0usize; f.candidates.len()])
            .collect();
        let training_counts = tableau
            .forms
            .iter()
            .map(|f| vec![0usize; f.candidates.len()])
            .collect();
        let gaussian_mode = if opts.demi_gaussians {
            GaussianMode::DemiGaussian
        } else {
            GaussianMode::Standard
        };

        let params = NhgReportParams {
            config: variant_config.clone(),
            demi_gaussians: opts.demi_gaussians,
            noise: noise_std,
            exact_proportions: opts.exact_proportions
                && selector.exact_fallback_warning().is_none(),
            initial_weights_mode: opts.initial_weights_mode,
            schedule: schedule.clone(),
            reported_learning_trials,
            test_trials: opts.test_trials,
            include_tableaux: opts.include_tableaux,
            axis_mode: opts.axis_mode,
            sort_candidates_by_harmony: opts.sort_candidates_by_harmony,
        };

        Ok(NhgRunner {
            schedule,
            noise_std,
            test_trials: opts.test_trials,
            total_learning_trials,
            is_faith,
            variant_config,
            exponential_nhg: opts.exponential_nhg,
            negative_weights_ok: opts.negative_weights_ok,
            weights,
            initial_weights,
            apriori,
            params,
            selector,
            rng: Rng::new(gaussian_mode),
            phase: NhgPhase::Learning,
            current_stage: 0,
            current_trial_in_stage: 0,
            trials_completed: 0,
            stats: NhgStats::default(),
            history_counter: 0,
            reported_cycles: 0,
            training_counts,
            learning_start: chrono::Utc::now(),
            learning_time_secs: 0.0,
            warnings,
            history_buf,
            full_history_buf,
            test_counts,
            test_trials_completed: 0,
            tableau,
            result: None,
        })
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

    /// The progress box (VB6 `NoisyHarmonicGrammarReportProgress`, then `NHGTestGrammar`'s
    /// test progress).
    pub fn progress_text(&self) -> String {
        match self.phase {
            NhgPhase::Learning => crate::output::nhg::learning_progress_text(
                &crate::output::nhg::NhgProgress {
                    cycle: self.reported_cycles,
                    reported_total: self.params.reported_learning_trials,
                    stage: self.schedule.current_stage(self.current_stage),
                    custom_schedule: !self.schedule.is_default_built,
                    weights: &self.weights,
                },
                &self.tableau,
            ),
            NhgPhase::Testing | NhgPhase::Done => crate::output::nhg::testing_progress_text(
                self.test_trials_completed,
                self.test_trials,
            ),
        }
    }

    /// Extract the final NhgResult. Only valid after `run_chunk` returns true.
    pub fn take_result(&mut self) -> NhgResult {
        self.result
            .take()
            .expect("NhgRunner: take_result called before completion")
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
    fn progress_text(&self) -> String {
        NhgRunner::progress_text(self)
    }
}

impl NhgRunner {
    fn run_learning_chunk(&mut self, max_trials: usize) -> bool {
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
                crate::ot_log!(
                    "NHG stage {}/{} complete",
                    self.current_stage + 1,
                    self.schedule.stages.len()
                );
                self.current_stage += 1;
                self.current_trial_in_stage = 0;
                continue;
            }

            // Select training exemplar
            let ((selected_form, selected_cand), matched) =
                self.selector.select_counted(&mut self.rng);
            // VB6 tallies the learning frequency only inside the interval match; a miss
            // reuses the previous exemplar uncounted.
            if matched {
                self.training_counts[selected_form][selected_cand] += 1;
            }

            let generated = {
                let grammar = Grammar {
                    weights: &self.weights,
                    noise_std: self.noise_std,
                    config: &self.variant_config,
                };
                generate_form(
                    &self.tableau.forms[selected_form].candidates,
                    &grammar,
                    &mut self.rng,
                    &mut self.stats,
                )
            };

            if generated != NO_WINNER && generated != selected_cand {
                self.adjust_weights(selected_form, generated, selected_cand);
            }

            self.current_trial_in_stage += 1;
            self.trials_completed += 1;
            work_done += 1;
            self.record_history_if_due();
        }

        false
    }

    /// Weight update for one mismatch (frm:2140-2215): move each differing constraint by the
    /// plasticity times the violation difference, clipping at zero unless negatives are allowed.
    fn adjust_weights(&mut self, form_idx: usize, generated: usize, heard: usize) {
        use std::fmt::Write;
        let nc = self.weights.len();
        let (plast_mark, plast_faith) = {
            let stage = &self.schedule.stages[self.current_stage];
            (stage.plast_mark, stage.plast_faith)
        };
        let form = &self.tableau.forms[form_idx];
        let winner = &form.candidates[generated];
        let target = &form.candidates[heard];

        if let Some(buf) = self.full_history_buf.as_mut() {
            write!(buf, "{}\t{}\t{}", form.input, winner.form, target.form).unwrap();
        }
        for c in 0..nc {
            let wv = winner.violations[c] as f64;
            let tv = target.violations[c] as f64;
            if wv == tv {
                if let Some(buf) = self.full_history_buf.as_mut() {
                    buf.push_str("\t\t");
                }
                continue;
            }
            let plast = single(if self.is_faith[c] {
                plast_faith
            } else {
                plast_mark
            });
            // frm:2200-2210: `Single * Long` is a Double, rounded when stored.
            let mut w = single(self.weights[c] + plast * (wv - tv));
            self.stats.record_weight_check(w < 0.0);
            if w < 0.0 && !self.negative_weights_ok && !self.exponential_nhg {
                w = 0.0;
            }
            self.weights[c] = w;
            if let Some(buf) = self.full_history_buf.as_mut() {
                // VB6 prints the unsigned plasticity, not the signed change.
                write!(
                    buf,
                    "\t{}\t{}",
                    print_single(plast as f32),
                    print_single(w as f32)
                )
                .unwrap();
            }
        }
        if let Some(buf) = self.full_history_buf.as_mut() {
            buf.push('\n');
        }
    }

    /// The "every so often" block of `NoisyHarmonicGrammarCore` (frm:2022-2046): the counter runs
    /// 0..=`REPORTING_FREQUENCY`, so the weights are written on every 201st trial.
    fn record_history_if_due(&mut self) {
        if self.history_counter < REPORTING_FREQUENCY {
            self.history_counter += 1;
            return;
        }
        self.history_counter = 0;
        self.reported_cycles += REPORTING_FREQUENCY;
        if let Some(buf) = self.history_buf.as_mut() {
            for &w in &self.weights {
                buf.push_str(&print_single(w as f32));
                buf.push('\t');
            }
            buf.push('\n');
        }
    }

    fn start_testing(&mut self) -> bool {
        self.learning_time_secs =
            (chrono::Utc::now() - self.learning_start).num_milliseconds() as f64 / 1000.0;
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
            for fi in 0..self.tableau.forms.len() {
                let winner = {
                    let grammar = Grammar {
                        weights: &self.weights,
                        noise_std: self.noise_std,
                        config: &self.variant_config,
                    };
                    generate_form(
                        &self.tableau.forms[fi].candidates,
                        &grammar,
                        &mut self.rng,
                        &mut self.stats,
                    )
                };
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

    /// The post-processing half of `NHGTestGrammar` (frm:2893-2960).
    fn finalize(&mut self) {
        // VB6 divides a Long by the Single sum of the counts.
        let test_probs: Vec<Vec<f64>> = self
            .test_counts
            .iter()
            .map(|form_counts| {
                let total: usize = form_counts.iter().sum();
                if total == 0 {
                    vec![0.0; form_counts.len()]
                } else {
                    form_counts
                        .iter()
                        .map(|&c| f64::from(c as f32 / total as f32))
                        .collect()
                }
            })
            .collect();

        // Squared error accumulates in a Single; `^ 2` is a Double.
        let mut error_term = 0.0f32;
        let mut total_number_of_rivals = 0usize;
        for (form, probs) in self.tableau.forms.iter().zip(&test_probs) {
            for (in_input, generated) in input_proportions(form).into_iter().zip(probs) {
                let difference = in_input - *generated as f32;
                error_term = (f64::from(error_term) + f64::from(difference).powi(2)) as f32;
            }
            total_number_of_rivals += form.candidates.len() + 1;
        }

        let crate::learning::likelihood::LogLikelihood {
            value: log_likelihood,
            includes_zero_probability: zero_prediction_warning,
        } = crate::learning::likelihood::calculate_log_likelihood(&self.tableau, &test_probs);

        let mut warnings = std::mem::take(&mut self.warnings);
        if self.stats.tie_warning {
            warnings.push(EXPONENTIAL_TIE_WARNING.to_string());
        }

        self.phase = NhgPhase::Done;
        self.result = Some(NhgResult {
            weights: self.weights.clone(),
            initial_weights: self.initial_weights.clone(),
            apriori: self.apriori.clone(),
            test_probs,
            test_counts: self.test_counts.clone(),
            training_counts: self.training_counts.clone(),
            log_likelihood,
            error_term: f64::from(error_term),
            total_number_of_rivals,
            learning_time_secs: self.learning_time_secs,
            params: self.params.clone(),
            stats: self.stats.clone(),
            history: self.history_buf.take(),
            full_history: self.full_history_buf.take(),
            zero_prediction_warning,
            warnings,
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
        let result = tableau
            .run_nhg(&crate::NhgOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.002,
                test_trials: 200,
                ..Default::default()
            })
            .unwrap();

        // All weights should be finite
        let nc = tableau.constraint_count();
        for c_idx in 0..nc {
            let w = result.get_weight(c_idx);
            assert!(
                w.is_finite(),
                "Weight {} should be finite, got {}",
                c_idx,
                w
            );
            assert!(
                w >= 0.0,
                "Weight {} should be >= 0 (no negatives by default), got {}",
                c_idx,
                w
            );
        }

        // Log likelihood should be finite
        assert!(
            result.log_likelihood().is_finite(),
            "Log likelihood should be finite"
        );
    }

    #[test]
    fn test_nhg_test_probs_sum_to_one() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let result = tableau
            .run_nhg(&crate::NhgOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.002,
                test_trials: 500,
                ..Default::default()
            })
            .unwrap();

        for form_idx in 0..tableau.form_count() {
            let form = tableau.get_form(form_idx).unwrap();
            let total: f64 = (0..form.candidate_count())
                .map(|ci| result.get_test_prob(form_idx, ci))
                .sum();
            // Total can be 0 (all ties skipped) or ~1 (normal operation)
            if total > 0.0 {
                assert!(
                    (total - 1.0).abs() < 1e-6,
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
        let result = tableau
            .run_nhg(&crate::NhgOptions {
                cycles: 2000,
                initial_plasticity: 2.0,
                final_plasticity: 0.002,
                test_trials: 1000,
                ..Default::default()
            })
            .unwrap();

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
        let result = tableau
            .run_nhg(&crate::NhgOptions {
                cycles: 500,
                initial_plasticity: 0.05,
                final_plasticity: 0.0002,
                test_trials: 200,
                exponential_nhg: true,
                ..Default::default()
            })
            .unwrap();
        // Weights should remain finite (may be negative in exponential mode)
        let nc = tableau.constraint_count();
        for c_idx in 0..nc {
            assert!(
                result.get_weight(c_idx).is_finite(),
                "Weight should be finite"
            );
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
        let result = tableau
            .run_nhg_with_schedule(
                &schedule,
                &crate::NhgOptions {
                    test_trials: 200,
                    ..Default::default()
                },
            )
            .unwrap();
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
        let result = tableau
            .run_nhg_with_schedule(
                &schedule,
                &crate::NhgOptions {
                    test_trials: 200,
                    ..Default::default()
                },
            )
            .unwrap();
        let output = result.format_output(&tableau, "test.txt");
        assert!(output.contains("      Stage   Trials   PlastMark  PlastFaith \n     1        250        2.000      0.500      \n"), "{output}");
    }

    #[test]
    fn test_nhg_history_generation() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let result = tableau
            .run_nhg(&crate::NhgOptions {
                cycles: 1000,
                initial_plasticity: 2.0,
                final_plasticity: 0.002,
                test_trials: 200,
                ..Default::default()
            })
            .unwrap();
        assert!(
            result.history().is_none(),
            "history should be None when not requested"
        );

        // Now with generate_history=true
        let schedule =
            crate::learning::schedule::LearningSchedule::default_4stage(1000, 2.0, 0.002);
        let result = tableau
            .run_nhg_with_schedule(
                &schedule,
                &crate::NhgOptions {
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

        // Header: constraint abbreviations (no trial column)
        let nc = tableau.constraint_count();
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        assert_eq!(
            header_cols.len(),
            nc,
            "header should have {} constraint columns",
            nc
        );
        assert!(!lines[0].ends_with('\t'), "header has no trailing tab");

        // VB6's counter runs 0..=200, so rows come on trials 201, 402, 603, 804.
        assert_eq!(
            lines.len() - 1,
            4,
            "should have 4 data rows for 1000 trials"
        );

        // Each data row has nc `Print #` values, each followed by a tab.
        for line in &lines[1..] {
            assert!(line.ends_with('\t'), "{line:?}");
            let cols: Vec<&str> = line.trim_end_matches('\t').split('\t').collect();
            assert_eq!(cols.len(), nc, "each row should have {} columns", nc);
        }
    }

    #[test]
    fn test_nhg_full_history_generation() {
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let schedule = crate::learning::schedule::LearningSchedule::default_4stage(500, 2.0, 0.002);
        let result = tableau
            .run_nhg_with_schedule(
                &schedule,
                &crate::NhgOptions {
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

        // Header: Trial \t Input \t Generated \t Heard \t [abbrev \t now] per constraint
        // = 4 leading + 2*nc columns, plus the trailing tab VB6 leaves
        let header_cols: Vec<&str> = lines[0].split('\t').collect();
        assert_eq!(
            header_cols.len(),
            5 + 2 * nc,
            "header should have 4 leading + 2*{} constraint columns and a trailing tab",
            nc
        );
        assert_eq!(header_cols[0], "Trial");
        assert_eq!(header_cols[1], "Input");
        assert_eq!(header_cols[2], "Generated");
        assert_eq!(header_cols[3], "Heard");

        // Initial row
        assert!(
            lines[1].starts_with("(Initial)\t\t\t\t"),
            "second line should be initial row"
        );
        let init_cols: Vec<&str> = lines[1].split('\t').collect();
        assert_eq!(
            init_cols.len(),
            5 + 2 * nc,
            "initial row should match header column count"
        );

        // Data rows have 3 leading columns (no trial number — VB6 bug) + 2*nc
        assert!(
            lines.len() > 2,
            "should have data rows after header + initial"
        );
        for line in &lines[2..] {
            let cols: Vec<&str> = line.split('\t').collect();
            assert_eq!(
                cols.len(),
                3 + 2 * nc,
                "data rows should have 3 leading + 2*{} constraint columns (VB6 misalignment)",
                nc
            );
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
        let result = tableau
            .run_nhg(&crate::NhgOptions {
                cycles: 500,
                initial_plasticity: 2.0,
                final_plasticity: 0.002,
                test_trials: 200,
                ..Default::default()
            })
            .unwrap();
        assert!(
            result.full_history().is_none(),
            "full_history should be None when disabled"
        );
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
        Candidate {
            form: String::new(),
            frequency: 0.0,
            violations: violations.to_vec(),
        }
    }

    /// Run `generate_form` on a scripted Gaussian stream; returns (winner, draws).
    fn run_scripted(
        cfg: &NhgVariantConfig,
        weights: &[f64],
        cands: &[Candidate],
        gauss: &[f64],
    ) -> (usize, usize) {
        let mut rng = Rng::new(GaussianMode::Standard);
        rng.script_gaussians(gauss);
        let grammar = Grammar {
            weights,
            noise_std: 1.0,
            config: cfg,
        };
        let w = generate_form(cands, &grammar, &mut rng, &mut NhgStats::default());
        (w, rng.gaussian_calls)
    }

    fn harmony_scripted(
        cfg: &NhgVariantConfig,
        weights: &[f64],
        viols: &[i32],
        noise_std: f64,
        gauss: &[f64],
    ) -> f64 {
        let mut rng = Rng::new(GaussianMode::Standard);
        rng.script_gaussians(gauss);
        let grammar = Grammar {
            weights,
            noise_std,
            config: cfg,
        };
        let mut stats = NhgStats::default();
        let noise = draw_form_noise(&grammar, &mut rng, &mut stats);
        candidate_harmony(viols, &grammar, &noise, &mut rng, &mut stats)
    }

    #[test]
    fn late_noise_draws_one_gaussian_per_constraint_cell() {
        // frm:2575-2584: every cell (zero-violation ones too) gets its own draw.
        let cands = [cand(&[1, 0, 0]), cand(&[0, 2, 0])];
        let w = [1.0, 1.0, 1.0];
        let by_cell = config(|c| {
            c.late_noise = true;
            c.noise_by_cell = true;
        });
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
        let c_variant = config(|c| {
            c.post_mult_noise = true;
            c.noise_for_zero_cells = true;
        });
        let mut x = 0.37f64;
        for _ in 0..200 {
            let stream: Vec<f64> = (0..4)
                .map(|_| {
                    x = (x * 9301.0 + 0.49297).fract();
                    (x - 0.5) * 6.0
                })
                .collect();
            // Compare harmonies (not winners): zeroed cells can tie, and ties are random.
            for viols in cands {
                assert_eq!(
                    harmony_scripted(&c_variant, &w, viols, 1.0, &stream),
                    harmony_scripted(&d, &w, viols, 1.0, &stream)
                );
            }
        }
        // With negatives allowed the zero-cell noise survives.
        let c_neg = config(|c| {
            c.post_mult_noise = true;
            c.noise_for_zero_cells = true;
            c.negative_weights_ok = true;
        });
        let h = harmony_scripted(&c_neg, &w, &[0, 0], 1.0, &[0.5, -0.25]);
        assert_eq!(h, 0.25);
    }

    #[test]
    fn per_cell_post_mult_check_reduces_to_negative_weight() {
        // frm:2563-2572: Perturbation is unfilled in per-cell mode, so only a
        // negative *weight* zeroes a nonzero cell; large negative noise does not.
        let e = config(|c| {
            c.post_mult_noise = true;
            c.noise_by_cell = true;
        });
        assert_eq!(harmony_scripted(&e, &[1.0], &[1], 1.0, &[-5.0]), -4.0);
        assert_eq!(harmony_scripted(&e, &[-1.0], &[1], 1.0, &[5.0]), 0.0);
        // Exponential mode is checked too (frm:2563 applies to both forms).
        let e_exp = config(|c| {
            c.post_mult_noise = true;
            c.noise_by_cell = true;
            c.exponential_nhg = true;
        });
        assert_eq!(harmony_scripted(&e_exp, &[-1.0], &[1], 1.0, &[0.0]), 0.0);
    }

    #[test]
    fn noise_scale_applies_only_to_variant_a() {
        // frm:2372 scales by mNoise; frm:2365 and the others do not.
        let a = config(|c| c.exponential_nhg = true);
        let expected_a = single((single(0.1f64 * 1.0)).exp());
        assert_eq!(harmony_scripted(&a, &[0.0], &[1], 0.1, &[1.0]), expected_a);
        let c_exp = config(|c| {
            c.exponential_nhg = true;
            c.post_mult_noise = true;
        });
        assert_eq!(
            harmony_scripted(&c_exp, &[0.0], &[1], 0.1, &[1.0]),
            single(1.0f64.exp())
        );
    }

    #[test]
    fn b_prime_clamps_negative_local_weight_and_draws_for_zero_cells() {
        // frm:2431-2437: clamp applies even in exponential mode; the Gaussian
        // is drawn for every cell, including zero-violation ones (frm:2421).
        let b_exp = config(|c| {
            c.noise_by_cell = true;
            c.exponential_nhg = true;
        });
        assert_eq!(harmony_scripted(&b_exp, &[1.0], &[1], 1.0, &[-3.0]), 1.0); // exp(0) * 1
        let mut rng = Rng::new(GaussianMode::Standard);
        let grammar = Grammar {
            weights: &[1.0, 1.0],
            noise_std: 1.0,
            config: &b_exp,
        };
        let mut stats = NhgStats::default();
        let noise = draw_form_noise(&grammar, &mut rng, &mut stats);
        candidate_harmony(&[0, 0], &grammar, &noise, &mut rng, &mut stats);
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

    // ── Output-facing behaviour: stats, warnings, initial weights ──────────────

    #[test]
    fn variant_a_counts_a_chance_per_constraint_and_a_dip_below_zero() {
        // frm:2373-2376: chances count every perturbed weight; dips count before clamping.
        let cfg = config(|_| {});
        let w = [0.0, 5.0];
        let mut rng = Rng::new(GaussianMode::Standard);
        rng.script_gaussians(&[-1.0, 0.5]);
        let mut stats = NhgStats::default();
        let grammar = Grammar {
            weights: &w,
            noise_std: 1.0,
            config: &cfg,
        };
        draw_form_noise(&grammar, &mut rng, &mut stats);
        assert_eq!((stats.below_zero, stats.below_zero_chances), (1, 2));
    }

    #[test]
    fn exponential_ties_set_the_tie_warning_and_count_chances() {
        let cfg = config(|c| {
            c.exponential_nhg = true;
            c.late_noise = false;
        });
        let cands = [cand(&[1]), cand(&[1])];
        let mut rng = Rng::new(GaussianMode::Standard);
        rng.script_gaussians(&[0.0]);
        let mut stats = NhgStats::default();
        let grammar = Grammar {
            weights: &[1.0],
            noise_std: 0.0,
            config: &cfg,
        };
        generate_form(&cands, &grammar, &mut rng, &mut stats);
        assert!(stats.tie_warning);
        assert_eq!((stats.ties, stats.tie_chances), (1, 2));
        // Without the exponential flag a tie is counted but not flagged.
        let plain = config(|_| {});
        let mut stats = NhgStats::default();
        let grammar = Grammar {
            weights: &[1.0],
            noise_std: 0.0,
            config: &plain,
        };
        generate_form(&cands, &grammar, &mut rng, &mut stats);
        assert!(!stats.tie_warning);
        assert_eq!(stats.ties, 1);
    }

    #[test]
    fn exponential_nhg_rejects_a_high_upper_plasticity() {
        let tableau = Tableau::parse(&load_tiny_example()).unwrap();
        let opts = crate::NhgOptions {
            exponential_nhg: true,
            ..Default::default()
        };
        assert_eq!(
            tableau.run_nhg(&opts).unwrap_err(),
            OtError::NhgExponentialPlasticityTooHigh { plasticity: 2.0 }
        );
    }

    #[test]
    fn initial_weights_modes() {
        let tableau = Tableau::parse(&load_tiny_example()).unwrap();
        let nc = tableau.constraint_count();
        let run = |opts: crate::NhgOptions| {
            tableau.run_nhg(&crate::NhgOptions {
                cycles: 0,
                test_trials: 0,
                ..opts
            })
        };

        let separate = run(crate::NhgOptions {
            initial_weights_mode: InitialRankings::MarkednessFaithfulness,
            initial_weight_mark: 7.0,
            initial_weight_faith: 2.5,
            ..Default::default()
        })
        .unwrap();
        let faith: Vec<f64> = (0..nc).map(|c| separate.get_weight(c)).collect();
        assert_eq!(faith, vec![7.0, 7.0, 2.5, 2.5]); // *NoOns *Coda Max Dep

        let text = "a\t1.5\nb\t 4\nc\tx\nd\t-2\n";
        let custom = run(crate::NhgOptions {
            initial_weights_mode: InitialRankings::FullyCustomized,
            initial_weights_text: text.to_string(),
            ..Default::default()
        })
        .unwrap();
        assert_eq!(
            (0..nc).map(|c| custom.get_weight(c)).collect::<Vec<_>>(),
            vec![1.5, 4.0, 0.0, -2.0]
        );

        let previous = run(crate::NhgOptions {
            initial_weights_mode: InitialRankings::ValuesFromPreviousRun,
            initial_weights_text: custom.most_recent_weights(&tableau),
            ..Default::default()
        })
        .unwrap();
        assert_eq!(
            (0..nc).map(|c| previous.get_weight(c)).collect::<Vec<_>>(),
            vec![1.5, 4.0, 0.0, -2.0]
        );

        let short = crate::NhgOptions {
            initial_weights_mode: InitialRankings::FullyCustomized,
            initial_weights_text: "a\t1\n".into(),
            ..Default::default()
        };
        assert_eq!(
            run(short).unwrap_err(),
            OtError::NhgInitialWeightsTooShort {
                lines: 1,
                constraints: nc
            }
        );
        let missing = crate::NhgOptions {
            initial_weights_mode: InitialRankings::ValuesFromPreviousRun,
            ..Default::default()
        };
        assert_eq!(
            run(missing).unwrap_err().code(),
            "nhg_initial_weights_missing"
        );
    }

    #[test]
    fn warnings_cover_fractional_exact_proportions_and_nonstochastic_choices() {
        let tableau = Tableau::parse("\t\t\tC1\n\t\t\tC1\ni\ta\t1.5\t1\n\tb\t0\t\n").unwrap();
        let base = crate::NhgOptions {
            cycles: 4,
            test_trials: 2,
            ..Default::default()
        };
        let fractional = tableau
            .run_nhg(&crate::NhgOptions {
                exact_proportions: true,
                ..base_clone(&base)
            })
            .unwrap();
        assert_eq!(
            fractional.warnings(),
            vec![crate::learning::exemplars::EXACT_FALLBACK_WARNING.to_string()]
        );
        let nonstochastic = tableau
            .run_nhg(&crate::NhgOptions {
                post_mult_noise: true,
                noise_for_zero_cells: true,
                negative_weights_ok: true,
                ..base_clone(&base)
            })
            .unwrap();
        assert_eq!(
            nonstochastic.warnings(),
            vec![NONSTOCHASTIC_WARNING.to_string()]
        );
        assert!(tableau.run_nhg(&base).unwrap().warnings().is_empty());
    }

    fn base_clone(base: &crate::NhgOptions) -> crate::NhgOptions {
        crate::NhgOptions {
            cycles: base.cycles,
            test_trials: base.test_trials,
            ..Default::default()
        }
    }

    #[test]
    fn full_history_rows_print_unsigned_plasticity_and_new_weight() {
        // One constraint prefers the heard form; a single mismatch must show `" 2 "` and the weight.
        let tableau = Tableau::parse("\t\t\tC1\n\t\t\tC1\ni\ta\t1\t1\n\tb\t0\t\n").unwrap();
        let opts = crate::NhgOptions {
            cycles: 8,
            test_trials: 0,
            generate_full_history: true,
            // One stage at plasticity 2: with the default 4-stage schedule a first mismatch after
            // stage 1 would show a smaller plasticity (made this test flaky).
            learning_schedule: "Trials\tPlastMark\tPlastFaith\n8\t2\t2\n".to_string(),
            ..Default::default()
        };
        let history = tableau.run_nhg(&opts).unwrap().full_history().unwrap();
        let lines: Vec<&str> = history.lines().collect();
        assert_eq!(lines[0], "Trial\tInput\tGenerated\tHeard\tC1\tnow\t");
        assert_eq!(lines[1], "(Initial)\t\t\t\t\t 0 \t");
        // Only mismatches are logged: generated b, heard a; plasticity 2 (first stage), weight 2.
        assert!(
            lines.len() == 2 || lines[2].starts_with("i\tb\ta\t 2 \t"),
            "{lines:?}"
        );
    }
    const TWO_CONSTRAINTS: &str = "\t\t\tC1\tC2\n\t\t\tC1\tC2\ni\ta\t1\t1\t\n\tb\t0\t\t1\n";
    const C1_OVER_C2: &str = "\tC1\tC2\nC1\t\t1\nC2\t\t\n";

    fn apriori_opts(text: &str) -> crate::NhgOptions {
        crate::NhgOptions {
            cycles: 0,
            test_trials: 0,
            generate_full_history: true,
            apriori_text: text.to_string(),
            input_file_name: "Two.txt".to_string(),
            ..Default::default()
        }
    }

    #[test]
    fn apriori_rankings_with_learning_stop_like_vb6() {
        let tableau = Tableau::parse(TWO_CONSTRAINTS).unwrap();
        let opts = crate::NhgOptions {
            cycles: 8,
            test_trials: 0,
            apriori_text: C1_OVER_C2.to_string(),
            ..Default::default()
        };
        assert_eq!(
            tableau.run_nhg(&opts).unwrap_err().code(),
            "nhg_apriori_not_implemented"
        );
        // VB6 keeps the a priori flag on after rejecting the file, so it stops there too.
        let rejected = crate::NhgOptions {
            apriori_text: "\tX\tC2\nC1\t\t\nC2\t\t\n".to_string(),
            ..opts
        };
        assert_eq!(
            tableau.run_nhg(&rejected).unwrap_err().code(),
            "nhg_apriori_not_implemented"
        );
    }

    #[test]
    fn apriori_rankings_raise_initial_weights_and_report() {
        let tableau = Tableau::parse(TWO_CONSTRAINTS).unwrap();
        let mut opts = apriori_opts(C1_OVER_C2);
        opts.apriori_gap = 7.5;
        let result = tableau.run_nhg(&opts).unwrap();
        assert_eq!(result.get_weight(0), 7.5);
        assert_eq!(result.get_weight(1), 0.0);
        let history = result.full_history().unwrap();
        let lines: Vec<&str> = history.lines().collect();
        assert_eq!(
            lines[0],
            "Trial\tInput\tGenerated\tHeard\tAdj. Num\tC1\tnow\tC2\tnow\t"
        );
        assert_eq!(lines[1], "Apriori\tC1 >> C2\t\t 7.5 \t 7.5 \t\t");
        assert!(lines[2].starts_with("(Initial)"));
        let report = result.format_output(&tableau, "Two.txt");
        assert!(report.contains("A Priori Rankings"), "{report}");
        assert!(report.contains("yes"));
    }

    #[test]
    fn apriori_default_gap_is_vb6s_twenty() {
        let tableau = Tableau::parse(TWO_CONSTRAINTS).unwrap();
        let result = tableau.run_nhg(&apriori_opts(C1_OVER_C2)).unwrap();
        assert_eq!(result.get_weight(0), 20.0);
    }

    #[test]
    fn rejected_apriori_file_warns_with_real_names_and_leaves_weights() {
        let tableau = Tableau::parse(TWO_CONSTRAINTS).unwrap();
        let result = tableau
            .run_nhg(&apriori_opts("\tX\tC2\nC1\t\t\nC2\t\t\n"))
            .unwrap();
        let warnings = result.warnings();
        assert_eq!(warnings.len(), 1);
        assert!(warnings[0].contains("file, TwoAPriori.txt, column"));
        assert!(warnings[0].contains("input file Two.txt,"));
        assert_eq!(result.get_weight(0), 0.0);
        assert!(
            !result
                .format_output(&tableau, "Two.txt")
                .contains("A Priori Rankings")
        );
    }

    /// The progress box: VB6 prints one cycle short of the total, and its cycle count
    /// (`TotalCycles`) grows by 200 every 201 trials (tour screenshot 68: `# 236600 / 999999`).
    #[test]
    fn progress_text_reports_trailing_cycle_count() {
        let text = load_tiny_example();
        let opts = crate::NhgOptions {
            cycles: 1000,
            initial_plasticity: 0.01,
            final_plasticity: 0.0001,
            test_trials: 1000,
            ..Default::default()
        };
        let mut runner = super::NhgRunner::new(&text, &opts).unwrap();
        assert_eq!(
            runner.progress_text(),
            "Completed learning cycle # 0 / 999 \n\
             Plasticity is currently 0.010.\n\
             Current weights:\n\
             0.000         *No Onset\n\
             0.000         *Coda\n\
             0.000         Max(t)\n\
             0.000         Dep(?)\n"
        );
        runner.run_chunk(402);
        assert!(
            runner
                .progress_text()
                .starts_with("Completed learning cycle # 400 / 999 \n")
        );
        while runner.progress()[0] < 1500.0 {
            runner.run_chunk(1);
        }
        // VB6 first reports at the start of trial 501.
        assert_eq!(runner.progress_text(), "Testing the grammar...\n");
        runner.run_chunk(1);
        assert_eq!(
            runner.progress_text(),
            "Completed 501 test trials / 1000 \n"
        );
    }
}
