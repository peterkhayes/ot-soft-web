//! Option types exposed to JavaScript (one per algorithm family), plus the
//! helpers that turn option text (learning schedule, a priori rankings) into
//! parsed values.

use crate::apriori::{AprioriFileNames, AprioriRankings};
use crate::error::OtError;
use crate::learning::schedule::LearningSchedule;
use crate::tableau::Tableau;
use wasm_bindgen::prelude::*;

/// VB6 default of the initial-weight text boxes (`frmInitialRankings.txtMark/txtFaith`).
pub(crate) const DEFAULT_CUSTOM_INITIAL_WEIGHT: f64 = 100.0;

/// VB6 default of the "Constraints ranked a priori must differ by" text boxes.
pub(crate) const DEFAULT_APRIORI_GAP: f64 = 20.0;

/// Options for the Noisy Harmonic Grammar algorithm.
#[wasm_bindgen]
pub struct NhgOptions {
    pub cycles: usize,
    pub initial_plasticity: f64,
    pub final_plasticity: f64,
    pub test_trials: usize,
    pub noise_by_cell: bool,
    pub post_mult_noise: bool,
    pub noise_for_zero_cells: bool,
    pub late_noise: bool,
    pub exponential_nhg: bool,
    pub demi_gaussians: bool,
    pub negative_weights_ok: bool,
    pub resolve_ties_by_skipping: bool,
    /// Present data in exact proportions (shuffled-array selection instead of random sampling).
    pub exact_proportions: bool,
    /// Generate a history of weights at regular intervals during learning.
    pub generate_history: bool,
    /// Generate a full annotated history (input, generated, heard, deltas) on each mismatch.
    pub generate_full_history: bool,
    /// Print approximate tableaux after the matchup (VB6 `mnuIncludeTableaux`).
    pub include_tableaux: bool,
    /// Orientation of those tableaux (VB6 `optSwitchAll` / `optSwitchSomeAxes` / `optNeverSwitchAxes`).
    pub axis_mode: AxisMode,
    /// Sort the tableaux' candidates by harmony (VB6 `mnuSortCandidatesByHarmony`, default on).
    pub sort_candidates_by_harmony: bool,
    /// Custom learning schedule text. If empty, the default 4-stage geometric schedule is used.
    /// Format: header row + data rows with columns: Trials PlastMark PlastFaith NoiseMark NoiseFaith
    pub(crate) learning_schedule: String,
    /// Which of VB6's four initial-weight choices to use.
    pub initial_weights_mode: InitialRankings,
    /// Initial weight of markedness constraints (`SeparateMarkFaith` only).
    pub initial_weight_mark: f64,
    /// Initial weight of faithfulness constraints (`SeparateMarkFaith` only).
    pub initial_weight_faith: f64,
    /// Text of the initial-weights file for `Customized` / `PreviousRun`.
    pub(crate) initial_weights_text: String,
    /// A priori rankings file text. Empty string = no a priori rankings.
    pub(crate) apriori_text: String,
    /// VB6 `txtValueThatImplementsAPrioriRankings`: how far apart constraints ranked a priori
    /// must be (default 20).
    pub apriori_gap: f64,
    /// Name of the input file (with extension), quoted in a priori warnings.
    pub(crate) input_file_name: String,
}

impl Default for NhgOptions {
    fn default() -> Self {
        Self::new()
    }
}

#[wasm_bindgen]
impl NhgOptions {
    #[wasm_bindgen(constructor)]
    pub fn new() -> Self {
        Self {
            cycles: 5000,
            initial_plasticity: 2.0,
            final_plasticity: 0.002,
            test_trials: 2000,
            noise_by_cell: false,
            post_mult_noise: false,
            noise_for_zero_cells: false,
            late_noise: false,
            exponential_nhg: false,
            demi_gaussians: false,
            negative_weights_ok: false,
            resolve_ties_by_skipping: false,
            exact_proportions: false,
            generate_history: false,
            generate_full_history: false,
            include_tableaux: false,
            axis_mode: AxisMode::default(),
            sort_candidates_by_harmony: true,
            learning_schedule: String::new(),
            initial_weights_mode: InitialRankings::AllSame,
            initial_weight_mark: DEFAULT_CUSTOM_INITIAL_WEIGHT,
            initial_weight_faith: DEFAULT_CUSTOM_INITIAL_WEIGHT,
            initial_weights_text: String::new(),
            apriori_text: String::new(),
            apriori_gap: DEFAULT_APRIORI_GAP,
            input_file_name: String::new(),
        }
    }

    #[wasm_bindgen(getter)]
    pub fn apriori_text(&self) -> String {
        self.apriori_text.clone()
    }

    #[wasm_bindgen(setter)]
    pub fn set_apriori_text(&mut self, v: String) {
        self.apriori_text = v;
    }

    #[wasm_bindgen(getter)]
    pub fn input_file_name(&self) -> String {
        self.input_file_name.clone()
    }

    #[wasm_bindgen(setter)]
    pub fn set_input_file_name(&mut self, v: String) {
        self.input_file_name = v;
    }

    #[wasm_bindgen(getter)]
    pub fn learning_schedule(&self) -> String {
        self.learning_schedule.clone()
    }

    #[wasm_bindgen(setter)]
    pub fn set_learning_schedule(&mut self, v: String) {
        self.learning_schedule = v;
    }

    #[wasm_bindgen(getter)]
    pub fn initial_weights_text(&self) -> String {
        self.initial_weights_text.clone()
    }

    #[wasm_bindgen(setter)]
    pub fn set_initial_weights_text(&mut self, v: String) {
        self.initial_weights_text = v;
    }
}

/// VB6 initial-ranking menu choices (`Module1.bas:134` `InitialRankingChoice`), shared by GLA and
/// NHG. The choices mean the same; the files and defaults differ per algorithm (GLA reads
/// `ModelParameters.txt` with Mu/Sigma columns and starts at 100/0; NHG reads
/// `InitialRankings.txt`, one weight per line, and starts at 0).
#[wasm_bindgen]
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum InitialRankings {
    /// All constraints start equal: 100 (Stochastic OT) or 0 (MaxEnt).
    AllSame,
    /// Separate starting values for Markedness and Faithfulness constraints.
    MarkednessFaithfulness,
    /// Per-constraint values (and Gaussian-prior mu/sigma) from `ModelParameters.txt`.
    FullyCustomized,
    /// The previous run's final values (`MostRecentRankingValues.txt`).
    ValuesFromPreviousRun,
}

/// Options for the Gradual Learning Algorithm.
#[wasm_bindgen]
#[derive(Clone)]
pub struct GlaOptions {
    pub maxent_mode: bool,
    pub cycles: usize,
    pub initial_plasticity: f64,
    pub final_plasticity: f64,
    pub test_trials: usize,
    pub negative_weights_ok: bool,
    /// Gaussian prior for online MaxEnt (VB6 `mnuGaussianPrior`). Mu and sigma are read per
    /// constraint from `initial_rankings_text`; turning the prior on forces
    /// `InitialRankings::FullyCustomized` (`boersma.frm:1178`).
    pub gaussian_prior: bool,
    /// Which initial ranking values/weights to start from (VB6 `InitialRankingChoice`).
    pub initial_rankings: InitialRankings,
    /// Initial value for Markedness constraints (VB6 `gCustomRankMark`), used by
    /// `InitialRankings::MarkednessFaithfulness`.
    pub custom_rank_mark: f64,
    /// Initial value for Faithfulness constraints (VB6 `gCustomRankFaith`).
    pub custom_rank_faith: f64,
    /// Magri update rule: scale promotion plasticity by demoted/(promoted+1) (StochasticOT only)
    pub magri_update_rule: bool,
    /// Present data in exact proportions (shuffled-array selection instead of random sampling).
    pub exact_proportions: bool,
    /// Answer to the duplicate-violations prompt (`boersma.frm:1381`).
    pub duplicates: DuplicateHandling,
    /// Minimum gap enforced between a priori ranked constraints (initial values only; both modes).
    /// Default 20, matching VB6 txtValueThatImplementsAPrioriRankings default.
    pub apriori_gap: f64,
    /// Generate a history of ranking values at every mismatch during learning.
    pub generate_history: bool,
    /// Generate a full annotated history (trial, input, generated, heard, values) on each mismatch.
    pub generate_full_history: bool,
    /// Generate a history of candidate probabilities at every trial (MaxEnt mode only).
    pub generate_candidate_prob_history: bool,
    /// Print approximate tableaux after the matchup (VB6 `mnuIncludeTableaux`,
    /// `IncludeTableauxInGLAOutput`). Stochastic OT only: VB6 skips them for MaxEnt.
    pub include_tableaux: bool,
    /// Orientation of those tableaux (VB6 `optSwitchAll` / `optSwitchSomeAxes` / `optNeverSwitchAxes`).
    pub axis_mode: AxisMode,
    /// Sort the tableaux' candidates by harmony (VB6 `mnuSortCandidatesByHarmony`, default on).
    pub sort_candidates_by_harmony: bool,
    /// Custom learning schedule text. If empty, the default 4-stage geometric schedule is used.
    /// Format: header row + data rows with columns: Trials PlastMark PlastFaith NoiseMark NoiseFaith
    pub(crate) learning_schedule: String,
    /// A priori rankings file text (tab-delimited constraint × constraint matrix).
    /// Empty string = no a priori rankings.
    pub(crate) apriori_text: String,
    /// Name of the input file (with extension), quoted in a priori warnings.
    pub(crate) input_file_name: String,
    /// Contents of the initial-values file: `ModelParameters.txt` for FullyCustomized (and the
    /// Gaussian prior), `MostRecentRankingValues.txt` for ValuesFromPreviousRun. Empty = no file.
    pub(crate) initial_rankings_text: String,
}

impl Default for GlaOptions {
    fn default() -> Self {
        Self::new()
    }
}

#[wasm_bindgen]
impl GlaOptions {
    #[wasm_bindgen(constructor)]
    pub fn new() -> Self {
        Self {
            maxent_mode: false,
            cycles: 1_000_000,
            initial_plasticity: 2.0,
            final_plasticity: 0.001,
            test_trials: 10000,
            negative_weights_ok: false,
            gaussian_prior: false,
            initial_rankings: InitialRankings::AllSame,
            custom_rank_mark: 100.0,
            custom_rank_faith: 100.0,
            magri_update_rule: false,
            exact_proportions: false,
            duplicates: DuplicateHandling::Ignore,
            apriori_gap: DEFAULT_APRIORI_GAP,
            generate_history: false,
            generate_full_history: false,
            generate_candidate_prob_history: false,
            include_tableaux: false,
            axis_mode: AxisMode::default(),
            sort_candidates_by_harmony: true,
            learning_schedule: String::new(),
            apriori_text: String::new(),
            input_file_name: String::new(),
            initial_rankings_text: String::new(),
        }
    }

    #[wasm_bindgen(getter)]
    pub fn learning_schedule(&self) -> String {
        self.learning_schedule.clone()
    }

    #[wasm_bindgen(setter)]
    pub fn set_learning_schedule(&mut self, v: String) {
        self.learning_schedule = v;
    }

    #[wasm_bindgen(getter)]
    pub fn apriori_text(&self) -> String {
        self.apriori_text.clone()
    }

    #[wasm_bindgen(setter)]
    pub fn set_apriori_text(&mut self, v: String) {
        self.apriori_text = v;
    }

    #[wasm_bindgen(getter)]
    pub fn input_file_name(&self) -> String {
        self.input_file_name.clone()
    }

    #[wasm_bindgen(setter)]
    pub fn set_input_file_name(&mut self, v: String) {
        self.input_file_name = v;
    }

    #[wasm_bindgen(getter)]
    pub fn initial_rankings_text(&self) -> String {
        self.initial_rankings_text.clone()
    }

    #[wasm_bindgen(setter)]
    pub fn set_initial_rankings_text(&mut self, v: String) {
        self.initial_rankings_text = v;
    }
}

/// `Select Case Val(txtDecimalPlaces)`: the setting a text box's contents mean. Blank or
/// non-numeric text is `Val` 0; a value that is not a whole number matches no `Case`, so it
/// selects the `Case Else` (`Str`) formatting, which is any value outside 0..=10.
fn decimal_places_from_text(text: &str) -> i32 {
    let value = crate::vb6::num::val(text);
    if value.fract() == 0.0 && value.abs() <= f64::from(i32::MAX) {
        value as i32
    } else {
        FULL_PRECISION_DECIMAL_PLACES
    }
}

/// A `decimal_places` value outside 0..=10, which selects `Str` formatting.
const FULL_PRECISION_DECIMAL_PLACES: i32 = -1;

/// Options for the Maximum Entropy algorithm.
#[wasm_bindgen]
pub struct MaxEntOptions {
    /// Number of GIS iterations. VB6 takes the form's initial value from the ini setting
    /// `gNumberOfDataPresentations`, shared with the GLA/NHG cycle counts (0 if unset); we
    /// default to 5, the design-time value of `txtPrecision`, so a fresh run learns something.
    pub iterations: usize,
    pub weight_min: f64,
    pub weight_max: f64,
    /// Gaussian prior regularization (L2, mu=0)
    pub use_prior: bool,
    pub sigma_squared: f64,
    /// Generate a history of weights at every GIS iteration (VB6 default: on).
    pub generate_history: bool,
    /// Generate a history of output probabilities at every GIS iteration (VB6 default: on).
    pub generate_output_prob_history: bool,
    /// Sort constraints by weight (descending) in output. VB6 default: false.
    pub sort_by_weight: bool,
    /// `txtDecimalPlaces`: decimals in the report (VB6 `NDecimalPlaces`). 0..=10 use fixed
    /// notation; any other value (VB6 `Case Else`) prints full-precision `Str()` numbers.
    pub decimal_places: i32,
}

impl Default for MaxEntOptions {
    fn default() -> Self {
        Self::new()
    }
}

#[wasm_bindgen]
impl MaxEntOptions {
    #[wasm_bindgen(constructor)]
    pub fn new() -> Self {
        Self {
            iterations: 5, // VB6 default: txtPrecision = "5"
            weight_min: 0.0,
            weight_max: 50.0,
            use_prior: false,
            sigma_squared: 1.0,
            generate_history: true, // VB6 Form_Load checks both history menu items
            generate_output_prob_history: true,
            sort_by_weight: false,
            decimal_places: 3,
        }
    }

    /// Set `decimal_places` from the text box contents (VB6 `Val` semantics; blank is 0).
    #[wasm_bindgen(setter)]
    pub fn set_decimal_places_text(&mut self, text: String) {
        self.decimal_places = decimal_places_from_text(&text);
    }
}

/// What to do about candidates of one input that have identical violations
/// (VB6 `HuntForDuplicateViolations` asks Yes / No).
#[wasm_bindgen]
#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum DuplicateHandling {
    /// No: proceed without merging ("User elected to ignore this.").
    #[default]
    Ignore,
    /// Yes: `AmalgamateCandidates` merges the duplicates into one virtual candidate.
    Merge,
}

/// Options controlling factorial typology output.
#[wasm_bindgen]
pub struct FtOptions {
    /// `mnuIncludeRankingInFTResults`: the complete listing of patterns and grammars.
    pub include_full_listing: bool,
    /// `mnuIncludeTableaux`: tableaux for each pattern inside the complete listing.
    pub include_tableaux: bool,
    /// Answer to the duplicate-violations prompt.
    pub duplicates: DuplicateHandling,
    /// `chkArguerOn`: FRed for each pattern (printed only with `include_tableaux`, as in VB6).
    pub include_fred: bool,
    /// `chkMostInformativeBasis`.
    pub use_mib: bool,
    /// `chkDetailedArguments`.
    pub show_details: bool,
    /// `chkMiniTableaux`.
    pub include_mini_tableaux: bool,
    /// Tableau orientation (`optSwitchAll` etc.), used for the tableaux.
    pub axis_mode: AxisMode,
    /// `mnuSortCandidatesByHarmony`, used for the tableaux.
    pub sort_candidates_by_harmony: bool,
}

impl Default for FtOptions {
    fn default() -> Self {
        Self::new()
    }
}

#[wasm_bindgen]
impl FtOptions {
    #[wasm_bindgen(constructor)]
    pub fn new() -> Self {
        let fred = FredOptions::new();
        Self {
            include_full_listing: false,
            include_tableaux: false, // Main.frm: mnuIncludeTableaux has no Checked property
            duplicates: DuplicateHandling::Ignore,
            include_fred: fred.include_fred,
            use_mib: fred.use_mib,
            show_details: fred.show_details,
            include_mini_tableaux: fred.include_mini_tableaux,
            axis_mode: AxisMode::default(),
            sort_candidates_by_harmony: true,
        }
    }
}

/// Options of the classical reports: the FRed (ranking argumentation) section, diagnostics and
/// tableau layout.
/// Used by RCD, BCD, and LFCD format functions.
#[wasm_bindgen]
pub struct FredOptions {
    pub include_fred: bool,
    pub use_mib: bool,
    pub show_details: bool,
    pub include_mini_tableaux: bool,
    pub diagnostics: bool,
    /// Tableau axis layout (VB6 "switch axes" options).
    pub axis_mode: AxisMode,
    /// VB6 `mnuSortCandidatesByHarmony`.
    pub sort_candidates_by_harmony: bool,
}

/// How VB6 `PrintTableaux` lays tableaux out, from the main form's menus.
#[derive(Clone, Copy, Debug)]
pub struct TableauLayout {
    pub axis_mode: AxisMode,
    pub sort_candidates_by_harmony: bool,
}

impl Default for TableauLayout {
    fn default() -> Self {
        FredOptions::new().layout()
    }
}

impl FredOptions {
    pub(crate) fn layout(&self) -> TableauLayout {
        TableauLayout {
            axis_mode: self.axis_mode,
            sort_candidates_by_harmony: self.sort_candidates_by_harmony,
        }
    }
}

impl Default for FredOptions {
    fn default() -> Self {
        Self::new()
    }
}

#[wasm_bindgen]
impl FredOptions {
    #[wasm_bindgen(constructor)]
    pub fn new() -> Self {
        Self {
            include_fred: true,
            use_mib: false,
            show_details: false, // Default off for shorter output; VB6 defaulted to on
            include_mini_tableaux: true,
            diagnostics: false,
            axis_mode: AxisMode::default(),
            sort_candidates_by_harmony: true,
        }
    }
}

/// Controls tableau axis orientation in HTML output.
///
/// Mirrors VB6's "Options for crowded tableaux" radio buttons.
#[wasm_bindgen]
#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum AxisMode {
    /// Constraints on vertical axis, candidates horizontal (VB6 default).
    #[default]
    SwitchAll,
    /// Auto-switch per form when constraint labels are too wide.
    SwitchWhereNeeded,
    /// Traditional layout: constraints as columns, candidates as rows.
    NeverSwitch,
}

pub(crate) fn build_nhg_schedule(opts: &NhgOptions) -> Result<LearningSchedule, OtError> {
    if opts.learning_schedule.trim().is_empty() {
        Ok(LearningSchedule::default_4stage(
            opts.cycles,
            opts.initial_plasticity,
            opts.final_plasticity,
        ))
    } else {
        LearningSchedule::parse_nhg(&opts.learning_schedule)
    }
}

/// Which constraint names an a priori rankings file's headers and row labels are checked against.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum AprioriLabels {
    /// Abbreviations: what every VB6 caller passes except LFCD.
    Abbreviations,
    /// Full names: LFCD, because `Main.frm:5298` hands it `mAbbrev(), mConstraintName()` for its
    /// `ConstraintName(), Abbrev()` parameters, so its a priori check sees full names as "Abbrev".
    FullNames,
}

/// Parse an a priori rankings file against the tableau's constraints (see
/// [`crate::apriori::parse_apriori`]). Blank text means no a priori rankings.
pub(crate) fn parse_apriori_text(
    tableau: &Tableau,
    apriori_text: &str,
    labels: AprioriLabels,
    files: &AprioriFileNames,
) -> Result<AprioriRankings, OtError> {
    let names: Vec<String> = tableau
        .constraints
        .iter()
        .map(|c| match labels {
            AprioriLabels::Abbreviations => c.abbrev(),
            AprioriLabels::FullNames => c.full_name(),
        })
        .collect();
    crate::apriori::parse_apriori(apriori_text, &names, files)
}

pub(crate) fn parse_gla_apriori(
    tableau: &Tableau,
    opts: &GlaOptions,
) -> Result<AprioriRankings, OtError> {
    parse_apriori_text(
        tableau,
        &opts.apriori_text(),
        AprioriLabels::Abbreviations,
        &AprioriFileNames::for_input(&opts.input_file_name),
    )
}

/// An NHG run's a priori rankings (empty table when none, or when VB6 gave up on the file).
pub(crate) fn parse_nhg_apriori(
    tableau: &Tableau,
    opts: &NhgOptions,
) -> Result<AprioriRankings, OtError> {
    parse_apriori_text(
        tableau,
        &opts.apriori_text(),
        AprioriLabels::Abbreviations,
        &AprioriFileNames::for_input(&opts.input_file_name),
    )
}

pub(crate) fn build_gla_schedule(opts: &GlaOptions) -> Result<LearningSchedule, OtError> {
    if opts.learning_schedule.trim().is_empty() {
        Ok(LearningSchedule::default_4stage(
            opts.cycles,
            opts.initial_plasticity,
            opts.final_plasticity,
        ))
    } else {
        LearningSchedule::parse(&opts.learning_schedule)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn decimal_places_text_follows_val() {
        let places = |text: &str| {
            let mut opts = MaxEntOptions::new();
            opts.set_decimal_places_text(text.to_string());
            opts.decimal_places
        };
        assert_eq!(places("4"), 4);
        assert_eq!(places(" 10 "), 10);
        assert_eq!(places(""), 0, "blank is Val 0");
        assert_eq!(places("abc"), 0);
        assert_eq!(places("2.5"), FULL_PRECISION_DECIMAL_PLACES);
        assert!(!(0..=10).contains(&places("11")));
        assert!(!(0..=10).contains(&places("-1")));
    }
}
