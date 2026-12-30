//! OT-Soft: Optimality Theory constraint ranking
//!
//! This library implements parsing of OT tableaux and constraint ranking
//! algorithms: Recursive Constraint Demotion (RCD), Biased Constraint
//! Demotion (BCD), Low Faithfulness Constraint Demotion (LFCD),
//! Maximum Entropy, Noisy Harmonic Grammar (NHG), and the Gradual
//! Learning Algorithm (GLA) in Stochastic OT and online MaxEnt modes.
//!
//! ## Modules
//!
//! - `lib` (this file): wasm-bindgen exports only; each delegates to the modules below
//! - `options`: option types exposed to JavaScript, plus option-text helpers
//! - `tableau`, `winners`, `apriori`: core model
//! - `classical`, `rcd`, `bcd`, `lfcd`, `fred`: classical OT algorithms (shared result type in `classical`)
//! - `maxent`, `nhg`, `gla`, `factorial_typology`: other algorithms
//! - `learning`: schedules, exemplars, likelihood, RNG, runner trait shared by the learners
//! - `output`: all report formatting (text/HTML/DOT), mirroring VB6 print modules
//! - `vb6`: VB6-emulation helpers (number parsing/formatting, exchange sort)
//! - `log`: stateful logger behind `ot_log!`

use wasm_bindgen::prelude::*;

pub use error::OtError;
pub use log::{clear_log, get_log};
pub use panic::{debug_panic, last_panic_message};

/// Version string matching the original VB6 application.
pub(crate) const VERSION_STRING: &str = "OTSoft 2.7, release date 2/1/2026";

mod apriori;
mod bcd;
mod classical;
mod error;
mod factorial_typology;
mod fred;
mod gla;
pub mod learning;
mod lfcd;
mod log;
mod maxent;
mod nhg;
mod options;
mod output;
mod panic;
mod rcd;
mod tableau;
pub mod vb6;
mod winners;

// Re-export public types
pub use apriori::{AprioriFileNames, AprioriRankings};
pub use classical::RCDResult;
pub use factorial_typology::FactorialTypologyResult;
pub use fred::FRedResult;
pub use gla::{GlaResult, GlaRunner};
pub use maxent::MaxEntResult;
pub use nhg::NhgResult;
use options::{build_nhg_schedule, parse_apriori_text, AprioriLabels};
pub use options::{
    AxisMode, DuplicateHandling, FredOptions, FtOptions, GlaOptions, InitialRankings,
    MaxEntOptions, NhgOptions,
};
pub use tableau::{is_faithfulness_name, Candidate, Constraint, InputForm, Tableau};

/// Initialize the module
#[wasm_bindgen(start)]
pub fn init() {
    // Logs panics to the console and remembers the message for `last_panic_message()`.
    panic::install_panic_hook();
}

/// Result of [`decode_input_bytes`]: the text plus the encoding the file was stored in.
#[wasm_bindgen]
pub struct DecodedInput {
    text: String,
    encoding: vb6::text::InputEncoding,
}

#[wasm_bindgen]
impl DecodedInput {
    /// The decoded text. Pass it to `parse_tableau` and the `run_*` functions.
    #[wasm_bindgen(getter)]
    pub fn text(&self) -> String {
        self.text.clone()
    }

    /// `"windows-1252"`, `"utf-8"` or `"utf-8-bom"`. Pass it back to `encode_output`.
    #[wasm_bindgen(getter)]
    pub fn encoding(&self) -> String {
        self.encoding.as_str().to_string()
    }
}

/// Decode the bytes of an uploaded input file: UTF-8 (BOM stripped) if valid, else
/// Windows-1252 as VB6 read it.
#[wasm_bindgen]
pub fn decode_input_bytes(bytes: &[u8]) -> DecodedInput {
    let decoded = vb6::text::decode_input(bytes);
    DecodedInput {
        text: decoded.text,
        encoding: decoded.encoding,
    }
}

/// Encode text for download in the given input encoding (a `DecodedInput.encoding` value;
/// `"utf-8"` for text with no source file). `html`: the text is Rust-generated HTML whose
/// charset `<meta>` must follow the encoding. Fails if a character has no byte in the encoding.
#[wasm_bindgen]
pub fn encode_output(text: &str, encoding: &str, html: bool) -> Result<Vec<u8>, OtError> {
    let encoding = encoding.parse()?;
    if html {
        vb6::text::encode_html_output(text, encoding)
    } else {
        vb6::text::encode_output(text, encoding)
    }
}

/// Parse a tableau file and return the Tableau object for JavaScript to use
#[wasm_bindgen]
pub fn parse_tableau(text: &str) -> Result<Tableau, OtError> {
    Tableau::parse(text)
}

/// Run RCD on a parsed tableau.
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
#[wasm_bindgen]
pub fn run_rcd(text: &str, filename: &str, apriori_text: &str) -> Result<RCDResult, OtError> {
    let tableau = Tableau::parse(text)?;
    let rankings = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::Abbreviations,
        &AprioriFileNames::for_input(filename),
    )?;
    let result = if rankings.table.is_empty() {
        tableau.run_rcd()
    } else {
        tableau.run_rcd_with_apriori(&rankings.table)
    };
    Ok(result
        .with_apriori_warnings(rankings.warnings)
        .with_multiple_winners_caution(&tableau))
}

/// Format RCD results as text for download.
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
#[wasm_bindgen]
pub fn format_rcd_output(
    text: &str,
    filename: &str,
    apriori_text: &str,
    fred_opts: &FredOptions,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let apriori = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::Abbreviations,
        &AprioriFileNames::for_input(filename),
    )?
    .table;
    let mut result = if apriori.is_empty() {
        tableau.run_rcd()
    } else {
        tableau.run_rcd_with_apriori(&apriori)
    };
    result.apply_fred_options(&tableau, &apriori, fred_opts);
    result.check_diagnostics(&tableau, fred_opts.diagnostics)?;
    Ok(result.format_output_with_options(
        &tableau,
        filename,
        &output::ClassicalReportOptions {
            algorithm_name: "Recursive Constraint Demotion",
            apriori: &apriori,
            diagnostics: fred_opts.diagnostics,
        },
        true,
    ))
}

/// Run FRed (Fusional Reduction Algorithm) on a tableau.
///
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
/// `use_mib`: if true, use Most Informative Basis; if false (default), use Skeletal Basis.
#[wasm_bindgen]
pub fn run_fred(text: &str, apriori_text: &str, use_mib: bool) -> Result<FRedResult, OtError> {
    let tableau = Tableau::parse(text)?;
    let apriori = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::Abbreviations,
        &AprioriFileNames::default(),
    )?
    .table;
    if apriori.is_empty() {
        Ok(tableau.run_fred(use_mib))
    } else {
        Ok(tableau.run_fred_with_apriori(use_mib, &apriori))
    }
}

/// Run BCD on a parsed tableau
#[wasm_bindgen]
pub fn run_bcd(text: &str, specific: bool) -> Result<RCDResult, OtError> {
    let tableau = Tableau::parse(text)?;
    Ok(tableau
        .run_bcd(specific)
        .with_multiple_winners_caution(&tableau))
}

/// Run Maximum Entropy on a tableau
#[wasm_bindgen]
pub fn run_maxent(text: &str, opts: &MaxEntOptions) -> Result<MaxEntResult, OtError> {
    let tableau = Tableau::parse(text)?;
    tableau.validate_maxent_options(opts)?;
    tableau.run_maxent(opts)
}

/// Format MaxEnt results as text for download
#[wasm_bindgen]
pub fn format_maxent_output(
    text: &str,
    filename: &str,
    opts: &MaxEntOptions,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    tableau.validate_maxent_options(opts)?;
    let result = tableau.run_maxent(opts)?;
    Ok(result.format_output(&tableau, filename, opts.sort_by_weight))
}

/// Run Noisy Harmonic Grammar on a tableau
#[wasm_bindgen]
pub fn run_nhg(text: &str, opts: &NhgOptions) -> Result<NhgResult, OtError> {
    let tableau = Tableau::parse(text)?;
    let sched = build_nhg_schedule(opts)?;
    tableau.run_nhg_with_schedule(&sched, opts)
}

/// Format NHG results as text for download
#[wasm_bindgen]
pub fn format_nhg_output(text: &str, filename: &str, opts: &NhgOptions) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let sched = build_nhg_schedule(opts)?;
    let result = tableau.run_nhg_with_schedule(&sched, opts)?;
    Ok(result.format_output(&tableau, filename))
}

/// Format RCD results as an HTML document for download.
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
#[wasm_bindgen]
pub fn format_rcd_html_output(
    text: &str,
    filename: &str,
    apriori_text: &str,
    fred_opts: &FredOptions,
    axis_mode: AxisMode,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let apriori = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::Abbreviations,
        &AprioriFileNames::for_input(filename),
    )?
    .table;
    let mut result = if apriori.is_empty() {
        tableau.run_rcd()
    } else {
        tableau.run_rcd_with_apriori(&apriori)
    };
    result.apply_fred_options(&tableau, &apriori, fred_opts);
    result.check_diagnostics(&tableau, fred_opts.diagnostics)?;
    Ok(result.format_html_output_full(
        &tableau,
        filename,
        &output::ClassicalReportOptions {
            algorithm_name: "Recursive Constraint Demotion",
            apriori: &apriori,
            diagnostics: fred_opts.diagnostics,
        },
        axis_mode,
    ))
}

/// Format BCD results as an HTML document for download.
#[wasm_bindgen]
pub fn format_bcd_html_output(
    text: &str,
    filename: &str,
    specific: bool,
    fred_opts: &FredOptions,
    axis_mode: AxisMode,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let mut result = tableau.run_bcd(specific);
    result.apply_fred_options(&tableau, &[], fred_opts);
    result.check_diagnostics(&tableau, fred_opts.diagnostics)?;
    Ok(result.format_html_output_with_options(
        &tableau,
        filename,
        "Biased Constraint Demotion",
        axis_mode,
        fred_opts.diagnostics,
    ))
}

/// Format LFCD results as an HTML document for download.
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
#[wasm_bindgen]
pub fn format_lfcd_html_output(
    text: &str,
    filename: &str,
    apriori_text: &str,
    fred_opts: &FredOptions,
    axis_mode: AxisMode,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let apriori = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::FullNames,
        &AprioriFileNames::for_input(filename),
    )?
    .table;
    let mut result = if apriori.is_empty() {
        tableau.run_lfcd()
    } else {
        tableau.run_lfcd_with_apriori(&apriori)
    };
    result.apply_fred_options(&tableau, &apriori, fred_opts);
    result.check_diagnostics(&tableau, fred_opts.diagnostics)?;
    Ok(result.format_html_output_full(
        &tableau,
        filename,
        &output::ClassicalReportOptions {
            algorithm_name: "Low Faithfulness Constraint Demotion",
            apriori: &apriori,
            diagnostics: fred_opts.diagnostics,
        },
        axis_mode,
    ))
}

/// Format BCD results as text for download.
#[wasm_bindgen]
pub fn format_bcd_output(
    text: &str,
    filename: &str,
    specific: bool,
    fred_opts: &FredOptions,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let mut result = tableau.run_bcd(specific);
    result.apply_fred_options(&tableau, &[], fred_opts);
    result.check_diagnostics(&tableau, fred_opts.diagnostics)?;
    Ok(result.format_output_with_algorithm(
        &tableau,
        filename,
        "Biased Constraint Demotion",
        fred_opts.diagnostics,
    ))
}

/// Format the stringency-relations report VB6 writes as
/// `StringencyRelationsAmongContraintsFor<file>.txt` on every RCD/BCD/LFCD run.
#[wasm_bindgen]
pub fn format_stringency_relations_output(text: &str) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    Ok(output::classical_notes::format_stringency_relations(
        &tableau,
    ))
}

/// Run Low Faithfulness Constraint Demotion on a parsed tableau.
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
#[wasm_bindgen]
pub fn run_lfcd(text: &str, filename: &str, apriori_text: &str) -> Result<RCDResult, OtError> {
    let tableau = Tableau::parse(text)?;
    let rankings = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::FullNames,
        &AprioriFileNames::for_input(filename),
    )?;
    let result = if rankings.table.is_empty() {
        tableau.run_lfcd()
    } else {
        tableau.run_lfcd_with_apriori(&rankings.table)
    };
    Ok(result
        .with_apriori_warnings(rankings.warnings)
        .with_multiple_winners_caution(&tableau))
}

/// Format LFCD results as text for download.
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
#[wasm_bindgen]
pub fn format_lfcd_output(
    text: &str,
    filename: &str,
    apriori_text: &str,
    fred_opts: &FredOptions,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let apriori = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::FullNames,
        &AprioriFileNames::for_input(filename),
    )?
    .table;
    let mut result = if apriori.is_empty() {
        tableau.run_lfcd()
    } else {
        tableau.run_lfcd_with_apriori(&apriori)
    };
    result.apply_fred_options(&tableau, &apriori, fred_opts);
    result.check_diagnostics(&tableau, fred_opts.diagnostics)?;
    Ok(result.format_output_with_options(
        &tableau,
        filename,
        &output::ClassicalReportOptions {
            algorithm_name: "Low Faithfulness Constraint Demotion",
            apriori: &apriori,
            diagnostics: fred_opts.diagnostics,
        },
        true,
    ))
}

/// Format a sorted copy of the input file based on an RCD/BCD/LFCD result.
///
/// Reorders constraints by ranking stratum and sorts candidates by harmony.
/// `algorithm`: one of "rcd", "bcd", "bcd-specific", "lfcd".
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
/// `sort_candidates`: VB6 `mnuSortCandidatesByHarmony`.
/// `fred_opts`: the FRed choices; with FRed and mini-tableaux on, VB6 leaves the last mini-tableau
/// in the file (see `output::sorted_input`).
#[wasm_bindgen]
pub fn format_sorted_input_file(
    text: &str,
    apriori_text: &str,
    algorithm: &str,
    sort_candidates: bool,
    fred_opts: &FredOptions,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let apriori = parse_apriori_text(
        &tableau,
        apriori_text,
        if algorithm == "lfcd" {
            AprioriLabels::FullNames
        } else {
            AprioriLabels::Abbreviations
        },
        &AprioriFileNames::default(),
    )?
    .table;
    let mut result = match algorithm {
        "rcd" => {
            if apriori.is_empty() {
                tableau.run_rcd()
            } else {
                tableau.run_rcd_with_apriori(&apriori)
            }
        }
        "lfcd" => {
            if apriori.is_empty() {
                tableau.run_lfcd()
            } else {
                tableau.run_lfcd_with_apriori(&apriori)
            }
        }
        "bcd" => tableau.run_bcd(false),
        "bcd-specific" => tableau.run_bcd(true),
        _ => {
            return Err(OtError::invalid_argument(format!(
                "Unknown algorithm: {algorithm}"
            )))
        }
    };
    let fred_apriori: &[Vec<bool>] = if algorithm == "rcd" || algorithm == "lfcd" {
        &apriori
    } else {
        &[]
    };
    result.apply_fred_options(&tableau, fred_apriori, fred_opts);
    let options = output::sorted_input::SortedInputOptions {
        sort_candidates,
        frequencies: output::sorted_input::FrequencyPlacement::Vb6Literal,
        mini_tableaux_overwrite: true,
    };
    Ok(output::sorted_input::format_sorted_input(
        &tableau, &result, options,
    ))
}

/// Tableau text with constraints sorted by RCD stratum and candidates sorted by harmony, for
/// re-parsing into a display tableau. Unlike the Sorted.txt file this keeps each frequency with
/// its candidate (VB6 leaves them in place), so the winner is unchanged.
#[wasm_bindgen]
pub fn format_sorted_tableau_for_display(text: &str) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let result = tableau.run_rcd();
    let options = output::sorted_input::SortedInputOptions {
        sort_candidates: true,
        frequencies: output::sorted_input::FrequencyPlacement::FollowCandidate,
        mini_tableaux_overwrite: false,
    };
    Ok(output::sorted_input::format_sorted_input(
        &tableau, &result, options,
    ))
}

/// Run the Gradual Learning Algorithm (GLA) on a tableau.
#[wasm_bindgen]
pub fn run_gla(text: &str, opts: &GlaOptions) -> Result<GlaResult, OtError> {
    let gla::GlaInputs {
        tableau,
        schedule,
        apriori,
    } = gla::GlaInputs::prepare(text, opts)?;
    tableau.run_gla_with_schedule(&schedule, &apriori, opts)
}

/// Format GLA results as text for download.
#[wasm_bindgen]
pub fn format_gla_output(text: &str, filename: &str, opts: &GlaOptions) -> Result<String, OtError> {
    let gla::GlaInputs {
        tableau,
        schedule,
        apriori,
    } = gla::GlaInputs::prepare(text, opts)?;
    let result = tableau.run_gla_with_schedule(&schedule, &apriori, opts)?;
    Ok(result.format_output(&tableau, filename))
}

/// Run GLA `run_count` times and return the collated results as `CollateRuns.txt` content.
///
/// Reproduces VB6 `boersma.frm:MultipleRuns`. The output is a tab-delimited text file with
/// two record types per run:
///   - **G records**: grammar state — `G\t{run}\t{constraint}\t{ranking_value}`
///   - **O records**: output predictions — `O\t{run}\t{form_idx}\t{input}\t{rival_idx}\t{rival}\t{freq}\t{pct_gen}`
///
/// `run_count` is typically 10, 100, or 1000.
#[wasm_bindgen]
pub fn format_gla_multiple_runs_output(
    text: &str,
    run_count: u32,
    opts: &GlaOptions,
) -> Result<String, OtError> {
    let gla::GlaInputs {
        tableau,
        schedule,
        apriori,
    } = gla::GlaInputs::prepare(text, opts)?;
    tableau.format_collate_runs_output(run_count as usize, &schedule, &apriori, opts)
}

/// Validate a learning schedule text and return a formatted description, or an error message.
///
/// Useful for the web UI to give feedback before running the full algorithm.
#[wasm_bindgen]
pub fn validate_learning_schedule(text: &str) -> Result<String, OtError> {
    let sched = learning::schedule::LearningSchedule::parse(text)?;
    Ok(format!(
        "Valid: {} stage(s), {} total cycles",
        sched.stages.len(),
        sched.total_cycles()
    ))
}

/// Run factorial typology on a tableau.
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
#[wasm_bindgen]
pub fn run_factorial_typology(
    text: &str,
    filename: &str,
    apriori_text: &str,
    opts: &FtOptions,
) -> Result<FactorialTypologyResult, OtError> {
    let tableau = Tableau::parse(text)?;
    let rankings = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::Abbreviations,
        &AprioriFileNames::for_input(filename),
    )?;
    Ok(tableau
        .run_factorial_typology_with(&rankings.table, opts.duplicates)
        .1
        .with_apriori_warnings(rankings.warnings))
}

/// Format factorial typology results as text for download.
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
#[wasm_bindgen]
pub fn format_factorial_typology_output(
    text: &str,
    filename: &str,
    apriori_text: &str,
    opts: &FtOptions,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let apriori = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::Abbreviations,
        &AprioriFileNames::for_input(filename),
    )?
    .table;
    let (_, result) = tableau.run_factorial_typology_with(&apriori, opts.duplicates);
    Ok(result.format_report(&tableau, filename, &apriori, opts))
}

/// Format factorial typology results as a tab-delimited FTSum file.
///
/// Returns a tab-delimited string: header row with `/input1/\t/input2/...`,
/// then one row per derivable output pattern.
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
#[wasm_bindgen]
pub fn format_ft_sum(text: &str, apriori_text: &str, opts: &FtOptions) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let apriori = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::Abbreviations,
        &AprioriFileNames::default(),
    )?
    .table;
    let (tableau, result) = tableau.run_factorial_typology_with(&apriori, opts.duplicates);
    Ok(result.format_ftsum(&tableau))
}

/// Format factorial typology results as the tab-delimited TOrder file
/// (single winners, t-order implications, non-implicators).
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
#[wasm_bindgen]
pub fn format_torder_file(
    text: &str,
    apriori_text: &str,
    opts: &FtOptions,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let apriori = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::Abbreviations,
        &AprioriFileNames::default(),
    )?
    .table;
    let (tableau, result) = tableau.run_factorial_typology_with(&apriori, opts.duplicates);
    Ok(result.format_torder_file(&tableau))
}

/// Format factorial typology results as a tab-delimited CompactSum file.
///
/// Collates patterns by distinct surface output sets (ignoring input assignment).
/// Deduplicates rows with identical compact representations.
/// Each row: `count\tout1\tout2\t...`.
/// `apriori_text`: contents of an a priori rankings file, or empty string for none.
#[wasm_bindgen]
pub fn format_compact_sum_output(
    text: &str,
    apriori_text: &str,
    opts: &FtOptions,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let apriori = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::Abbreviations,
        &AprioriFileNames::default(),
    )?
    .table;
    let (tableau, result) = tableau.run_factorial_typology_with(&apriori, opts.duplicates);
    Ok(result.format_compact_sum(&tableau))
}

/// Generate the pairwise ranking probability table for GLA (Stochastic OT).
///
/// `text`: tableau file contents (used to obtain constraint names).
/// `ranking_values`: final ranking values from GLA, one per constraint in tableau order.
///
/// Returns a formatted text table showing P(Ci >> Cj) for all constraint pairs.
#[wasm_bindgen]
pub fn gla_pairwise_probabilities(text: &str, ranking_values: Vec<f64>) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    if tableau.constraints.len() != ranking_values.len() {
        return Err(OtError::invalid_argument(format!(
            "ranking_values length {} != constraint count {}",
            ranking_values.len(),
            tableau.constraints.len()
        )));
    }
    // Build a minimal GlaResult just for formatting the pairwise table
    let result = GlaResult::for_pairwise_table(ranking_values);
    Ok(result.format_pairwise_probabilities(&tableau, 5))
}

/// Structured pairwise ranking probability data for GLA (Stochastic OT).
///
/// Returns a JSON string with `{ headers: string[], matrix: string[][] }`.
/// `headers` are constraint abbreviations sorted by ranking value (descending).
/// `matrix[i][j]` is P(headers[i] >> headers[j+1]) for the upper triangle, empty for the lower.
#[wasm_bindgen]
pub fn gla_pairwise_probabilities_json(
    text: &str,
    ranking_values: Vec<f64>,
) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    if tableau.constraints.len() != ranking_values.len() {
        return Err(OtError::invalid_argument(format!(
            "ranking_values length {} != constraint count {}",
            ranking_values.len(),
            tableau.constraints.len()
        )));
    }
    let result = GlaResult::for_pairwise_table(ranking_values);
    Ok(result.pairwise_probabilities_json(&tableau))
}

/// Generate a GraphViz DOT string for a GLA (Stochastic OT) Hasse diagram.
///
/// `text`: tableau file contents (used to obtain constraint abbreviations).
/// `ranking_values`: final ranking values from GLA, one per constraint in tableau order.
///
/// Returns a DOT-language string. Edges are labeled with pairwise ranking
/// probabilities; edges with P < 0.95 are drawn dotted.
#[wasm_bindgen]
pub fn gla_hasse_dot(text: &str, ranking_values: Vec<f64>) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let abbrev_strings: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
    if abbrev_strings.len() != ranking_values.len() {
        return Err(OtError::invalid_argument(format!(
            "ranking_values length {} != constraint count {}",
            ranking_values.len(),
            abbrev_strings.len()
        )));
    }
    let abbrevs: Vec<&str> = abbrev_strings.iter().map(|s| s.as_str()).collect();
    Ok(output::hasse::gla_hasse_dot(&ranking_values, &abbrevs))
}

/// Starting contents of VB6's `ModelParameters.txt` for the GLA (initial values, plus blank
/// Mu and Sigma columns for MaxEnt), as `MakeFileForFullyCustomizedModelParameters` writes it.
#[wasm_bindgen]
pub fn gla_model_parameters_template(text: &str, maxent_mode: bool) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
    Ok(learning::initial_rankings::model_parameters_template(
        &abbrevs,
        maxent_mode,
    ))
}

/// Generate a GraphViz DOT string for a FRed Hasse diagram.
///
/// Returns a DOT-language string suitable for rendering with GraphViz.
/// Solid edges represent certain rankings (single W in ERC);
/// dotted edges labeled "or" represent disjunctive rankings (multiple W's).
#[wasm_bindgen]
pub fn fred_hasse_dot(text: &str, apriori_text: &str, use_mib: bool) -> Result<String, OtError> {
    let tableau = Tableau::parse(text)?;
    let apriori = parse_apriori_text(
        &tableau,
        apriori_text,
        AprioriLabels::Abbreviations,
        &AprioriFileNames::default(),
    )?
    .table;
    let fred_result = if apriori.is_empty() {
        tableau.run_fred(use_mib)
    } else {
        tableau.run_fred_with_apriori(use_mib, &apriori)
    };
    let valhalla: Vec<&str> = fred_result.valhalla.iter().map(|s| s.as_str()).collect();
    let abbrevs: Vec<&str> = fred_result
        .constraint_abbrevs
        .iter()
        .map(|s| s.as_str())
        .collect();
    Ok(output::hasse::fred_hasse_dot(&valhalla, &abbrevs))
}
