//! What a tableau exercises, as named features, judged by the Rust port's own results.
//!
//! Used to report how varied a random sweep is and to pick the committed regression set. A
//! behavior nobody listed here is invisible to both, which is why sweeps still run every tableau.

use crate::case::{Algorithm, Content};
use ot_soft::{FredOptions, FtOptions, MaxEntOptions, OtError, RCDResult};
use std::collections::BTreeSet;

/// The algorithms random tableaux run through.
pub const SWEEP_ALGORITHMS: [Algorithm; 5] = [
    Algorithm::Rcd,
    Algorithm::Bcd,
    Algorithm::Lfcd,
    Algorithm::FactorialTypology,
    Algorithm::MaxEnt,
];

/// A feature belongs to the algorithm whose output shows it.
pub type Feature = (Algorithm, String);

const IDENTICAL_RIVAL: &str = "rival identical to winner";
const BOUNDING_RIVAL: &str = "rival bounds winner";
const CONTRADICTION: &str = "contradicting minimal pairs";

/// Whether the RCD report ends before any tableau: some winner can't win, or minimal pairs
/// contradict each other.
pub fn lacks_tableaux(shown: &BTreeSet<Feature>) -> bool {
    [IDENTICAL_RIVAL, BOUNDING_RIVAL, CONTRADICTION]
        .iter()
        .any(|name| shown.contains(&(Algorithm::Rcd, name.to_string())))
}

/// Report text that marks a branch of the ranking reports.
const REPORT_PHRASES: [(&str, &str); 11] = [
    ("Cautionary Note", "several winners"),
    ("two candidate were tied", "tied winners"),
    ("has exactly the same violations as", IDENTICAL_RIVAL),
    ("Moreover, for input", "several unwinnable forms"),
    ("Contradiction Located", CONTRADICTION),
    ("Diagnostic Tableaux", "diagnostic tableaux"),
    (
        "Not necessary (but included",
        "unnecessary, shown for Faithfulness",
    ),
    ("will still work even if", "mass deletion works"),
    ("will NOT work if", "mass deletion fails"),
    ("Mini-Tableaux", "mini-tableaux"),
    ("harmonically bounds", BOUNDING_RIVAL),
];

pub fn features(content: &Content) -> BTreeSet<Feature> {
    let text = content.to_text();
    ot_soft::clear_log(); // it would grow with every tableau
    SWEEP_ALGORITHMS
        .into_iter()
        .flat_map(|algorithm| {
            let names = match algorithm {
                Algorithm::Rcd | Algorithm::Bcd | Algorithm::Lfcd => ranking(&text, algorithm),
                Algorithm::FactorialTypology => typology(&text),
                Algorithm::MaxEnt => maxent(&text),
                Algorithm::Gla | Algorithm::Nhg => {
                    unreachable!("learners draw random numbers and are not swept")
                }
            };
            names
                .unwrap_or_else(|e| vec![format!("error {}", e.code())])
                .into_iter()
                .map(move |name| (algorithm, name))
        })
        .collect()
}

/// Put a count into a coarse class, so that features stay few.
fn size(count: usize) -> &'static str {
    match count {
        0 => "0",
        1 => "1",
        2..=4 => "2-4",
        5..=9 => "5-9",
        _ => "10+",
    }
}

fn run_ranking(text: &str, algorithm: Algorithm) -> Result<RCDResult, OtError> {
    match algorithm {
        Algorithm::Bcd => ot_soft::run_bcd(text, false),
        Algorithm::Lfcd => ot_soft::run_lfcd(text, "x.txt", ""),
        _ => ot_soft::run_rcd(text, "x.txt", ""),
    }
}

fn ranking_report(text: &str, algorithm: Algorithm, use_mib: bool) -> Result<String, OtError> {
    let mut options = FredOptions::new();
    options.diagnostics = true;
    options.use_mib = use_mib;
    match algorithm {
        Algorithm::Bcd => ot_soft::format_bcd_output(text, "x.txt", false, &options),
        Algorithm::Lfcd => ot_soft::format_lfcd_output(text, "x.txt", "", &options),
        _ => ot_soft::format_rcd_output(text, "x.txt", "", &options),
    }
}

/// The lines of a report that state ranking arguments.
fn arguments(report: &str) -> Vec<String> {
    report
        .lines()
        .filter(|line| line.contains(" >> "))
        .map(String::from)
        .collect()
}

fn ranking(text: &str, algorithm: Algorithm) -> Result<Vec<String>, OtError> {
    let result = run_ranking(text, algorithm)?;
    let outcome = if result.success() { "ranks" } else { "fails" };
    let mut found = vec![format!("{outcome} with {} strata", result.num_strata())];
    let strata = |r: &RCDResult| -> Vec<Option<usize>> {
        (0..).map_while(|c| r.get_stratum(c).map(Some)).collect()
    };
    if algorithm != Algorithm::Rcd && strata(&result) != strata(&run_ranking(text, Algorithm::Rcd)?)
    {
        found.push("ranking differs from RCD".to_string());
    }
    if result.warnings().iter().any(|w| w.contains("arbitrarily")) {
        found.push("tie between Faithfulness subsets".to_string());
    }

    let report = ranking_report(text, algorithm, false)?;
    let phrases = REPORT_PHRASES
        .iter()
        .filter(|(phrase, _)| report.contains(phrase));
    found.extend(phrases.map(|(_, name)| name.to_string()));
    if algorithm == Algorithm::Rcd {
        let skeletal = arguments(&report);
        found.push(format!("{} ranking arguments", size(skeletal.len())));
        if skeletal.iter().any(|a| a.contains("At least one of")) {
            found.push("disjunctive ranking argument".to_string());
        }
        if skeletal != arguments(&ranking_report(text, algorithm, true)?) {
            found.push("the two bases differ".to_string());
        }
    }
    Ok(found)
}

fn typology(text: &str) -> Result<Vec<String>, OtError> {
    let result = ot_soft::run_factorial_typology(text, "x.txt", "", &FtOptions::new())?;
    let tableau = ot_soft::parse_tableau(text)?;
    let mut found = vec![
        format!("{} patterns", size(result.pattern_count())),
        format!("{} implications", size(result.torder_count())),
    ];
    if !result.warnings().is_empty() {
        found.push("duplicate candidates".to_string());
    }
    let forms: Vec<_> = (0..tableau.form_count())
        .filter_map(|f| tableau.get_form(f).map(|form| (f, form.candidate_count())))
        .collect();
    if (forms.iter()).any(|&(f, n)| {
        (0..n)
            .filter(|&c| result.is_candidate_derivable(f, c))
            .count()
            == 1
    }) {
        found.push("form with one possible output".to_string());
    }
    if forms
        .iter()
        .any(|&(f, _)| !result.is_candidate_derivable(f, 0))
    {
        found.push("first candidate underivable".to_string());
    }
    if tableau_winner_missing(text)? {
        found.push("observed winners are not a pattern".to_string());
    }
    Ok(found)
}

/// Whether no ranking generates the observed winners (then no pattern is the actual language).
fn tableau_winner_missing(text: &str) -> Result<bool, OtError> {
    Ok(!run_ranking(text, Algorithm::Rcd)?.success())
}

fn maxent(text: &str) -> Result<Vec<String>, OtError> {
    let mut options = MaxEntOptions::new();
    options.iterations = 100;
    let result = ot_soft::run_maxent(text, &options)?;
    let count = ot_soft::parse_tableau(text)?.constraint_count();
    let weights: Vec<f64> = (0..count).map(|c| result.get_weight(c)).collect();
    let mut found = vec!["learns".to_string()];
    if weights.contains(&options.weight_min) {
        found.push("weight at the minimum".to_string());
    }
    if weights.contains(&options.weight_max) {
        found.push("weight at the maximum".to_string());
    }
    Ok(found)
}
