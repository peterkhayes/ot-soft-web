//! Factorial Typology
//!
//! Computes the full factorial typology: the set of all possible output
//! patterns derivable by some total ranking of the constraints.
//!
//! Algorithm (matches VB6 FactorialTypology.bas):
//!
//! 1. Pre-filter: for each form, test each candidate independently to see
//!    if it can be derived at all. Candidates that can never win become
//!    "permanent losers" and are excluded from the search (but shown in output).
//!
//! 2. Initialize Valhalla with all possible candidates for the first form.
//!
//! 3. Incremental construction: for each subsequent form, cross-classify
//!    existing patterns with the new form's possible candidates. Keep only
//!    combinations that are jointly derivable by some ranking.
//!
//! 4. Derive candidate_derivable and T-order from the final pattern set.

use crate::error::OtError;
use crate::options::{DuplicateHandling, FtOptions};
use crate::tableau::Tableau;
use wasm_bindgen::prelude::*;

/// A single typological implication in the t-order.
/// "If input[implicator_form] → candidate[implicator_candidate],
///  then input[implicated_form] → candidate[implicated_candidate]."
#[derive(Debug, Clone)]
pub struct TOrderEntry {
    pub implicator_form: usize,
    pub implicator_candidate: usize,
    pub implicated_form: usize,
    pub implicated_candidate: usize,
}

/// Result of a factorial typology run.
#[wasm_bindgen]
#[derive(Debug, Clone)]
pub struct FactorialTypologyResult {
    /// Each pattern is a vec of candidate indices (0-indexed), one per form.
    /// patterns[pattern_idx][form_idx] = candidate_idx into form.candidates
    #[wasm_bindgen(skip)]
    pub patterns: Vec<Vec<usize>>,

    /// For each form, for each candidate: whether it appears in any pattern.
    /// candidate_derivable[form_idx][cand_idx]
    #[wasm_bindgen(skip)]
    pub candidate_derivable: Vec<Vec<bool>>,

    /// T-order implications.
    #[wasm_bindgen(skip)]
    pub torder: Vec<TOrderEntry>,

    /// VB6 MsgBox texts for this run (see [`ft_warnings`]).
    #[wasm_bindgen(skip)]
    pub warnings: Vec<String>,
}

#[wasm_bindgen]
impl FactorialTypologyResult {
    /// The MsgBoxes VB6 shows for this run, in order (see [`ft_warnings`]).
    pub fn warnings(&self) -> Vec<String> {
        self.warnings.clone()
    }

    /// Number of derivable output patterns.
    pub fn pattern_count(&self) -> usize {
        self.patterns.len()
    }

    /// Candidate index (into the form's candidates) for a given pattern and form.
    pub fn get_pattern_candidate(&self, pattern_idx: usize, form_idx: usize) -> Option<usize> {
        self.patterns.get(pattern_idx)?.get(form_idx).copied()
    }

    /// Whether a given candidate is derivable by any ranking.
    pub fn is_candidate_derivable(&self, form_idx: usize, cand_idx: usize) -> bool {
        self.candidate_derivable
            .get(form_idx)
            .and_then(|row| row.get(cand_idx))
            .copied()
            .unwrap_or(false)
    }

    /// Number of t-order implications.
    pub fn torder_count(&self) -> usize {
        self.torder.len()
    }

    pub fn get_torder_implicator_form(&self, i: usize) -> usize {
        self.torder[i].implicator_form
    }

    pub fn get_torder_implicator_candidate(&self, i: usize) -> usize {
        self.torder[i].implicator_candidate
    }

    pub fn get_torder_implicated_form(&self, i: usize) -> usize {
        self.torder[i].implicated_form
    }

    pub fn get_torder_implicated_candidate(&self, i: usize) -> usize {
        self.torder[i].implicated_candidate
    }
}

// ─── FastRCD ─────────────────────────────────────────────────────────────────

/// Returns true if there exists some constraint ranking that derives all
/// winner→rival preferences simultaneously across all forms.
///
/// winner_viols[form_idx][constraint_idx]
/// rival_viols[form_idx][rival_idx][constraint_idx]
/// apriori[i][j] = true means constraint i must outrank constraint j
fn fast_rcd(
    winner_viols: &[&[i32]],
    rival_viols: &[Vec<Vec<i32>>],
    nc: usize,
    apriori: &[Vec<bool>],
) -> bool {
    let nf = winner_viols.len();
    debug_assert_eq!(rival_viols.len(), nf);

    let mut stratum = vec![0usize; nc];

    // informative[form_idx][rival_idx]
    let mut informative: Vec<Vec<bool>> = rival_viols
        .iter()
        .map(|rivals| vec![true; rivals.len()])
        .collect();

    let mut current_stratum = 0usize;

    loop {
        current_stratum += 1;

        let mut demotable = vec![false; nc];

        // AVOID PREFERENCE FOR LOSERS
        for form_idx in 0..nf {
            let wv = winner_viols[form_idx];
            for (rival_idx, rv) in rival_viols[form_idx].iter().enumerate() {
                if !informative[form_idx][rival_idx] {
                    continue;
                }
                for c_idx in 0..nc {
                    if stratum[c_idx] != 0 {
                        continue;
                    }
                    if wv[c_idx] > rv[c_idx] {
                        demotable[c_idx] = true;
                    }
                }
            }
        }

        // A PRIORI RANKINGS
        if !apriori.is_empty() {
            for outer in 0..nc {
                if stratum[outer] == 0 {
                    for inner in 0..nc {
                        if apriori[outer][inner] {
                            demotable[inner] = true;
                        }
                    }
                }
            }
        }

        // Assign non-demotable unranked constraints to this stratum
        let mut added_any = false;
        for c_idx in 0..nc {
            if stratum[c_idx] == 0 && !demotable[c_idx] {
                stratum[c_idx] = current_stratum;
                added_any = true;
            }
        }

        // Check termination
        let all_ranked = stratum.iter().all(|&s| s != 0);
        if all_ranked {
            return true; // Case III: success
        }
        if !added_any {
            return false; // Case II: all remaining unranked are demotable → failure
        }
        // Case I: some added, some remain demotable → continue

        // UPDATE INFORMATIVENESS
        for c_idx in 0..nc {
            if stratum[c_idx] == current_stratum {
                for form_idx in 0..nf {
                    let wv = winner_viols[form_idx];
                    for (rival_idx, rv) in rival_viols[form_idx].iter().enumerate() {
                        if rv[c_idx] > wv[c_idx] {
                            informative[form_idx][rival_idx] = false;
                        }
                    }
                }
            }
        }
    }
}

// ─── Pre-filter and candidate order ──────────────────────────────────────────

/// Candidates of `form` that some ranking derives when competing only against
/// the candidates still in play. As in VB6 (`FindPossibleOutcomes`), candidates
/// are tested in order and a permanent loser is dropped before the next test.
/// This matters only for candidates with identical violations.
fn prefilter_form(
    form: &crate::tableau::InputForm,
    nc: usize,
    apriori: &[Vec<bool>],
) -> Vec<usize> {
    let mut remaining: Vec<usize> = (0..form.candidates.len()).collect();
    let mut position = 0;
    while position < remaining.len() {
        let winner_v: &[i32] = &form.candidates[remaining[position]].violations;
        let rivals: Vec<Vec<i32>> = remaining
            .iter()
            .enumerate()
            .filter(|(p, _)| *p != position)
            .map(|(_, &c)| form.candidates[c].violations.clone())
            .collect();
        if fast_rcd(&[winner_v], &[rivals], nc, apriori) {
            position += 1;
        } else {
            remaining.remove(position);
        }
    }
    remaining
}

/// Two candidates of one input with identical violation profiles (VB6
/// `HuntForDuplicateViolations`). Indices are 0-based; `first < second`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct DuplicateViolations {
    pub form: usize,
    pub first: usize,
    pub second: usize,
}

/// All duplicate-violation pairs, in the order VB6 reports them.
/// VB6 `HuntForDuplicateViolations` prompt (FactorialTypology.bas:624). VB6 asks Yes (merge),
/// No (ignore) or Cancel (exit); the port always ignores, so the text is a warning.
const DUPLICATE_VIOLATIONS_PROMPT: &str = "There are candidates for the same input that have exactly the same violations.  This usually produces unreliable results. \
     Pick Yes to deal with this by merging the duplicates into a single virtual candidate, No to proceed without merging, and Cancel to exit OTSoft.";

/// The MsgBoxes VB6 shows during a factorial typology run: the duplicate-violations prompt.
fn ft_warnings(tableau: &Tableau) -> Vec<String> {
    if find_duplicate_violations(tableau).is_empty() {
        Vec::new()
    } else {
        vec![DUPLICATE_VIOLATIONS_PROMPT.to_string()]
    }
}

pub(crate) fn find_duplicate_violations(tableau: &Tableau) -> Vec<DuplicateViolations> {
    tableau
        .forms
        .iter()
        .enumerate()
        .flat_map(|(form, f)| {
            let n = f.candidates.len();
            (0..n).flat_map(move |first| {
                (first + 1..n)
                    .filter(move |&second| {
                        f.candidates[first].violations == f.candidates[second].violations
                    })
                    .map(move |second| DuplicateViolations {
                        form,
                        first,
                        second,
                    })
            })
        })
        .collect()
}

#[wasm_bindgen]
impl Tableau {
    /// The tableau a factorial typology works on once the duplicate-violations prompt is
    /// answered: unchanged for [`DuplicateHandling::Ignore`], with duplicates merged (VB6
    /// `AmalgamateCandidates`) for [`DuplicateHandling::Merge`].
    pub fn with_duplicates_handled(&self, handling: DuplicateHandling) -> Tableau {
        match handling {
            DuplicateHandling::Ignore => self.clone(),
            DuplicateHandling::Merge => self.amalgamated(),
        }
    }
}

/// Separator VB6 `AmalgamateCandidates` puts between the names of merged candidates.
const AMALGAMATION_SEPARATOR: &str = " & ";

impl Tableau {
    /// VB6 `AmalgamateCandidates`: for each input, a candidate whose violations equal those of
    /// an earlier kept candidate is folded into it, extending its name with ` & <name>`.
    /// Unlike VB6, which runs this only after `HuntForDuplicateViolations` found a duplicate,
    /// it is a no-op when there are none.
    fn amalgamated(&self) -> Tableau {
        let mut merged = self.clone();
        for form in &mut merged.forms {
            let mut kept: Vec<crate::tableau::Candidate> = Vec::new();
            for candidate in std::mem::take(&mut form.candidates) {
                match kept
                    .iter_mut()
                    .find(|k| k.violations == candidate.violations)
                {
                    Some(existing) => {
                        existing.form = format!(
                            "{}{}{}",
                            existing.form, AMALGAMATION_SEPARATOR, candidate.form
                        )
                    }
                    None => kept.push(candidate),
                }
            }
            form.candidates = kept;
        }
        merged
    }
}

impl FactorialTypologyResult {
    /// Append the MsgBox VB6 shows when it gives up on the a priori rankings file (after the
    /// duplicate-violations prompt, `FactorialTypology.bas:150-158`).
    pub(crate) fn with_apriori_warnings(mut self, warnings: Vec<String>) -> Self {
        self.warnings.extend(warnings);
        self
    }

    /// Candidate indices of a form in VB6's post-`RestoreLosers` order:
    /// derivable candidates in file order, then the permanent losers.
    pub(crate) fn restored_candidate_order(&self, form_idx: usize) -> Vec<usize> {
        let derivable = &self.candidate_derivable[form_idx];
        let (mut order, losers): (Vec<usize>, Vec<usize>) =
            (0..derivable.len()).partition(|&c| derivable[c]);
        order.extend(losers);
        order
    }

    /// The data VB6 `PrintOutFullFactorialTypology` hands to the tableau, RCD and FRed
    /// routines for one pattern: each input's candidates in [`Self::restored_candidate_order`],
    /// with the pattern's candidate as the only one with a positive frequency, so that it is
    /// the winner and every other candidate a rival.
    pub(crate) fn pattern_tableau(&self, tableau: &Tableau, pattern: &[usize]) -> Tableau {
        let mut out = tableau.clone();
        for (form_idx, form) in out.forms.iter_mut().enumerate() {
            let original = std::mem::take(&mut form.candidates);
            form.candidates = self
                .restored_candidate_order(form_idx)
                .into_iter()
                .map(|c| {
                    let mut candidate = original[c].clone();
                    candidate.frequency = if c == pattern[form_idx] { 1.0 } else { 0.0 };
                    candidate
                })
                .collect();
        }
        out
    }

    /// 1-based position of a candidate in [`Self::restored_candidate_order`]
    /// (VB6's compacted Valhalla index).
    pub(crate) fn compacted_index(&self, form_idx: usize, cand_idx: usize) -> usize {
        self.restored_candidate_order(form_idx)
            .iter()
            .position(|&c| c == cand_idx)
            .map_or(0, |p| p + 1)
    }
}

// ─── T-Order ─────────────────────────────────────────────────────────────────

fn compute_torder(patterns: &[Vec<usize>], nf: usize) -> Vec<TOrderEntry> {
    if patterns.is_empty() {
        return Vec::new();
    }

    // For each form, how many distinct candidates appear in FT patterns?
    let mut winners_count: Vec<usize> = vec![0; nf];
    for form_idx in 0..nf {
        let mut seen: Vec<usize> = Vec::new();
        for pattern in patterns {
            let c = pattern[form_idx];
            if !seen.contains(&c) {
                seen.push(c);
            }
        }
        winners_count[form_idx] = seen.len();
    }

    let mut torder = Vec::new();

    for implicator_form in 0..nf {
        // Collect all candidates that appear in the FT for this form
        let mut ft_candidates: Vec<usize> = Vec::new();
        for pattern in patterns {
            let c = pattern[implicator_form];
            if !ft_candidates.contains(&c) {
                ft_candidates.push(c);
            }
        }
        // VB6 walks candidates in (compacted) candidate order, not first-appearance order.
        ft_candidates.sort_unstable();

        for implicator_cand in ft_candidates {
            for implicated_form in 0..nf {
                if implicated_form == implicator_form {
                    continue;
                }
                // Skip forms where only one candidate ever wins (trivially implied)
                if winners_count[implicated_form] <= 1 {
                    continue;
                }

                // Find if implicator_form → implicator_cand uniquely determines
                // implicated_form's output across all patterns.
                let mut implicated_cand: Option<usize> = None;
                let mut consistent = true;

                for pattern in patterns {
                    if pattern[implicator_form] == implicator_cand {
                        match implicated_cand {
                            None => implicated_cand = Some(pattern[implicated_form]),
                            Some(prev) => {
                                if pattern[implicated_form] != prev {
                                    consistent = false;
                                    break;
                                }
                            }
                        }
                    }
                }

                if consistent {
                    if let Some(imp_cand) = implicated_cand {
                        torder.push(TOrderEntry {
                            implicator_form,
                            implicator_candidate: implicator_cand,
                            implicated_form,
                            implicated_candidate: imp_cand,
                        });
                    }
                }
            }
        }
    }

    torder
}

// ─── Main Algorithm ───────────────────────────────────────────────────────────

impl Tableau {
    /// Run the factorial typology after answering the duplicate-violations prompt with
    /// `duplicates`. Returns the tableau the result's indices refer to (merged candidates
    /// included) along with the result; warnings are those of the original tableau.
    pub fn run_factorial_typology_with(
        &self,
        apriori: &[Vec<bool>],
        duplicates: DuplicateHandling,
    ) -> (Tableau, FactorialTypologyResult) {
        let effective = self.with_duplicates_handled(duplicates);
        let mut result = effective.run_factorial_typology(apriori);
        result.warnings = ft_warnings(self);
        (effective, result)
    }

    /// Run the factorial typology algorithm.
    ///
    /// Returns the complete set of derivable output patterns and their T-order.
    pub fn run_factorial_typology(&self, apriori: &[Vec<bool>]) -> FactorialTypologyResult {
        let nc = self.constraints.len();
        let nf = self.forms.len();

        if nf == 0 {
            return FactorialTypologyResult {
                patterns: Vec::new(),
                candidate_derivable: Vec::new(),
                torder: Vec::new(),
                warnings: ft_warnings(self),
            };
        }

        // ── Step 1: Pre-filter ────────────────────────────────────────────────
        // For each form, find which candidates can be derived in isolation.

        let possible: Vec<Vec<usize>> = self
            .forms
            .iter()
            .map(|form| prefilter_form(form, nc, apriori))
            .collect();

        // ── Step 2: Initialize Valhalla for first form ────────────────────────
        let mut patterns: Vec<Vec<usize>> =
            possible[0].iter().map(|&cand_idx| vec![cand_idx]).collect();

        // ── Step 3: Incremental Construction ─────────────────────────────────
        for (form_idx, possible_cands) in possible.iter().enumerate().skip(1) {
            let mut new_patterns: Vec<Vec<usize>> = Vec::new();

            for old_pattern in &patterns {
                for &new_cand in possible_cands {
                    // Build the test data: for each form in 0..=form_idx,
                    // the selected candidate is the winner and all others are rivals.

                    let test_n = form_idx + 1;
                    let mut winner_vecs: Vec<Vec<i32>> = Vec::with_capacity(test_n);
                    let mut rival_vecs: Vec<Vec<Vec<i32>>> = Vec::with_capacity(test_n);

                    // Forms already in pattern
                    for (fi, &selected) in old_pattern.iter().enumerate() {
                        let form = &self.forms[fi];
                        winner_vecs.push(form.candidates[selected].violations.clone());
                        let rivals: Vec<Vec<i32>> = form
                            .candidates
                            .iter()
                            .enumerate()
                            .filter(|(j, _)| *j != selected)
                            .map(|(_, c)| c.violations.clone())
                            .collect();
                        rival_vecs.push(rivals);
                    }

                    // New form
                    let new_form = &self.forms[form_idx];
                    winner_vecs.push(new_form.candidates[new_cand].violations.clone());
                    let rivals: Vec<Vec<i32>> = new_form
                        .candidates
                        .iter()
                        .enumerate()
                        .filter(|(j, _)| *j != new_cand)
                        .map(|(_, c)| c.violations.clone())
                        .collect();
                    rival_vecs.push(rivals);

                    // Build slices for fast_rcd
                    let winner_slices: Vec<&[i32]> =
                        winner_vecs.iter().map(|v| v.as_slice()).collect();

                    if fast_rcd(&winner_slices, &rival_vecs, nc, apriori) {
                        let mut new_p = old_pattern.clone();
                        new_p.push(new_cand);
                        new_patterns.push(new_p);
                    }
                }
            }

            patterns = new_patterns;
        }

        // ── Step 4: Derive candidate_derivable ───────────────────────────────
        let mut candidate_derivable: Vec<Vec<bool>> = self
            .forms
            .iter()
            .map(|f| vec![false; f.candidates.len()])
            .collect();

        for pattern in &patterns {
            for (form_idx, &cand_idx) in pattern.iter().enumerate() {
                candidate_derivable[form_idx][cand_idx] = true;
            }
        }

        // ── Step 5: T-order ───────────────────────────────────────────────────
        let torder = compute_torder(&patterns, nf);

        FactorialTypologyResult {
            patterns,
            candidate_derivable,
            torder,
            warnings: ft_warnings(self),
        }
    }
}

/// VB6 `Module1.Factorial`: n! accumulated in `Single` precision; `None` where VB6
/// returns -1 (the product overflows `Single`, from 35! on).
pub(crate) fn factorial(n: usize) -> Option<f32> {
    let product = (2..=n).fold(1.0_f32, |acc, i| acc * i as f32);
    product.is_finite().then_some(product)
}

// ─── Chunked FT Runner ────────────────────────────────────────────────────────

/// Execution phase of the FT runner.
enum FtPhase {
    /// Running the pre-filter: testing each candidate in isolation.
    PreFilter,
    /// Incremental construction: cross-classifying patterns form by form.
    Construction,
    /// All computation complete.
    Done,
}

/// Chunked Factorial Typology runner for interactive progress reporting.
///
/// Processes one form at a time during the incremental construction phase,
/// yielding control to the browser between forms.
#[wasm_bindgen]
pub struct FtRunner {
    // ── Immutable config ──────────────────────────────────────────────────────
    tableau: Tableau,
    apriori: Vec<Vec<bool>>,
    apriori_warnings: Vec<String>,
    total_forms: usize,
    /// Warnings of the tableau as parsed (before any merging of duplicates).
    warnings: Vec<String>,

    // ── Pre-filter state ──────────────────────────────────────────────────────
    possible: Vec<Vec<usize>>,
    pre_filter_form_idx: usize,

    // ── Construction state ────────────────────────────────────────────────────
    patterns: Vec<Vec<usize>>,
    construction_form_idx: usize,

    // ── Phase ─────────────────────────────────────────────────────────────────
    phase: FtPhase,

    // ── Final result ───────────────────────────────────────────────────────────
    result: Option<FactorialTypologyResult>,
}

#[wasm_bindgen]
impl FtRunner {
    #[wasm_bindgen(constructor)]
    pub fn new(
        text: &str,
        filename: &str,
        apriori_text: &str,
        opts: &FtOptions,
    ) -> Result<FtRunner, OtError> {
        let parsed = Tableau::parse(text)?;
        let warnings = ft_warnings(&parsed);
        let tableau = parsed.with_duplicates_handled(opts.duplicates);
        let crate::apriori::AprioriRankings {
            table: apriori,
            warnings: apriori_warnings,
        } = crate::options::parse_apriori_text(
            &tableau,
            apriori_text,
            crate::options::AprioriLabels::Abbreviations,
            &crate::apriori::AprioriFileNames::for_input(filename),
        )?;
        let total_forms = tableau.forms.len();
        Ok(FtRunner {
            apriori,
            apriori_warnings,
            total_forms,
            warnings,
            possible: Vec::new(),
            pre_filter_form_idx: 0,
            patterns: Vec::new(),
            construction_form_idx: 1,
            phase: FtPhase::PreFilter,
            result: None,
            tableau,
        })
    }

    /// Advance computation. Returns true when complete.
    /// Processes one form per call during the pre-filter and construction phases.
    pub fn run_chunk(&mut self, _max_work: usize) -> bool {
        match self.phase {
            FtPhase::PreFilter => self.run_prefilter_step(),
            FtPhase::Construction => self.run_construction_step(),
            FtPhase::Done => true,
        }
    }

    /// Progress as [completed, total].
    pub fn progress(&self) -> Vec<f64> {
        let nf = self.total_forms;
        if nf == 0 {
            return vec![1.0, 1.0];
        }
        match self.phase {
            FtPhase::PreFilter => vec![self.pre_filter_form_idx as f64, nf as f64],
            FtPhase::Construction => vec![
                (nf + self.construction_form_idx - 1) as f64,
                (2 * nf - 1) as f64,
            ],
            FtPhase::Done => vec![1.0, 1.0],
        }
    }

    /// Extract the final result. Only valid after `run_chunk` returns true.
    pub fn take_result(&mut self) -> FactorialTypologyResult {
        self.result
            .take()
            .expect("FtRunner: take_result called before completion")
    }
}

impl crate::learning::runner::ChunkedRunner for FtRunner {
    fn run_chunk(&mut self, max_work: usize) -> Result<bool, crate::error::OtError> {
        Ok(FtRunner::run_chunk(self, max_work))
    }
    fn progress(&self) -> [f64; 2] {
        let p = FtRunner::progress(self);
        [p[0], p[1]]
    }
}

impl FtRunner {
    /// Process one form in the pre-filter phase.
    fn run_prefilter_step(&mut self) -> bool {
        let nf = self.total_forms;
        if nf == 0 {
            self.finalize();
            return true;
        }

        if self.pre_filter_form_idx >= nf {
            return self.start_construction();
        }

        let form_idx = self.pre_filter_form_idx;
        let nc = self.tableau.constraints.len();
        let form_possible = prefilter_form(&self.tableau.forms[form_idx], nc, &self.apriori);
        self.possible.push(form_possible);
        self.pre_filter_form_idx += 1;

        if self.pre_filter_form_idx >= nf {
            self.start_construction()
        } else {
            false
        }
    }

    /// Transition from pre-filter to construction (or directly to done if 0/1 forms).
    fn start_construction(&mut self) -> bool {
        let nf = self.total_forms;

        if nf == 0 {
            self.finalize();
            return true;
        }

        // Initialize patterns from form 0's possible candidates
        self.patterns = self.possible[0].iter().map(|&c| vec![c]).collect();

        if nf == 1 {
            self.finalize();
            return true;
        }

        self.construction_form_idx = 1;
        self.phase = FtPhase::Construction;
        false
    }

    /// Process one form in the construction phase.
    fn run_construction_step(&mut self) -> bool {
        let nf = self.total_forms;
        let nc = self.tableau.constraints.len();

        if self.construction_form_idx >= nf {
            self.finalize();
            return true;
        }

        let form_idx = self.construction_form_idx;
        let possible_cands = &self.possible[form_idx];
        let mut new_patterns: Vec<Vec<usize>> = Vec::new();

        for old_pattern in &self.patterns {
            for &new_cand in possible_cands {
                let test_n = form_idx + 1;
                let mut winner_vecs: Vec<Vec<i32>> = Vec::with_capacity(test_n);
                let mut rival_vecs: Vec<Vec<Vec<i32>>> = Vec::with_capacity(test_n);

                for (fi, &selected) in old_pattern.iter().enumerate() {
                    let form = &self.tableau.forms[fi];
                    winner_vecs.push(form.candidates[selected].violations.clone());
                    let rivals: Vec<Vec<i32>> = form
                        .candidates
                        .iter()
                        .enumerate()
                        .filter(|(j, _)| *j != selected)
                        .map(|(_, c)| c.violations.clone())
                        .collect();
                    rival_vecs.push(rivals);
                }

                let new_form = &self.tableau.forms[form_idx];
                winner_vecs.push(new_form.candidates[new_cand].violations.clone());
                let rivals: Vec<Vec<i32>> = new_form
                    .candidates
                    .iter()
                    .enumerate()
                    .filter(|(j, _)| *j != new_cand)
                    .map(|(_, c)| c.violations.clone())
                    .collect();
                rival_vecs.push(rivals);

                let winner_slices: Vec<&[i32]> = winner_vecs.iter().map(|v| v.as_slice()).collect();
                if fast_rcd(&winner_slices, &rival_vecs, nc, &self.apriori) {
                    let mut new_p = old_pattern.clone();
                    new_p.push(new_cand);
                    new_patterns.push(new_p);
                }
            }
        }

        self.patterns = new_patterns;
        self.construction_form_idx += 1;

        if self.construction_form_idx >= nf {
            self.finalize();
            true
        } else {
            false
        }
    }

    fn finalize(&mut self) {
        let nf = self.total_forms;

        let mut candidate_derivable: Vec<Vec<bool>> = self
            .tableau
            .forms
            .iter()
            .map(|f| vec![false; f.candidates.len()])
            .collect();
        for pattern in &self.patterns {
            for (form_idx, &cand_idx) in pattern.iter().enumerate() {
                candidate_derivable[form_idx][cand_idx] = true;
            }
        }

        let torder = compute_torder(&self.patterns, nf);

        self.phase = FtPhase::Done;
        self.result = Some(FactorialTypologyResult {
            patterns: std::mem::take(&mut self.patterns),
            candidate_derivable,
            torder,
            warnings: {
                let mut warnings = std::mem::take(&mut self.warnings);
                warnings.append(&mut self.apriori_warnings);
                warnings
            },
        });
    }
}

// ─── Tests ────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod tests {
    use super::*;
    use crate::tableau::Tableau;

    fn parse(text: &str) -> Tableau {
        Tableau::parse(text).expect("parse failed")
    }

    // Minimal 2-form, 2-constraint, 2-candidate-each tableau.
    // Input A: winner=a1, rival=a2
    //   a1: C1=0, C2=1
    //   a2: C1=1, C2=0
    // Input B: winner=b1, rival=b2
    //   b1: C1=0, C2=1
    //   b2: C1=1, C2=0
    //
    // Possible rankings:
    //   C1>>C2: A→a1, B→b1
    //   C2>>C1: A→a2, B→b2
    //
    // Expected patterns: [{a1,b1}, {a2,b2}]
    //
    // Note: rivals must have empty first column (blank input field) to be
    // parsed as continuation of the same input form.
    const TINY_FT: &str = "\t\t\tC1\tC2\n\t\t\tC1\tC2\nA\ta1\t1\t0\t1\n\ta2\t0\t1\t0\nB\tb1\t1\t0\t1\n\tb2\t0\t1\t0\n";

    #[test]
    fn test_fast_rcd_basic() {
        // Single form: winner=[0,1], rivals=[[1,0]] → C2>>C1 → success
        let winner = vec![0i32, 1];
        let rivals = vec![vec![1i32, 0]];
        assert!(fast_rcd(&[&winner], &[rivals], 2, &[]));
    }

    #[test]
    fn test_fast_rcd_failure() {
        // Single form: winner=[1,0,0], rivals=[[0,1,0],[0,0,1]]
        // winner violates C1 more than rival1 AND C2 more than rival2
        // This creates a cycle → failure
        let _winner = vec![1i32, 1, 0];
        let _rival1 = vec![0i32, 0, 1];
        let _rival2 = vec![0i32, 2, 0];
        // C1 demotes because winner violates C1 more than rival1
        // C2 demotes because winner violates C2 more than rival2 (1 > 0... wait, winner C2=1, rival2 C2=2)
        // Let me think: winner=[1,1,0], rival1=[0,0,1], rival2=[0,2,0]
        // Pair winner vs rival1: winner violates C1 more (1>0) → C1 demotable
        // Pair winner vs rival2: winner violates C2 more? (1 < 2) → no. C3: (0 < 0) no.
        // Hmm, this is derivable. Let me make a true failure case.
        // winner=[1,0], rival1=[0,1], rival2=[1,0] where rival2 is same as winner
        // winner=[1,1], rival1=[0,2], rival2=[2,0]
        // vs rival1: C1 winner(1) > rival1(0) → C1 demotable
        // vs rival2: C2 winner(1) > rival2(0) → C2 demotable
        // All demotable → failure
        let winner2 = vec![1i32, 1];
        let rival1_2 = vec![0i32, 2];
        let rival2_2 = vec![2i32, 0];
        assert!(!fast_rcd(&[&winner2], &[vec![rival1_2, rival2_2]], 2, &[]));
    }

    #[test]
    fn test_factorial_typology_two_form() {
        let tableau = parse(TINY_FT);
        let result = tableau.run_factorial_typology(&[]);
        // Should find exactly 2 patterns
        assert_eq!(result.patterns.len(), 2);
        // All candidates should be derivable
        for form_derivable in &result.candidate_derivable {
            for &d in form_derivable {
                assert!(
                    d,
                    "all candidates should be derivable in this symmetric case"
                );
            }
        }
    }

    #[test]
    fn test_factorial_typology_tiny_example() {
        // Use the actual tiny example from examples/
        let text = include_str!("../../examples/TinyIllustrativeFile.txt");
        let tableau = Tableau::parse(text).expect("parse failed");
        let result = tableau.run_factorial_typology(&[]);
        // Tiny example has 4 constraints and several candidates per input.
        // We just check it runs without panicking and produces some patterns.
        assert!(!result.patterns.is_empty());
    }

    #[test]
    fn test_format_ftsum_symmetric() {
        // TINY_FT has 2 forms (A, B) and 2 patterns: {a1,b1} and {a2,b2}
        let tableau = parse(TINY_FT);
        let result = tableau.run_factorial_typology(&[]);
        let ftsum = result.format_ftsum(&tableau);

        let lines: Vec<&str> = ftsum.lines().collect();
        assert_eq!(lines[0], "/A/\t/B/");
        // Two patterns — order may vary but each line has tab-separated values
        assert_eq!(lines.len(), 3); // header + 2 patterns
        for line in &lines[1..] {
            let parts: Vec<&str> = line.split('\t').collect();
            assert_eq!(parts.len(), 2);
        }
    }

    #[test]
    fn test_format_compact_sum_deduplication() {
        // Tableau where two different inputs both map to "x" in all patterns
        // should collapse to 1 distinct output.
        // Input A: winner=x, rival=y;  Input B: winner=x, rival=y
        // Only pattern where both produce x is allowed (C1>>C2 or C2>>C1 same result).
        // Use TINY_FT and check: patterns {a1,b1} → both distinct; {a2,b2} → both distinct.
        let tableau = parse(TINY_FT);
        let result = tableau.run_factorial_typology(&[]);
        let compact = result.format_compact_sum(&tableau);

        let lines: Vec<&str> = compact.lines().collect();
        // Two patterns, both have 2 distinct outputs (a1 != b1, a2 != b2)
        assert_eq!(lines.len(), 2);
        for line in &lines {
            assert!(line.starts_with("2\t"));
        }
    }

    #[test]
    fn test_format_ftsum_tiny_example() {
        let text = include_str!("../../examples/TinyIllustrativeFile.txt");
        let tableau = Tableau::parse(text).expect("parse failed");
        let result = tableau.run_factorial_typology(&[]);
        let ftsum = result.format_ftsum(&tableau);

        let lines: Vec<&str> = ftsum.lines().collect();
        // Header: /a/\t/tat/\t/at/
        assert_eq!(lines[0], "/a/\t/tat/\t/at/");
        // 4 patterns
        assert_eq!(lines.len(), 5); // header + 4 patterns
        for line in &lines[1..] {
            let parts: Vec<&str> = line.split('\t').collect();
            assert_eq!(parts.len(), 3);
        }
    }

    #[test]
    fn test_format_compact_sum_tiny_example() {
        let text = include_str!("../../examples/TinyIllustrativeFile.txt");
        let tableau = Tableau::parse(text).expect("parse failed");
        let result = tableau.run_factorial_typology(&[]);
        let compact = result.format_compact_sum(&tableau);

        // Each line should start with a count and a tab
        let lines: Vec<&str> = compact.lines().collect();
        assert_eq!(lines.len(), 4); // 4 patterns, all distinct compact forms
        for line in lines {
            let mut parts = line.splitn(2, '\t');
            let count_str = parts.next().unwrap();
            let _rest = parts.next().unwrap();
            let count: usize = count_str.parse().expect("count should be integer");
            assert!(count >= 1);
        }
    }

    /// Two inputs whose first candidates are never derivable or reversed, to
    /// exercise VB6 candidate-order quirks.
    const ORDER_FIXTURE: &str =
        "\t\t\tC1\tC2\n\t\t\tC1\tC2\nA\ta1\t\t1\t\n\ta2\t\t\t1\nB\tb1\t\t\t1\n\tb2\t\t1\t\n";

    #[test]
    fn test_torder_rows_follow_candidate_order() {
        let tableau = Tableau::parse(ORDER_FIXTURE).expect("parse failed");
        let result = tableau.run_factorial_typology(&[]);
        let implicators: Vec<(usize, usize)> = result
            .torder
            .iter()
            .map(|e| (e.implicator_form, e.implicator_candidate))
            .collect();
        assert_eq!(implicators, vec![(0, 0), (0, 1), (1, 0), (1, 1)]);
    }

    #[test]
    fn test_report_marks_first_derivable_candidate() {
        // x1 is harmonically bounded by x2, so ">" goes on x2 (compacted index 1).
        let text = "\t\t\tC1\tC2\n\t\t\tC1\tC2\nX\tx1\t\t1\t1\n\tx2\t\t\t1\n";
        let tableau = Tableau::parse(text).expect("parse failed");
        let result = tableau.run_factorial_typology(&[]);
        let report = result.format_report(&tableau, "t.txt", &[], &FtOptions::new());
        assert!(report.contains("\n/X/   >x2 \n"), "{report}");
        assert!(report.contains("   [x1]:  "), "{report}");
        assert!(
            report.contains("For the following input-output pairs"),
            "{report}"
        );
        assert!(report.contains("X --> x2\n\n"), "{report}");
    }

    // ── Options: tableaux, FRed, duplicate violations ────────────────────────

    const TINY_FILE: &str = include_str!("../../examples/TinyIllustrativeFile.txt");
    /// x2 and x3 have identical violations.
    const DUPLICATES_FT: &str =
        "\t\t\tC1\tC2\n\t\t\tC1\tC2\nX\tx1\t\t1\t0\n\tx2\t\t0\t1\n\tx3\t\t0\t1\n";

    fn listing_options() -> FtOptions {
        FtOptions {
            include_full_listing: true,
            ..FtOptions::new()
        }
    }

    fn report_with(text: &str, opts: &FtOptions) -> String {
        let tableau = parse(text);
        let (_, result) = tableau.run_factorial_typology_with(&[], opts.duplicates);
        result.format_report(&tableau, "t.txt", &[], opts)
    }

    #[test]
    fn test_include_tableaux_prints_tableaux_per_pattern() {
        let plain = report_with(TINY_FILE, &listing_options());
        assert!(!plain.contains("Tableaux:"), "{plain}");

        let opts = FtOptions {
            include_tableaux: true,
            include_fred: false,
            ..listing_options()
        };
        let report = report_with(TINY_FILE, &opts);
        let patterns = parse(TINY_FILE).run_factorial_typology(&[]).pattern_count();
        assert_eq!(report.matches("Tableaux:").count(), patterns, "{report}");
        assert!(!report.contains("Ranking Arguments"), "{report}");
    }

    #[test]
    fn test_include_fred_adds_ranking_arguments_per_pattern() {
        let opts = FtOptions {
            include_tableaux: true,
            include_fred: true,
            ..listing_options()
        };
        let report = report_with(TINY_FILE, &opts);
        let patterns = parse(TINY_FILE).run_factorial_typology(&[]).pattern_count();
        assert_eq!(
            report
                .matches("Ranking Arguments, based on the Fusional Reduction Algorithm")
                .count(),
            patterns,
            "{report}"
        );
        // Section numbers keep counting across patterns.
        assert!(report.contains(&format!("\n{}. Ranking Arguments", 6 + patterns)));
    }

    #[test]
    fn test_ignore_duplicates_keeps_candidates_and_says_so() {
        let report = report_with(DUPLICATES_FT, &FtOptions::new());
        assert!(report.contains("User elected to ignore this."), "{report}");
        assert!(report.contains("[x3]:"), "{report}");
    }

    #[test]
    fn test_merge_duplicates_amalgamates_candidates() {
        let opts = FtOptions {
            duplicates: DuplicateHandling::Merge,
            ..FtOptions::new()
        };
        let tableau = parse(DUPLICATES_FT);
        let (effective, result) = tableau.run_factorial_typology_with(&[], opts.duplicates);
        assert_eq!(effective.forms[0].candidates.len(), 2);
        assert_eq!(effective.forms[0].candidates[1].form, "x2 & x3");
        // The prompt is still shown, as in VB6.
        assert_eq!(result.warnings().len(), 1);

        let report = result.format_report(&tableau, "t.txt", &[], &opts);
        assert!(
            report.contains("User elected to address this problem by amalgamating candidates"),
            "{report}"
        );
        assert!(!report.contains("User elected to ignore"), "{report}");
        assert!(report.contains("[x2 & x3]:"), "{report}");
        assert!(!report.contains("[x3]:"), "{report}");
    }

    #[test]
    fn test_runner_merges_duplicates_but_warns_about_the_original() {
        let opts = FtOptions {
            duplicates: DuplicateHandling::Merge,
            ..FtOptions::new()
        };
        let mut runner = FtRunner::new(DUPLICATES_FT, "x.txt", "", &opts).expect("runner");
        while !runner.run_chunk(1) {}
        let result = runner.take_result();
        assert_eq!(result.candidate_derivable[0].len(), 2);
        assert_eq!(result.warnings().len(), 1);
    }
}
