//! Computation shared by RCD, BCD and LFCD: the `RCDResult` type, constraint
//! necessity, FRed option handling, mini-tableau selection, minimal-pair and
//! diagnostic evidence, and VB6-style constraint/candidate sorting.
//!
//! Report formatting for this data lives in `output/classical_text.rs` and
//! `output/classical_html.rs`.

use wasm_bindgen::prelude::*;
use crate::tableau::Tableau;
use crate::fred::FRedResult;


/// Classification of constraint necessity
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum ConstraintNecessity {
    Necessary,
    UnnecessaryButShownForFaithfulness,
    CompletelyUnnecessary,
}

/// A minimal-pair ranking argument: constraint `higher` must dominate `lower`,
/// evidenced by (form_index, rival_index).
#[derive(Clone, Copy)]
pub(crate) struct MinimalPairEvidence {
    pub(crate) form_idx: usize,
    pub(crate) rival_idx: usize,
}

/// One form's filtered data for diagnostic tableaux.
pub(crate) struct DiagnosticEntry {
    pub(crate) form_idx: usize,
    pub(crate) winner_idx: usize,
    pub(crate) rival_indices: Vec<usize>,
    pub(crate) constraint_indices: Vec<usize>,
}

/// A mini-tableau showing a simplified winner-loser comparison
#[derive(Debug, Clone)]
pub struct MiniTableau {
    pub form_index: usize,
    pub winner_index: usize,
    pub loser_index: usize,
    pub included_constraints: Vec<usize>,
}

/// Result of running RCD algorithm
#[wasm_bindgen]
#[derive(Debug, Clone)]
pub struct RCDResult {
    /// Stratum number for each constraint (1-indexed)
    pub(crate) constraint_strata: Vec<usize>,
    /// Total number of strata
    pub(crate) num_strata: usize,
    /// Whether a valid ranking was found
    pub(crate) success: bool,
    /// Necessity classification for each constraint (not exposed to WASM)
    #[wasm_bindgen(skip)]
    pub(crate) constraint_necessity: Vec<ConstraintNecessity>,
    /// FRed ranking-argumentation result (not exposed to WASM)
    #[wasm_bindgen(skip)]
    pub(crate) fred_result: Option<FRedResult>,
    /// Mini-tableaux for ranking arguments (not exposed to WASM)
    #[wasm_bindgen(skip)]
    pub(crate) mini_tableaux: Vec<MiniTableau>,
    /// Whether BCD encountered tied faithfulness subsets (arbitrary choice made)
    pub(crate) tie_warning: bool,
}

#[wasm_bindgen]
impl RCDResult {
    pub fn num_strata(&self) -> usize {
        self.num_strata
    }

    pub fn success(&self) -> bool {
        self.success
    }

    pub fn get_stratum(&self, constraint_index: usize) -> Option<usize> {
        self.constraint_strata.get(constraint_index).copied()
    }

    pub fn tie_warning(&self) -> bool {
        self.tie_warning
    }
}

impl RCDResult {
    /// Create a new RCDResult (used by BCD to construct results)
    pub(crate) fn new(constraint_strata: Vec<usize>, num_strata: usize, success: bool) -> Self {
        RCDResult {
            constraint_strata,
            num_strata,
            success,
            constraint_necessity: Vec::new(),
            fred_result: None,
            mini_tableaux: Vec::new(),
            tie_warning: false,
        }
    }


    /// Compute additional analyses (necessity, FRed ranking arguments, mini-tableaux)
    /// Compute constraint necessity, FRed, and mini-tableaux.
    ///
    /// `include_apriori_in_fred`: whether to feed apriori ERCs into FRed.
    /// RCD passes `true` (VB6 includes them); LFCD passes `false` (VB6 does not).
    pub(crate) fn compute_extra_analyses(
        &mut self,
        tableau: &Tableau,
        apriori: &[Vec<bool>],
        include_apriori_in_fred: bool,
    ) {
        self.constraint_necessity = tableau.compute_constraint_necessity(self, apriori);
        self.fred_result = Some(if apriori.is_empty() || !include_apriori_in_fred {
            tableau.run_fred(false)
        } else {
            tableau.run_fred_with_apriori(false, apriori)
        });
        self.mini_tableaux = self.generate_mini_tableaux(tableau);
    }


    pub(crate) fn set_tie_warning(&mut self, value: bool) {
        self.tie_warning = value;
    }


    /// Override FRed options after the initial computation.
    ///
    /// Called by format functions to apply user-specified argumentation options.
    pub(crate) fn apply_fred_options(
        &mut self,
        tableau: &Tableau,
        opts: &crate::FredOptions,
    ) {
        if !opts.include_fred {
            self.fred_result = None;
            self.mini_tableaux = Vec::new();
            return;
        }

        // Re-run FRed if options differ from the default (SB, no verbose).
        // Default was computed in compute_extra_analyses as run_fred(false).
        if opts.use_mib || opts.show_details {
            self.fred_result = Some(tableau.run_fred_verbose(opts.use_mib, opts.show_details));
        }

        if !opts.include_mini_tableaux {
            self.mini_tableaux = Vec::new();
        }
    }


    /// Generate mini-tableaux showing simplified ranking arguments
    pub(crate) fn generate_mini_tableaux(&self, tableau: &Tableau) -> Vec<MiniTableau> {
        let mut mini_tableaux = Vec::new();

        for (form_idx, form) in tableau.forms.iter().enumerate() {
            // Find the winner
            let winner_idx = form.winner_index();

            let winner = &form.candidates[winner_idx];

            // Check each loser
            for &loser_idx in &form.rival_indices() {
                let loser = &form.candidates[loser_idx];

                // Count constraints preferring each candidate
                let mut winner_preferring = Vec::new();
                let mut loser_preferring = Vec::new();
                let mut included_constraints = Vec::new();

                for c_idx in 0..tableau.constraints.len() {
                    let w_viol = winner.violations[c_idx];
                    let l_viol = loser.violations[c_idx];

                    // Include column if either candidate violates
                    if w_viol == 0 && l_viol == 0 {
                        continue;
                    }

                    included_constraints.push(c_idx);

                    if w_viol < l_viol {
                        winner_preferring.push(c_idx);
                    } else if l_viol < w_viol {
                        loser_preferring.push(c_idx);
                    }
                }

                // Include if exactly one winner-preferring and at least one loser-preferring
                if winner_preferring.len() == 1 && !loser_preferring.is_empty() {
                    mini_tableaux.push(MiniTableau {
                        form_index: form_idx,
                        winner_index: winner_idx,
                        loser_index: loser_idx,
                        included_constraints,
                    });
                }
            }
        }

        mini_tableaux
    }


    /// Returns constraint indices reordered by stratum, matching VB6's exact
    /// `PrintTableaux.bas:SortTheConstraints` algorithm.
    ///
    /// VB6 uses an O(n²) selection-sort that swaps whenever an inner element has
    /// a strictly smaller stratum than the current outer element. This is **not**
    /// a stable sort — equal-stratum constraints can end up in a different relative
    /// order than they appear in the input file (see task
    /// `conformance-ilokano-constraint-order.md`).
    pub(crate) fn sorted_constraint_indices(&self, num_constraints: usize) -> Vec<usize> {
        let mut indices: Vec<usize> = (0..num_constraints).collect();
        self.vb6_sort_constraint_slice(&mut indices);
        indices
    }


    /// Sort a slice of global constraint indices in-place using VB6's unstable exchange sort
    /// (stratum ascending). Equivalent to VB6's `SortTheConstraints`.
    pub(crate) fn vb6_sort_constraint_slice(&self, indices: &mut [usize]) {
        let stratum_of = |c: &usize| self.constraint_strata.get(*c).copied().unwrap_or(usize::MAX);
        crate::vb6::sort::exchange_sort_by(indices, |a, b| stratum_of(a) < stratum_of(b));
    }


    /// Returns candidate indices sorted for tableau display: winner first (index 0),
    /// followed by rivals in harmony order (fewer violations through sorted constraints).
    ///
    /// Matches VB6's `PrintTableaux.bas:SortTheCandidates` behaviour.
    pub(crate) fn sorted_candidate_indices(
        &self,
        form: &crate::tableau::InputForm,
        sorted_constraints: &[usize],
    ) -> Vec<usize> {
        let winner_idx = form.winner_index();

        let mut rival_indices: Vec<usize> = form.rival_indices();

        rival_indices.sort_by(|&a, &b| {
            for &c_idx in sorted_constraints {
                let va = form.candidates[a].violations[c_idx];
                let vb = form.candidates[b].violations[c_idx];
                match va.cmp(&vb) {
                    std::cmp::Ordering::Less => return std::cmp::Ordering::Less,
                    std::cmp::Ordering::Greater => return std::cmp::Ordering::Greater,
                    std::cmp::Ordering::Equal => continue,
                }
            }
            std::cmp::Ordering::Equal
        });

        let mut result = Vec::with_capacity(form.candidates.len());
        result.push(winner_idx);
        result.extend(rival_indices);
        result
    }


    /// Check if mass deletion of unnecessary constraints still allows RCD to succeed
    pub(crate) fn check_mass_deletion(&self, tableau: &Tableau, apriori: &[Vec<bool>]) -> bool {
        use crate::tableau::{InputForm, Candidate};

        // Create a modified tableau with all unnecessary constraints removed
        let forms = tableau.forms.iter().map(|form| {
            let candidates = form.candidates.iter().map(|cand| {
                let mut violations = cand.violations.clone();
                for (c_idx, necessity) in self.constraint_necessity.iter().enumerate() {
                    if *necessity != ConstraintNecessity::Necessary {
                        violations[c_idx] = 0;
                    }
                }
                Candidate {
                    form: cand.form.clone(),
                    frequency: cand.frequency,
                    violations,
                }
            }).collect();

            InputForm {
                input: form.input.clone(),
                candidates,
            }
        }).collect();

        let modified_tableau = Tableau {
            constraints: tableau.constraints.clone(),
            forms,
        };

        // Run RCD on modified tableau (without computing extra analyses to avoid recursion)
        let test_result = modified_tableau.run_rcd_internal(false, apriori);
        test_result.success
    }


    /// Find all minimal-pair ranking arguments.
    ///
    /// Returns `evidence[higher][lower]` = list of (form, rival) pairs that prove
    /// constraint `higher` must dominate constraint `lower` via a true minimal pair.
    /// Matches VB6 `LookForMinimalPairs` logic.
    #[allow(clippy::needless_range_loop)] // bidirectional indexing into evidence[higher][lower]
    pub(crate) fn find_minimal_pair_evidence(tableau: &Tableau) -> Vec<Vec<Vec<MinimalPairEvidence>>> {
        let nc = tableau.constraints.len();
        let mut evidence: Vec<Vec<Vec<MinimalPairEvidence>>> =
            (0..nc).map(|_| (0..nc).map(|_| Vec::new()).collect()).collect();

        for higher in 0..nc {
            for lower in 0..nc {
                if higher == lower {
                    continue;
                }
                for (form_idx, form) in tableau.forms.iter().enumerate() {
                    let winner_idx = form.winner_index();
                    let winner = &form.candidates[winner_idx];

                    for (cand_idx, rival) in form.candidates.iter().enumerate() {
                        if cand_idx == winner_idx {
                            continue;
                        }
                        // Check: rival violates `higher` more than winner,
                        //        winner violates `lower` more than rival
                        if rival.violations[higher] <= winner.violations[higher] {
                            continue;
                        }
                        if rival.violations[lower] >= winner.violations[lower] {
                            continue;
                        }
                        // Check all other constraints are identical
                        let is_minimal = (0..nc).all(|c| {
                            c == higher || c == lower
                                || winner.violations[c] == rival.violations[c]
                        });
                        if is_minimal && evidence[higher][lower].len() < 5 {
                            evidence[higher][lower].push(MinimalPairEvidence {
                                form_idx,
                                rival_idx: cand_idx,
                            });
                        }
                    }
                }
            }
        }
        evidence
    }


    /// Compute the filtered set of forms, rivals, and constraints for diagnostic tableaux.
    ///
    /// Mirrors VB6 `PrepareDiagnosticTableaux` filtering logic:
    /// 1. Exclude rivals eliminated by constraints ranked before the final stratum.
    /// 2. Exclude rivals not preferred by any constraint in the final stratum.
    /// 3. Include only forms that have surviving rivals.
    /// 4. Include only constraints in the final stratum that distinguish winners from losers.
    pub(crate) fn compute_diagnostic_filter(&self, tableau: &Tableau) -> Vec<DiagnosticEntry> {
        let nc = tableau.constraints.len();
        let last_stratum = self.num_strata;

        // Step 1: For each form/rival, check if any ranked constraint (stratum < last)
        // eliminates the rival (rival violates it more than winner).
        let mut rival_ok: Vec<Vec<bool>> = tableau.forms.iter().map(|form| {
            let wi = form.winner_index();
            form.candidates.iter().enumerate().map(|(cand_idx, rival)| {
                if cand_idx == wi { return false; } // Not a rival
                // Check: no ranked constraint eliminates this rival
                !(0..nc).any(|c| {
                    self.constraint_strata[c] < last_stratum
                        && self.constraint_strata[c] > 0
                        && rival.violations[c] > form.candidates[wi].violations[c]
                })
            }).collect()
        }).collect();

        // Step 2: Among surviving rivals, keep only those preferred by at least one
        // constraint in the final stratum.
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            let winner_idx = form.winner_index();
            let winner = &form.candidates[winner_idx];
            for (cand_idx, rival) in form.candidates.iter().enumerate() {
                if !rival_ok[form_idx][cand_idx] {
                    continue;
                }
                let preferred_by_any = (0..nc).any(|c| {
                    self.constraint_strata[c] == last_stratum
                        && winner.violations[c] > rival.violations[c]
                });
                if !preferred_by_any {
                    rival_ok[form_idx][cand_idx] = false;
                }
            }
        }

        // Step 3: Determine which forms have surviving rivals.
        let form_ok: Vec<bool> = rival_ok.iter().map(|rivals| rivals.iter().any(|&ok| ok)).collect();

        // Step 4: Determine which constraints in the final stratum distinguish any
        // winner/rival pair among the relevant data.
        let mut constraint_ok = vec![false; nc];
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            if !form_ok[form_idx] {
                continue;
            }
            let winner_idx = form.winner_index();
            let winner = &form.candidates[winner_idx];
            for (cand_idx, rival) in form.candidates.iter().enumerate() {
                if !rival_ok[form_idx][cand_idx] {
                    continue;
                }
                for (c, ok) in constraint_ok.iter_mut().enumerate() {
                    if self.constraint_strata[c] == last_stratum
                        && winner.violations[c] != rival.violations[c]
                    {
                        *ok = true;
                    }
                }
            }
        }

        let constraint_indices: Vec<usize> = (0..nc).filter(|&c| constraint_ok[c]).collect();

        // Build entries
        let mut entries = Vec::new();
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            if !form_ok[form_idx] {
                continue;
            }
            let winner_idx = form.winner_index();
            let rival_indices: Vec<usize> = (0..form.candidates.len())
                .filter(|&ci| rival_ok[form_idx][ci])
                .collect();
            entries.push(DiagnosticEntry {
                form_idx,
                winner_idx,
                rival_indices,
                constraint_indices: constraint_indices.clone(),
            });
        }
        entries
    }

}

impl Tableau {
    /// Compute constraint necessity for each constraint
    pub(crate) fn compute_constraint_necessity(&self, rcd_result: &RCDResult, apriori: &[Vec<bool>]) -> Vec<ConstraintNecessity> {
        let mut necessity = vec![ConstraintNecessity::Necessary; self.constraints.len()];

        // Only analyze if RCD succeeded
        if !rcd_result.success {
            return necessity;
        }

        for (c_idx, nec) in necessity.iter_mut().enumerate() {
            // Test if constraint is necessary
            if !self.is_constraint_necessary(c_idx, apriori) {
                // Constraint is unnecessary - check if violated by any winner
                if self.is_violated_by_winner(c_idx) {
                    *nec = ConstraintNecessity::UnnecessaryButShownForFaithfulness;
                } else {
                    *nec = ConstraintNecessity::CompletelyUnnecessary;
                }
            }
        }

        necessity
    }

    /// Test if a constraint is necessary by running RCD without it.
    ///
    /// Mirrors VB6's `FindUnnecessaryConstraints`:
    /// 1. First check if removing this constraint makes any winner-rival pair
    ///    identical (same violations on all constraints). If so, the constraint
    ///    is necessary and we skip the RCD check (VB6 lines 5942–5957).
    /// 2. Otherwise, run RCD without the constraint; if RCD fails the constraint
    ///    is necessary.
    pub(crate) fn is_constraint_necessary(&self, constraint_idx: usize, apriori: &[Vec<bool>]) -> bool {
        let nc = self.constraints.len();

        // Step 1: check for any winner-rival pair that becomes identical after zeroing
        for form in &self.forms {
            let winner = &form.candidates[form.winner_index()];
            for rival in form.rival_indices().into_iter().map(|i| &form.candidates[i]) {
                let identical = (0..nc).all(|c_idx| {
                    let w_v = if c_idx == constraint_idx { 0 } else { winner.violations[c_idx] };
                    let r_v = if c_idx == constraint_idx { 0 } else { rival.violations[c_idx] };
                    w_v == r_v
                });
                if identical {
                    return true;
                }
            }
        }

        // Step 2: run RCD without the constraint
        let modified_tableau = self.clone_with_constraint_removed(constraint_idx);
        let test_result = modified_tableau.run_rcd_internal(false, apriori);
        !test_result.success
    }

    /// Check if any winner violates this constraint
    pub(crate) fn is_violated_by_winner(&self, constraint_idx: usize) -> bool {
        for form in &self.forms {
            if form.candidates[form.winner_index()].violations[constraint_idx] > 0 {
                    return true;
                }
        }
        false
    }

    /// Clone the tableau with a constraint's violations set to zero
    pub(crate) fn clone_with_constraint_removed(&self, constraint_idx: usize) -> Tableau {
        use crate::tableau::{InputForm, Candidate};

        let forms = self.forms.iter().map(|form| {
            let candidates = form.candidates.iter().map(|cand| {
                let mut violations = cand.violations.clone();
                violations[constraint_idx] = 0;
                Candidate {
                    form: cand.form.clone(),
                    frequency: cand.frequency,
                    violations,
                }
            }).collect();

            InputForm {
                input: form.input.clone(),
                candidates,
            }
        }).collect();

        Tableau {
            constraints: self.constraints.clone(),
            forms,
        }
    }
}
