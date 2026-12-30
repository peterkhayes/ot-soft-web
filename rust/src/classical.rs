//! Computation shared by RCD, BCD and LFCD: the `RCDResult` type, constraint
//! necessity, FRed option handling, mini-tableau selection, minimal-pair and
//! diagnostic evidence, and VB6-style constraint/candidate sorting.
//!
//! Report formatting for this data lives in `output/classical_text.rs` and
//! `output/classical_html.rs`.

use crate::error::OtError;
use crate::fred::FRedResult;
use crate::tableau::{Candidate, InputForm, Tableau};
use crate::winners;
use wasm_bindgen::prelude::*;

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

/// `NumberOfRankingArguments < 5`: VB6 stores the first four minimal pairs of a ranking; later
/// ones are counted but dropped (`Main.frm:6560`).
const MINIMAL_PAIRS_STORED: usize = 4;
/// Slots per ranking in `MinimalPairEvidence(.., 5, 2)`; slot 5 is never filled, so reading it
/// gives form 0 (`Main.frm:6603`).
const MINIMAL_PAIR_SLOTS: usize = 5;

/// One minimal pair as the diagnostics list it. `evidence` is `None` for a slot VB6 never filled
/// (it reads form 0 and prints empty strings); `show_derivation` is false where VB6 skips the
/// derivation line but still prints the mini-tableau.
#[derive(Clone, Copy)]
pub(crate) struct ContradictionArgument {
    pub(crate) evidence: Option<MinimalPairEvidence>,
    pub(crate) show_derivation: bool,
}

/// The minimal pairs found for every ordered constraint pair (VB6 `MinimalPairEvidence` and
/// `NumberOfRankingArguments`).
pub(crate) struct MinimalPairs {
    /// `counts[higher][lower]`: how many minimal pairs show that `higher` must dominate `lower`.
    counts: Vec<Vec<usize>>,
    /// The (at most four) stored pairs.
    stored: Vec<Vec<Vec<MinimalPairEvidence>>>,
}

impl MinimalPairs {
    /// A winner-rival pair is a minimal pair for `higher >> lower` if the rival violates `higher`
    /// more, the winner violates `lower` more, and they are otherwise identical.
    #[allow(clippy::needless_range_loop)] // bidirectional indexing into [higher][lower]
    fn find(tableau: &Tableau) -> Self {
        let nc = tableau.constraints.len();
        let mut counts = vec![vec![0usize; nc]; nc];
        let mut stored: Vec<Vec<Vec<MinimalPairEvidence>>> = (0..nc)
            .map(|_| (0..nc).map(|_| Vec::new()).collect())
            .collect();
        for higher in 0..nc {
            for lower in (0..nc).filter(|&l| l != higher) {
                for (form_idx, form) in tableau.forms.iter().enumerate() {
                    let winner_idx = form.winner_index();
                    let winner = &form.candidates[winner_idx];
                    for (rival_idx, rival) in form.candidates.iter().enumerate() {
                        if rival_idx == winner_idx
                            || rival.violations[higher] <= winner.violations[higher]
                            || rival.violations[lower] >= winner.violations[lower]
                        {
                            continue;
                        }
                        let is_minimal = (0..nc).all(|c| {
                            c == higher || c == lower || winner.violations[c] == rival.violations[c]
                        });
                        if is_minimal {
                            counts[higher][lower] += 1;
                            if counts[higher][lower] <= MINIMAL_PAIRS_STORED {
                                stored[higher][lower].push(MinimalPairEvidence {
                                    form_idx,
                                    rival_idx,
                                });
                            }
                        }
                    }
                }
            }
        }
        MinimalPairs { counts, stored }
    }

    /// Constraint pairs `(outer, inner)`, `outer < inner`, that need contradictory rankings.
    pub(crate) fn contradictions(&self) -> Vec<(usize, usize)> {
        let nc = self.counts.len();
        (0..nc)
            .flat_map(|outer| ((outer + 1)..nc).map(move |inner| (outer, inner)))
            .filter(|&(outer, inner)| {
                self.counts[outer][inner] > 0 && self.counts[inner][outer] > 0
            })
            .collect()
    }

    /// The pairs listed under "`higher >> lower` is needed, because".
    ///
    /// In the first direction VB6 loops over every counted pair, but prints the derivation only
    /// for the first five (`Main.frm:6595`) while the mini-tableau call (outside that `If`) reuses
    /// the stale slot-5 indices. The second direction has no such guard.
    pub(crate) fn arguments(
        &self,
        higher: usize,
        lower: usize,
        first_direction: bool,
    ) -> Vec<ContradictionArgument> {
        let count = self.counts[higher][lower];
        let listed = if first_direction {
            count
        } else {
            count.min(MINIMAL_PAIR_SLOTS)
        };
        (1..=listed)
            .map(|k| ContradictionArgument {
                evidence: self.stored[higher][lower].get(k - 1).copied(),
                show_derivation: !first_direction || k <= MINIMAL_PAIR_SLOTS,
            })
            .collect()
    }

    /// The second direction of a contradiction indexes `MinimalPairEvidence` by the running
    /// count with no guard, so six or more pairs run off the 5-slot array (`Main.frm:6618`:
    /// subscript out of range).
    pub(crate) fn check_no_overflow(&self, tableau: &Tableau) -> Result<(), OtError> {
        for (outer, inner) in self.contradictions() {
            let count = self.counts[inner][outer];
            if count > MINIMAL_PAIR_SLOTS {
                return Err(OtError::MinimalPairsOverflow {
                    higher: tableau.constraints[inner].full_name(),
                    lower: tableau.constraints[outer].full_name(),
                    count,
                });
            }
        }
        Ok(())
    }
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
    pub(crate) constraint_necessity: Vec<ConstraintNecessity>,
    /// FRed ranking-argumentation result (not exposed to WASM)
    pub(crate) fred_result: Option<FRedResult>,
    /// Mini-tableaux for ranking arguments; `None` when not requested (not exposed to WASM)
    pub(crate) mini_tableaux: Option<Vec<MiniTableau>>,
    /// VB6 MsgBox texts for this run, in the order VB6 shows them (see [`RCDResult::warnings`]).
    pub(crate) warnings: Vec<String>,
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

    /// The MsgBoxes VB6 shows for this run, in order: the multiple-winners caution
    /// (`CheckChoiceOfAlgorithm`, before ranking; the port always continues) and the BCD
    /// tied-subsets caution (`BCD.bas:771`). They are UI warnings, not report text.
    pub fn warnings(&self) -> Vec<String> {
        self.warnings.clone()
    }
}

impl RCDResult {
    /// VB6 RCD/LFCD failure: constraints still unranked (stratum 0) are put in the
    /// pseudo-stratum `stratum` (RecursiveConstraintDemotion.bas:229-241), so diagnostics treat
    /// them as the problematic last stratum.
    pub(crate) fn assign_pseudo_stratum(constraint_strata: &mut [usize], stratum: usize) {
        for s in constraint_strata.iter_mut().filter(|s| **s == 0) {
            *s = stratum;
        }
    }

    /// Create a new RCDResult (used by BCD to construct results)
    pub(crate) fn new(constraint_strata: Vec<usize>, num_strata: usize, success: bool) -> Self {
        RCDResult {
            constraint_strata,
            num_strata,
            success,
            constraint_necessity: Vec::new(),
            fred_result: None,
            mini_tableaux: None,
            warnings: Vec::new(),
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
        // None of this is part of VB6's "HowIRanked" file, so it stays out of the log.
        crate::log::suppressed(|| {
            self.constraint_necessity = tableau.compute_constraint_necessity(self, apriori);
            self.fred_result = Some(if apriori.is_empty() || !include_apriori_in_fred {
                tableau.run_fred(false)
            } else {
                tableau.run_fred_with_apriori(false, apriori)
            });
        });
        self.mini_tableaux = Some(self.generate_mini_tableaux(tableau));
    }

    /// Append the MsgBox VB6 shows when it gives up on the a priori rankings file (read inside
    /// the algorithm, so after the multiple-winners caution, which is prepended later).
    pub(crate) fn with_apriori_warnings(mut self, warnings: Vec<String>) -> Self {
        self.warnings.extend(warnings);
        self
    }

    /// Prepend the multiple-winners caution VB6 shows before any classical ranking.
    pub(crate) fn with_multiple_winners_caution(mut self, tableau: &Tableau) -> Self {
        let view = crate::winners::deduce_winners(tableau);
        if let Some(caution) = crate::winners::multiple_winners_caution(&view) {
            self.warnings.insert(0, caution);
        }
        self
    }

    /// Override FRed options after the initial computation.
    ///
    /// Called by format functions to apply user-specified argumentation options.
    /// `apriori` are the a priori ERCs fed to FRed (Fred.bas:162); pass `&[]` for
    /// algorithms that do not include them.
    pub(crate) fn apply_fred_options(
        &mut self,
        tableau: &Tableau,
        apriori: &[Vec<bool>],
        opts: &crate::FredOptions,
    ) {
        if !opts.include_fred {
            self.fred_result = None;
            self.mini_tableaux = None;
            return;
        }

        // Re-run FRed if options differ from the default (SB, no verbose).
        // Default was computed in compute_extra_analyses as run_fred(false).
        if opts.use_mib || opts.show_details {
            self.fred_result = Some(crate::log::suppressed(|| {
                tableau.run_fred_with_apriori_verbose(opts.use_mib, apriori, opts.show_details)
            }));
        }

        if !opts.include_mini_tableaux {
            self.mini_tableaux = None;
        }
    }

    /// The mini-tableaux to print: only when FRed ran past `FormTheOriginalERCs` (Fred.bas:116
    /// calls `PrepareMiniTableaux` after `ReportResults`) and mini-tableaux were requested.
    pub(crate) fn mini_tableaux_to_print(&self) -> Option<&[MiniTableau]> {
        let fred = self.fred_result.as_ref()?;
        if fred.abort.is_some() {
            return None;
        }
        self.mini_tableaux.as_deref()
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
        let stratum_of = |c: &usize| {
            self.constraint_strata
                .get(*c)
                .copied()
                .unwrap_or(usize::MAX)
        };
        crate::vb6::sort::exchange_sort_by(indices, |a, b| stratum_of(a) < stratum_of(b));
    }

    /// Returns candidate indices sorted for tableau display: winner first (index 0),
    /// followed by rivals, with `sort_by_harmony` in harmony order (fewer violations through
    /// sorted constraints), else in file order.
    ///
    /// Matches VB6's `PrintTableaux.bas:SortTheCandidates` behaviour.
    pub(crate) fn sorted_candidate_indices(
        &self,
        form: &crate::tableau::InputForm,
        sorted_constraints: &[usize],
        sort_by_harmony: bool,
    ) -> Vec<usize> {
        let winner_idx = form.winner_index();

        let mut rival_indices: Vec<usize> = form.rival_indices();

        if sort_by_harmony {
            crate::vb6::sort::exchange_sort_by(&mut rival_indices, |&a, &b| {
                crate::vb6::sort::lexicographically_before(
                    sorted_constraints
                        .iter()
                        .map(|&c| form.candidates[a].violations[c]),
                    sorted_constraints
                        .iter()
                        .map(|&c| form.candidates[b].violations[c]),
                )
            });
        }

        let mut result = Vec::with_capacity(form.candidates.len());
        result.push(winner_idx);
        result.extend(rival_indices);
        result
    }

    /// Check if mass deletion of unnecessary constraints still allows RCD to succeed.
    ///
    /// Mirrors VB6 `FindUnnecessaryConstraints` (Main.frm:5995-6024): zero out every
    /// constraint not marked `Necessary`; if a winner and rival then become identical,
    /// mass deletion is impossible (6010-6024); otherwise the result is whether RCD
    /// (with a priori rankings if active) converges on the remainder.
    pub(crate) fn check_mass_deletion(&self, tableau: &Tableau, apriori: &[Vec<bool>]) -> bool {
        let modified_tableau = tableau.clone_with_constraints_zeroed(|c_idx| {
            self.constraint_necessity[c_idx] != ConstraintNecessity::Necessary
        });
        if modified_tableau.has_identical_winner_rival_pair() {
            return false;
        }
        crate::log::suppressed(|| modified_tableau.run_rcd_internal(false, apriori).success)
    }

    /// Find all minimal-pair ranking arguments (VB6 `LookForMinimalPairs`, `Main.frm:6481`).
    pub(crate) fn find_minimal_pair_evidence(tableau: &Tableau) -> MinimalPairs {
        MinimalPairs::find(tableau)
    }

    /// The `OtError` for diagnostics that would crash VB6, or `Ok` when the report can be
    /// formatted. Call before formatting a failed run when diagnostics are requested.
    pub(crate) fn check_diagnostics(
        &self,
        tableau: &Tableau,
        diagnostics: bool,
    ) -> Result<(), OtError> {
        // A problem with the constraint set skips the diagnostics altogether (`SkipHooeyPoint`).
        if self.success || !diagnostics || !winners::find_subset_problems(tableau).is_empty() {
            return Ok(());
        }
        MinimalPairs::find(tableau).check_no_overflow(tableau)
    }

    /// Compute the filtered set of forms, rivals, and constraints for diagnostic tableaux.
    ///
    /// Mirrors VB6 `PrepareDiagnosticTableaux` filtering logic (Main.frm:6957-7020):
    /// 1. Exclude rivals eliminated by constraints ranked before the final stratum. As in VB6
    ///    (Main.frm:6962) "before" means `stratum < NumberOfStrata`, which includes stratum 0,
    ///    so after a BCD failure (unranked constraints stay at 0) every rival that some
    ///    unranked constraint disfavors is dropped.
    /// 2. Exclude rivals not preferred by any constraint in the final stratum.
    /// 3. Include only forms that have surviving rivals.
    /// 4. Include only constraints in the final stratum that distinguish winners from losers.
    pub(crate) fn compute_diagnostic_filter(&self, tableau: &Tableau) -> Vec<DiagnosticEntry> {
        let nc = tableau.constraints.len();
        let last_stratum = self.num_strata;

        // Step 1: For each form/rival, check if any ranked constraint (stratum < last)
        // eliminates the rival (rival violates it more than winner).
        let mut rival_ok: Vec<Vec<bool>> = tableau
            .forms
            .iter()
            .map(|form| {
                let wi = form.winner_index();
                form.candidates
                    .iter()
                    .enumerate()
                    .map(|(cand_idx, rival)| {
                        if cand_idx == wi {
                            return false;
                        } // Not a rival
                        // Check: no ranked constraint eliminates this rival
                        !(0..nc).any(|c| {
                            self.constraint_strata[c] < last_stratum
                                && rival.violations[c] > form.candidates[wi].violations[c]
                        })
                    })
                    .collect()
            })
            .collect();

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
        let form_ok: Vec<bool> = rival_ok
            .iter()
            .map(|rivals| rivals.iter().any(|&ok| ok))
            .collect();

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

    /// Whether a report with diagnostics on ends in diagnostic tableaux: the ranking failed for a
    /// reason minimal pairs don't show.
    pub(crate) fn prints_diagnostic_tableaux(&self, tableau: &Tableau) -> bool {
        !self.success
            && crate::winners::find_subset_problems(tableau).is_empty()
            && Self::find_minimal_pair_evidence(tableau)
                .contradictions()
                .is_empty()
    }

    /// Build the tableau VB6 `PrepareDiagnosticTableaux` hands to `PrintTableaux`
    /// (Main.frm:7022-7086): only the surviving forms, winner plus surviving rivals, and the
    /// surviving constraints, all in a single stratum (`SentStratum = 1`). Returns the
    /// filtered tableau with the matching one-stratum result, so the standard tableau
    /// printers can render it. The winner comes first and carries the only positive frequency.
    pub(crate) fn diagnostic_subtableau(&self, tableau: &Tableau) -> (Tableau, RCDResult) {
        let entries = self.compute_diagnostic_filter(tableau);
        let constraint_indices: Vec<usize> = entries
            .first()
            .map(|e| e.constraint_indices.clone())
            .unwrap_or_default();
        let constraints = constraint_indices
            .iter()
            .map(|&c| tableau.constraints[c].clone())
            .collect();
        let forms = entries
            .iter()
            .map(|entry| {
                restricted_form(
                    &tableau.forms[entry.form_idx],
                    entry.winner_idx,
                    &entry.rival_indices,
                    &constraint_indices,
                )
            })
            .collect();
        let result = RCDResult::new(vec![1; constraint_indices.len()], 1, true);
        (Tableau { constraints, forms }, result)
    }

    /// Build the one-form tableau `Fred.bas:PrepareMiniTableaux` hands to `PrintTableaux`: the
    /// winner, one rival and the constraints either violates, with their strata.
    pub(crate) fn mini_subtableau(
        &self,
        tableau: &Tableau,
        mini: &MiniTableau,
    ) -> (Tableau, RCDResult) {
        let included = &mini.included_constraints;
        let sub_tableau = Tableau {
            constraints: included
                .iter()
                .map(|&c| tableau.constraints[c].clone())
                .collect(),
            forms: vec![restricted_form(
                &tableau.forms[mini.form_index],
                mini.winner_index,
                &[mini.loser_index],
                included,
            )],
        };
        let strata = included
            .iter()
            .map(|&c| self.constraint_strata[c])
            .collect();
        (sub_tableau, RCDResult::new(strata, self.num_strata, true))
    }
}

/// A copy of `form` with only the given winner, rivals and constraints. The winner comes first
/// and carries the only positive frequency.
fn restricted_form(
    form: &InputForm,
    winner: usize,
    rivals: &[usize],
    constraints: &[usize],
) -> InputForm {
    let pick = |index: usize, frequency: f64| Candidate {
        form: form.candidates[index].form.clone(),
        frequency,
        violations: constraints
            .iter()
            .map(|&c| form.candidates[index].violations[c])
            .collect(),
    };
    InputForm {
        input: form.input.clone(),
        candidates: std::iter::once(pick(winner, 1.0))
            .chain(rivals.iter().map(|&r| pick(r, 0.0)))
            .collect(),
    }
}

impl Tableau {
    /// Compute constraint necessity for each constraint
    pub(crate) fn compute_constraint_necessity(
        &self,
        rcd_result: &RCDResult,
        apriori: &[Vec<bool>],
    ) -> Vec<ConstraintNecessity> {
        let mut necessity = vec![ConstraintNecessity::Necessary; self.constraints.len()];

        // Only analyze if RCD succeeded
        if !rcd_result.success {
            return necessity;
        }

        for (c_idx, nec) in necessity.iter_mut().enumerate() {
            // Test if constraint is necessary
            if !self.is_constraint_necessary(c_idx, apriori) {
                // Unnecessary: VB6 (Main.frm:6033) shows it for Faithfulness only, if winner-violated
                if self.constraints[c_idx].is_faithfulness() && self.is_violated_by_winner(c_idx) {
                    *nec = ConstraintNecessity::UnnecessaryButShownForFaithfulness;
                } else {
                    *nec = ConstraintNecessity::CompletelyUnnecessary;
                }
            }
        }

        necessity
    }

    /// Test if a constraint is necessary, mirroring VB6 `FindUnnecessaryConstraints`.
    ///
    /// 1. If zeroing the constraint makes any winner-rival pair identical, it is
    ///    necessary (Main.frm:5942-5957).
    /// 2. With a priori rankings active, VB6 writes the RCD verdict to
    ///    `TrulyNeeded(OuterConstraintIndex)` (Main.frm:5974-5977), an index never set
    ///    in this loop (always 0), so `TrulyNeeded(ConstraintUnderAssessment)` stays
    ///    False: the constraint counts as unnecessary. Reproduced deliberately.
    /// 3. Otherwise, run RCD without the constraint; if RCD fails it is necessary.
    pub(crate) fn is_constraint_necessary(
        &self,
        constraint_idx: usize,
        apriori: &[Vec<bool>],
    ) -> bool {
        let zeroed = self.clone_with_constraint_removed(constraint_idx);
        if zeroed.has_identical_winner_rival_pair() {
            return true;
        }
        if !apriori.is_empty() {
            return false;
        }
        !crate::log::suppressed(|| zeroed.run_rcd_internal(false, apriori).success)
    }

    /// True if some rival has exactly the winner's violations on every constraint
    /// (Main.frm:5942-5957, 6010-6024).
    pub(crate) fn has_identical_winner_rival_pair(&self) -> bool {
        self.forms.iter().any(|form| {
            let winner = &form.candidates[form.winner_index()];
            form.rival_indices()
                .into_iter()
                .any(|i| form.candidates[i].violations == winner.violations)
        })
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
        self.clone_with_constraints_zeroed(|c_idx| c_idx == constraint_idx)
    }

    /// Clone the tableau with the violations of every constraint selected by `zero` set to zero.
    pub(crate) fn clone_with_constraints_zeroed(&self, zero: impl Fn(usize) -> bool) -> Tableau {
        let mut cloned = Tableau {
            constraints: self.constraints.clone(),
            forms: self.forms.clone(),
        };
        for cand in cloned
            .forms
            .iter_mut()
            .flat_map(|f| f.candidates.iter_mut())
        {
            for (c_idx, v) in cand.violations.iter_mut().enumerate() {
                if zero(c_idx) {
                    *v = 0;
                }
            }
        }
        cloned
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn tableau(text: &str) -> Tableau {
        Tableau::parse(&text.replace('|', "\t")).expect("parse")
    }

    #[test]
    fn mass_deletion_fails_when_winner_and_rival_become_identical() {
        // Main.frm:6010-6024: each constraint is individually deletable, but not both.
        let t = tableau("|||C1|C2\n|||C1|C2\nin|w|1|0|0\n|l||1|1\n");
        let result = t.run_rcd();
        assert_eq!(
            result.constraint_necessity,
            vec![ConstraintNecessity::CompletelyUnnecessary; 2]
        );
        assert!(!result.check_mass_deletion(&t, &[]));
    }

    #[test]
    fn tied_rivals_follow_vb6_exchange_order() {
        // SortTheCandidates (PrintTableaux.bas:220-259): X[1,0], Y[1,0], Z[0,1] -> Z swaps with X
        // (outer 1), giving Z,Y,X. A stable sort would give Z,X,Y.
        let t = tableau("|||C1|C2\n|||C1|C2\nin|w|1|0|0\n|X||1|0\n|Y||1|0\n|Z||0|1\n");
        let result = t.run_rcd();
        let constraints = result.sorted_constraint_indices(2);
        let order = result.sorted_candidate_indices(&t.forms[0], &constraints, true);
        let names: Vec<&str> = order
            .iter()
            .map(|&i| t.forms[0].candidates[i].form.as_str())
            .collect();
        assert_eq!(names, vec!["w", "Z", "Y", "X"]);
    }

    #[test]
    fn faithfulness_label_requires_faithfulness_constraint() {
        // Main.frm:6033: markedness constraints are never "shown for Faithfulness".
        let t = tableau("|||*A|*B|*C\n|||*A|*B|*C\nin|w|1|1|0|0\n|l||0|1|1\n");
        let result = t.run_rcd();
        assert!(
            !result
                .constraint_necessity
                .contains(&ConstraintNecessity::UnnecessaryButShownForFaithfulness)
        );
    }
}
