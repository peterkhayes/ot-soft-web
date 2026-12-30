//! FRed (Fusional Reduction Algorithm)
//!
//! Implements Prince & Brasoveanu (2005) ranking-argumentation algorithm.
//! Computes a basis of Elementary Ranking Conditions (ERCs) that encapsulates
//! all ranking arguments supported by an OT dataset.
//!
//! VB6 keeps `Static CheckSet` ([`SendOnNovelty`]) and `mFailureFlag` across runs within a session.
//! Within one factorial typology report this is reproduced: a send-on set already checked for one
//! grammar is skipped for the next, whose arguments may then be incomplete. Separate runs start
//! fresh here, so goldens must come from fresh VB6 sessions.

use crate::tableau::Tableau;
use std::collections::HashSet;

// ─────────────────────────────────────────────────────────────────────────────
// ERC helpers
// ─────────────────────────────────────────────────────────────────────────────

#[derive(Debug, Clone, PartialEq)]
enum ErcStatus {
    Valid,
    Uninformative,
    Unsatisfiable,
    Duplicate,
}

fn erc_status(erc: &str) -> ErcStatus {
    let mut w = 0usize;
    let mut l = 0usize;
    for ch in erc.chars() {
        match ch {
            'W' => w += 1,
            'L' => l += 1,
            _ => {}
        }
    }
    if l == 0 {
        if w == 0 {
            ErcStatus::Duplicate
        } else {
            ErcStatus::Uninformative
        }
    } else if w == 0 {
        ErcStatus::Unsatisfiable
    } else {
        ErcStatus::Valid
    }
}

pub(crate) fn w_count(erc: &str) -> usize {
    erc.chars().filter(|&c| c == 'W').count()
}

fn l_count(erc: &str) -> usize {
    erc.chars().filter(|&c| c == 'L').count()
}

// ─────────────────────────────────────────────────────────────────────────────
// Fusion algebra
// ─────────────────────────────────────────────────────────────────────────────

/// Fuse a set of ERCs using the Prince & Brasoveanu algebra:
///   e ⊕ X = X,  W ⊕ W = W,  W ⊕ L = L,  L ⊕ X = L
fn fusion(ercs: &[&str], n: usize) -> String {
    let mut buf: Vec<char> = vec!['e'; n];
    for erc in ercs {
        let chars: Vec<char> = erc.chars().collect();
        for i in 0..n {
            match buf[i] {
                'e' => buf[i] = chars[i],
                'W' => {
                    if chars[i] == 'L' {
                        buf[i] = 'L';
                    }
                    // W ⊕ W = W, W ⊕ e = W → no change needed
                }
                'L' => {} // L ⊕ anything = L
                _ => {}
            }
        }
    }
    buf.into_iter().collect()
}

/// Compute the Fusion of the Total Information-Loss Residue.
///
/// For each constraint column: if the column has only W's and e's (no L),
/// with at least one W and one e, mark the ERCs with 'e' in that column.
/// Return the fusion of all marked ERCs.
fn fusion_of_total_residue(ercs: &[&str], n: usize) -> (String, Vec<usize>) {
    let mut include = vec![false; ercs.len()];
    let mut residue_indices: Vec<usize> = Vec::new();

    for col in 0..n {
        let mut has_l = false;
        let mut has_w = false;
        let mut has_e = false;

        for erc in ercs.iter() {
            match erc.chars().nth(col).unwrap_or('e') {
                'L' => {
                    has_l = true;
                    break;
                }
                'W' => has_w = true,
                _ => has_e = true,
            }
        }

        if !has_l && has_w && has_e {
            for (idx, erc) in ercs.iter().enumerate() {
                if erc.chars().nth(col).unwrap_or('e') == 'e' {
                    include[idx] = true;
                }
            }
        }
    }

    let residue: Vec<&str> = ercs
        .iter()
        .zip(include.iter())
        .enumerate()
        .filter(|&(_, (_, &inc))| inc)
        .map(|(i, (erc, _))| {
            residue_indices.push(i);
            *erc
        })
        .collect();

    if residue.is_empty() {
        (String::new(), residue_indices)
    } else {
        (fusion(&residue, n), residue_indices)
    }
}

/// Check if `erc1` entails `erc2` (Prince & Brasoveanu p. 13):
///   W entails only W
///   e entails W or e
///   L entails anything
fn entails(erc1: &str, erc2: &str) -> bool {
    for (c1, c2) in erc1.chars().zip(erc2.chars()) {
        match c1 {
            'W' => {
                if c2 != 'W' {
                    return false;
                }
            }
            'e' => {
                if c2 == 'L' {
                    return false;
                }
            }
            'L' => {} // L entails anything
            _ => {}
        }
    }
    true
}

/// Compute the Skeletal Basis: copy `fusion_str` but replace positions
/// where `residue` has 'L' with 'e'.
fn skeletal_basis(fusion_str: &str, residue: &str) -> String {
    if residue.is_empty() {
        return fusion_str.to_string();
    }
    fusion_str
        .chars()
        .zip(residue.chars())
        .map(|(f, r)| if r == 'L' { 'e' } else { f })
        .collect()
}

// ─────────────────────────────────────────────────────────────────────────────
// Trace of the search (what verbose FRed reports; rendered in `output/fred.rs`)
// ─────────────────────────────────────────────────────────────────────────────

/// Outcome of `EntailmentCheck` (Fred.bas:644-704), as far as it is reported.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum EntailmentOutcome {
    /// Null residue: no entailment relation, nothing reported.
    NullResidue,
    /// Skeletal Basis with no L left, so the ERC is not retained.
    SkeletalWithoutL { skeletal: String },
    /// Skeletal Basis with an L, so the ERC is retained.
    SkeletalWithL { skeletal: String, residue: String },
    /// Most Informative Basis: the residue entails the fusion.
    Entailed { fusion: String, residue: String },
    /// Most Informative Basis: the residue does not entail the fusion.
    NotEntailed { fusion: String, residue: String },
}

/// One step of the recursive search, in the order VB6 reports it when "Detailed arguments" is on.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum FredEvent {
    /// Arrival at a node of the search tree (Fred.bas:326-358): its location, the constraint
    /// whose column spawned it (number, abbreviation), the ERC set (shown below the top level
    /// only) and the fusion of that set.
    Node {
        path: String,
        from_constraint: Option<(usize, String)>,
        working_set: Option<Vec<String>>,
        fusion: String,
    },
    /// The fusion has an L and no W: unrankable (Fred.bas:361-374).
    FusedWithoutW,
    /// The fusion has no L: nothing to argue (Fred.bas:376-385). Reported even when not verbose.
    FusedWithoutL,
    /// The total information-loss residue (Fred.bas:388-406).
    Residue {
        ercs: Vec<String>,
        /// Size of the ERC set the residue was drawn from: with an empty residue, VB6's HTML
        /// table (`T`, sized by that set, never shrunk) has this many empty rows.
        working_count: usize,
        fusion: String,
    },
    Entailment(EntailmentOutcome),
    /// The fusion was kept (Fred.bas:414-425).
    Retained {
        fusion: String,
        null_residue: bool,
    },
    /// A send-on set that was already searched (Fred.bas:497-500).
    NotNovel {
        path: String,
    },
}

/// Why the search failed.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum FredFailure {
    /// The fusion has an L and no W (the constraints cannot be ranked).
    LWithoutW,
    /// The fusion has no L (any ranking works).
    NoL,
}

/// Why FRed stops before searching (`FormTheOriginalERCs` returns False, Fred.bas:185-259).
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum FredAbort {
    /// The rival harmonically bounds the winner (an ERC with an L and no W).
    Unsatisfiable {
        input: String,
        rival: String,
        winner: String,
    },
    /// The rival has the winner's exact violations (an ERC of all e's).
    DuplicateCandidates { rival: String, winner: String },
    /// No ERC survived the filters.
    NoLoserPreferred,
}

/// An ERC of the starting set with the evidence that justifies it.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct OriginalErc {
    pub(crate) erc: String,
    pub(crate) evidence: String,
}

// ─────────────────────────────────────────────────────────────────────────────
// Recursive state
// ─────────────────────────────────────────────────────────────────────────────

/// VB6 `Static CheckSet`: the send-on ERC sets (concatenated ERC strings) checked so far.
#[derive(Debug, Default)]
pub(crate) struct SendOnNovelty(HashSet<String>);

struct FRedState<'a> {
    num_constraints: usize,
    valhalla: Vec<String>,
    failure_kind: Option<FredFailure>,
    use_skeletal_basis: bool,
    visited: &'a mut SendOnNovelty,
    /// Record the verbose trace.
    verbose: bool,
    trace: Vec<FredEvent>,
    /// Constraint abbreviations for the trace.
    abbrevs: Vec<String>,
}

impl FRedState<'_> {
    /// Fred.bas `RecursiveRoutine`.
    fn recursive_routine(&mut self, ercs: &[&str], path: &str, from_constraint: usize) {
        let fus = fusion(ercs, self.num_constraints);
        if self.verbose {
            self.trace.push(FredEvent::Node {
                path: path.to_string(),
                from_constraint: (from_constraint > 0)
                    .then(|| (from_constraint, self.abbrevs[from_constraint - 1].clone())),
                working_set: (path != "1").then(|| ercs.iter().map(|e| e.to_string()).collect()),
                fusion: fus.clone(),
            });
        }

        // Failed fusion: L but no W (Fred.bas:361).
        if l_count(&fus) > 0 && w_count(&fus) == 0 {
            if self.verbose {
                self.trace.push(FredEvent::FusedWithoutW);
            }
            self.valhalla.push(fus);
            self.failure_kind = Some(FredFailure::LWithoutW);
            return;
        }

        // No L: any ranking works (Fred.bas:376). Reported even when not verbose.
        if l_count(&fus) == 0 {
            if self.verbose {
                self.trace.push(FredEvent::FusedWithoutL);
            }
            self.valhalla.push(fus);
            self.failure_kind = Some(FredFailure::NoL);
            return;
        }

        // Fusion of the total residue (Fred.bas:388-406).
        let (residue, residue_indices) = fusion_of_total_residue(ercs, self.num_constraints);
        if self.verbose {
            self.trace.push(FredEvent::Residue {
                ercs: residue_indices
                    .iter()
                    .map(|&i| ercs[i].to_string())
                    .collect(),
                working_count: ercs.len(),
                fusion: residue.clone(),
            });
        }

        // Entailment check (Fred.bas:408). "Success" here is failure of entailment.
        if !self.entailment_check(&residue, &fus) {
            if self.verbose {
                self.trace.push(FredEvent::Retained {
                    fusion: fus.clone(),
                    null_residue: residue.is_empty(),
                });
            }
            // In Skeletal Basis mode, store the skeletal version of the fusion.
            let final_erc = if self.use_skeletal_basis {
                skeletal_basis(&fus, &residue)
            } else {
                fus.clone()
            };
            // Repetitions are common in larger simulations (Fred.bas:430).
            if !self.valhalla.contains(&final_erc) {
                self.valhalla.push(final_erc);
            }
        }

        // Form the "send on" sets and recurse (Fred.bas:447-505).
        for col in 0..self.num_constraints {
            let mut has_l = false;
            let mut has_w = false;
            let mut has_e = false;
            for erc in ercs.iter() {
                match erc.chars().nth(col).unwrap_or('e') {
                    'L' => {
                        has_l = true;
                        break;
                    }
                    'W' => has_w = true,
                    _ => has_e = true,
                }
            }
            // Column qualifies: no L, at least one W and one e.
            if !has_l && has_w && has_e {
                let send_on: Vec<&str> = ercs
                    .iter()
                    .filter(|erc| erc.chars().nth(col).unwrap_or('e') == 'e')
                    .copied()
                    .collect();
                let send_path = format!("{}, {}", path, col + 1);
                // Novelty check on the concatenated send-on ERCs (Fred.bas:508, `NovelSendOnERCs`).
                if self.visited.0.insert(send_on.concat()) {
                    self.recursive_routine(&send_on, &send_path, col + 1);
                } else if self.verbose {
                    self.trace.push(FredEvent::NotNovel { path: send_path });
                }
                if self.failure_kind.is_some() {
                    return;
                }
            }
        }
    }

    /// Fred.bas `EntailmentCheck`. Returns true if entailed (the fusion is not kept).
    fn entailment_check(&mut self, residue: &str, fus: &str) -> bool {
        // Under any version of FReD a null residue means there is no entailment relation.
        if residue.is_empty() {
            if self.verbose {
                self.trace
                    .push(FredEvent::Entailment(EntailmentOutcome::NullResidue));
            }
            return false;
        }
        let (entailed, outcome) = if self.use_skeletal_basis {
            // Skeletal Basis: discard if the skeletal basis has no L (Brasoveanu and Prince 34-5).
            let skeletal = skeletal_basis(fus, residue);
            if l_count(&skeletal) == 0 {
                (true, EntailmentOutcome::SkeletalWithoutL { skeletal })
            } else {
                (
                    false,
                    EntailmentOutcome::SkeletalWithL {
                        skeletal,
                        residue: residue.to_string(),
                    },
                )
            }
        } else if entails(residue, fus) {
            (
                true,
                EntailmentOutcome::Entailed {
                    fusion: fus.to_string(),
                    residue: residue.to_string(),
                },
            )
        } else {
            (
                false,
                EntailmentOutcome::NotEntailed {
                    fusion: fus.to_string(),
                    residue: residue.to_string(),
                },
            )
        };
        if self.verbose {
            self.trace.push(FredEvent::Entailment(outcome));
        }
        entailed
    }
}

// ─────────────────────────────────────────────────────────────────────────────
// Public result type
// ─────────────────────────────────────────────────────────────────────────────

/// Result of running the FRed algorithm.
#[derive(Debug, Clone)]
pub struct FRedResult {
    /// The Valhalla: the final basis of ERCs.
    pub(crate) valhalla: Vec<String>,
    /// Whether the algorithm encountered an unrankable configuration.
    pub(crate) failure: bool,
    /// Whether Skeletal Basis mode was used (false = Most Informative Basis).
    pub(crate) use_skeletal_basis: bool,
    /// Constraint abbreviations for formatting ranking statements.
    pub(crate) constraint_abbrevs: Vec<String>,
    /// Whether "Detailed arguments" was requested (the trace below is recorded only then).
    pub(crate) verbose: bool,
    /// Set when FRed stopped before the search (`FormTheOriginalERCs` returned False).
    pub(crate) abort: Option<FredAbort>,
    /// How the search failed, if it did.
    pub(crate) failure_kind: Option<FredFailure>,
    /// The starting ERC set (shown when verbose).
    pub(crate) original_ercs: Vec<OriginalErc>,
    /// The recursive search, step by step (verbose only).
    pub(crate) trace: Vec<FredEvent>,
}

impl FRedResult {
    /// Result of a run that stopped before the search.
    fn aborted(abort: FredAbort, use_skeletal_basis: bool, abbrevs: Vec<String>) -> Self {
        FRedResult {
            valhalla: Vec::new(),
            failure: !matches!(abort, FredAbort::NoLoserPreferred),
            use_skeletal_basis,
            constraint_abbrevs: abbrevs,
            verbose: false,
            abort: Some(abort),
            failure_kind: None,
            original_ercs: Vec::new(),
            trace: Vec::new(),
        }
    }

    /// The ranking arguments in VB6 output order (`ReportResults`, Fred.bas:566-596): first
    /// those with exactly one W ("A >> B"), then those with several ("At least one of {...} >> B").
    pub(crate) fn ranking_groups(&self) -> (Vec<String>, Vec<String>) {
        let describe = |erc: &String| {
            format!(
                "{} >> {}",
                self.constraint_set_string(erc, 'W'),
                self.constraint_set_string(erc, 'L')
            )
        };
        let simple = self
            .valhalla
            .iter()
            .filter(|e| w_count(e) == 1)
            .map(describe)
            .collect();
        let messy = self
            .valhalla
            .iter()
            .filter(|e| w_count(e) > 1)
            .map(describe)
            .collect();
        (simple, messy)
    }

    /// All ranking arguments in VB6 output order.
    pub(crate) fn ranking_strings(&self) -> Vec<String> {
        let (simple, messy) = self.ranking_groups();
        simple.into_iter().chain(messy).collect()
    }

    /// Build a ranking-statement string for positions matching `criterion` in `erc`.
    ///
    /// Matches VB6's `ConstraintSetString`:
    ///   single match  → just the abbreviation
    ///   multiple W    → "At least one of { C1, C2 }"
    ///   multiple L    → "{ C1, C2 }"
    pub(crate) fn constraint_set_string(&self, erc: &str, criterion: char) -> String {
        let matching: Vec<&String> = erc
            .chars()
            .zip(&self.constraint_abbrevs)
            .filter(|(c, _)| *c == criterion)
            .map(|(_, abbrev)| abbrev)
            .collect();
        if let [only] = matching[..] {
            return only.clone();
        }
        // VB6 builds ", C1, C2" and takes `Mid(..., 2)`, keeping the space after the comma.
        let inner: String = matching.iter().map(|a| format!(", {a}")).collect();
        let inner = inner.get(1..).unwrap_or("");
        if criterion == 'L' {
            format!("{{{inner} }}")
        } else {
            format!("At least one of {{{inner} }}")
        }
    }
}

// ─────────────────────────────────────────────────────────────────────────────
// Tableau integration
// ─────────────────────────────────────────────────────────────────────────────

impl Tableau {
    /// Run FRed with optional Skeletal Basis or MIB mode.
    ///
    /// `use_mib = false` → Skeletal Basis (default in VB6)
    /// `use_mib = true`  → Most Informative Basis
    pub fn run_fred(&self, use_mib: bool) -> FRedResult {
        self.run_fred_with_apriori_verbose(use_mib, &[], false)
    }

    /// Run FRed with a priori rankings enforced as additional ERCs.
    pub fn run_fred_with_apriori(&self, use_mib: bool, apriori: &[Vec<bool>]) -> FRedResult {
        self.run_fred_with_apriori_verbose(use_mib, apriori, false)
    }

    /// Run FRed with verbose detail output.
    pub fn run_fred_verbose(&self, use_mib: bool, verbose: bool) -> FRedResult {
        self.run_fred_with_apriori_verbose(use_mib, &[], verbose)
    }

    /// Run FRed with a priori rankings and verbose output.
    pub fn run_fred_with_apriori_verbose(
        &self,
        use_mib: bool,
        apriori: &[Vec<bool>],
        verbose: bool,
    ) -> FRedResult {
        self.run_fred_in_session(use_mib, apriori, verbose, &mut SendOnNovelty::default())
    }

    /// The ERC (W/L/e per constraint) that a winner and a rival give rise to (Fred.bas:131-142).
    fn erc_of_pair(
        winner: &crate::tableau::Candidate,
        rival: &crate::tableau::Candidate,
    ) -> String {
        winner
            .violations
            .iter()
            .zip(&rival.violations)
            .map(|(w, r)| match (w - r).cmp(&0) {
                std::cmp::Ordering::Greater => 'L',
                std::cmp::Ordering::Equal => 'e',
                std::cmp::Ordering::Less => 'W',
            })
            .collect()
    }

    /// The ERC expressing "constraint `higher` dominates `lower`" (Fred.bas:76-90). VB6 tests
    /// `Case ConstraintIndex` before `Case InnerConstraintIndex`.
    fn apriori_erc(n: usize, higher: usize, lower: usize) -> String {
        (0..n)
            .map(|k| match k {
                k if k == higher => 'W',
                k if k == lower => 'L',
                _ => 'e',
            })
            .collect()
    }

    /// Fred.bas `Main` / `FormTheOriginalERCs`. `visited` carries over between the runs of one
    /// VB6 session.
    pub(crate) fn run_fred_in_session(
        &self,
        use_mib: bool,
        apriori: &[Vec<bool>],
        verbose: bool,
        visited: &mut SendOnNovelty,
    ) -> FRedResult {
        let n = self.constraints.len();
        let abbrevs: Vec<String> = self.constraints.iter().map(|c| c.abbrev()).collect();
        let use_skeletal_basis = !use_mib;
        let abort =
            |abort: FredAbort| FRedResult::aborted(abort, use_skeletal_basis, abbrevs.clone());

        // ── Step 1: build the original ERC set ────────────────────────────

        let mut originals: Vec<OriginalErc> = Vec::new();

        // A priori rankings first (Fred.bas:72-95).
        for (i, row) in apriori.iter().enumerate() {
            for (j, &ranked) in row.iter().enumerate() {
                if ranked {
                    originals.push(OriginalErc {
                        erc: Self::apriori_erc(n, i, j),
                        evidence: "(a priori ranking)".to_string(),
                    });
                }
            }
        }

        // Then the ERCs from winner-rival pairs (Fred.bas:127-182).
        for form in &self.forms {
            let winner = &form.candidates[form.winner_index()];
            for &rival_idx in &form.rival_indices() {
                let rival = &form.candidates[rival_idx];
                let erc = Self::erc_of_pair(winner, rival);
                match erc_status(&erc) {
                    ErcStatus::Uninformative => {}
                    ErcStatus::Unsatisfiable => {
                        crate::ot_log!("FRed FAILED: unsatisfiable ERC");
                        return abort(FredAbort::Unsatisfiable {
                            input: form.input.clone(),
                            rival: rival.form.clone(),
                            winner: winner.form.clone(),
                        });
                    }
                    ErcStatus::Duplicate => {
                        crate::ot_log!("FRed FAILED: rival duplicates the winner's violations");
                        return abort(FredAbort::DuplicateCandidates {
                            rival: rival.form.clone(),
                            winner: winner.form.clone(),
                        });
                    }
                    ErcStatus::Valid => {
                        // A repeated ERC adds to the evidence for the first one.
                        let pair = format!("{} >> {}", winner.form, rival.form);
                        match originals.iter_mut().find(|o| o.erc == erc) {
                            Some(existing) => existing.evidence.push_str(&format!(", {pair}")),
                            None => originals.push(OriginalErc {
                                erc,
                                evidence: format!("for /{}/, {pair}", form.input),
                            }),
                        }
                    }
                }
            }
        }

        let basis_name = if use_mib { "MIB" } else { "Skeletal Basis" };
        crate::ot_log!(
            "Starting FRed ({}) with {} constraints, {} ERCs",
            basis_name,
            n,
            originals.len()
        );

        // In some cases you get no informative ERCs at all (Fred.bas:262).
        if originals.is_empty() {
            crate::ot_log!("FRed DONE: no informative ERCs");
            return abort(FredAbort::NoLoserPreferred);
        }

        // ── Step 2: recursive search ───────────────────────────────────────

        let mut state = FRedState {
            num_constraints: n,
            valhalla: Vec::new(),
            failure_kind: None,
            use_skeletal_basis,
            visited,
            verbose,
            trace: Vec::new(),
            abbrevs: abbrevs.clone(),
        };
        let erc_refs: Vec<&str> = originals.iter().map(|o| o.erc.as_str()).collect();
        state.recursive_routine(&erc_refs, "1", 0);

        if state.failure_kind.is_some() {
            crate::ot_log!("FRed FAILED: inconsistent ERCs");
        } else {
            crate::ot_log!(
                "FRed DONE: {} fusional reduction(s) in Valhalla",
                state.valhalla.len()
            );
        }

        FRedResult {
            valhalla: state.valhalla,
            failure: state.failure_kind.is_some(),
            use_skeletal_basis,
            constraint_abbrevs: abbrevs,
            verbose,
            abort: None,
            failure_kind: state.failure_kind,
            original_ercs: originals,
            trace: state.trace,
        }
    }
}

// ─────────────────────────────────────────────────────────────────────────────
// Tests
// ─────────────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod tests {
    use super::*;
    use crate::output::text_print::SectionCounter;
    use crate::tableau::Tableau;

    fn load_tiny() -> String {
        std::fs::read_to_string("../examples/TinyIllustrativeFile.txt")
            .expect("Failed to load examples/TinyIllustrativeFile.txt")
    }

    #[test]
    fn test_fusion_basic() {
        // e ⊕ W = W, W ⊕ L = L, L ⊕ anything = L
        let ercs = ["WeeL", "eWLe"];
        let result = fusion(&ercs, 4);
        assert_eq!(result, "WWLL");

        let ercs2 = ["WeeL"];
        let result2 = fusion(&ercs2, 4);
        assert_eq!(result2, "WeeL");
    }

    #[test]
    fn test_skeletal_basis() {
        // Positions where residue='L' become 'e' in fusion.
        assert_eq!(skeletal_basis("WWLL", "WWLL"), "WWee");
        assert_eq!(skeletal_basis("eWLe", ""), "eWLe");
        assert_eq!(skeletal_basis("WeeL", ""), "WeeL");
    }

    #[test]
    fn test_entails() {
        // An ERC entails itself.
        assert!(entails("WeeL", "WeeL"));
        assert!(entails("eWLe", "eWLe"));

        // e does not entail L.
        assert!(!entails("eWLe", "WWLL")); // pos 4: e→L fails
        assert!(!entails("WeeL", "WWLL")); // pos 3: e→L fails

        // L entails anything.
        assert!(entails("L", "W"));
        assert!(entails("L", "e"));
        assert!(entails("L", "L"));
    }

    #[test]
    fn test_erc_status() {
        assert_eq!(erc_status("WeeL"), ErcStatus::Valid);
        assert_eq!(erc_status("eWLe"), ErcStatus::Valid);
        assert_eq!(erc_status("WWLL"), ErcStatus::Valid);
        assert_eq!(erc_status("Weee"), ErcStatus::Uninformative);
        assert_eq!(erc_status("eeLe"), ErcStatus::Unsatisfiable);
        assert_eq!(erc_status("eeee"), ErcStatus::Duplicate);
    }

    #[test]
    fn test_fred_tiny_example() {
        let text = load_tiny();
        let tableau = Tableau::parse(&text).expect("parse failed");
        let result = tableau.run_fred(false); // Skeletal Basis

        assert!(!result.failure, "FRed should not report failure");

        // Expected Valhalla for the tiny example: {"eWLe", "WeeL"}
        // (order may vary, so check by content)
        assert_eq!(result.valhalla.len(), 2, "Valhalla should have 2 ERCs");
        assert!(
            result.valhalla.contains(&"eWLe".to_string()),
            "Valhalla should contain eWLe"
        );
        assert!(
            result.valhalla.contains(&"WeeL".to_string()),
            "Valhalla should contain WeeL"
        );
    }

    /// FRed section text for a tableau, with a priori rankings off.
    fn fred_text(text: &str, use_mib: bool, verbose: bool) -> String {
        let tableau = Tableau::parse(text).expect("parse failed");
        tableau
            .run_fred_verbose(use_mib, verbose)
            .format_section_fred(&mut SectionCounter::starting_after(3))
    }

    #[test]
    fn test_no_loser_preferrer_message() {
        // The only rival is harmonically bounded by the winner: no ERC is informative.
        let text = fred_text("\t\t\tC1\n\t\t\tC1\nin\tw\t1\t0\n\tr\t0\t1\n", false, false);
        assert!(text.contains(
            "None of the constraints prefers a loser, so no ranking is possible or necessary.\n\n"
        ));
        assert!(!text.contains("The final rankings"));
    }

    #[test]
    fn test_unsatisfiable_and_duplicate_warnings() {
        let bounded = fred_text("\t\t\tC1\n\t\t\tC1\nin\tw\t1\t1\n\tr\t0\t0\n", false, false);
        assert!(
            bounded.contains(
                "Warning:  the constraints cannot be ranked because for input \n\
             /in/, the rival candidate [r] harmonically bounds the winning candidate \n[w].\n"
            ),
            "{bounded}"
        );
        // VB6 forgets the input form in this message; reproduced.
        let same = fred_text("\t\t\tC1\n\t\t\tC1\nin\tw\t1\t1\n\tr\t0\t1\n", false, false);
        assert!(same.contains("for input \n/, the rival candidate [r] has the exact same violations as the winning \ncandidate w.\n"), "{same}");
    }

    #[test]
    fn test_verbose_report_numbers_the_final_result_heading() {
        let text = load_tiny();
        let mut sections = SectionCounter::starting_after(3);
        let tableau = Tableau::parse(&text).unwrap();
        let out = tableau
            .run_fred_verbose(false, true)
            .format_section_fred(&mut sections);
        assert_eq!(sections.current(), 5);
        assert!(
            out.starts_with("\n4. Ranking Arguments, based on the Fusional Reduction Algorithm\n")
        );
        assert!(
            out.contains("\n5. Ranking argumentation:  Final result\n"),
            "{out}"
        );
        assert!(out.contains("   Fusion of this ERC set is:  "));
    }

    #[test]
    fn test_verbose_html_prints_erc_sets_as_tables_not_pre() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_fred_verbose(false, true);
        let mut html = String::new();
        let mut section = 3;
        crate::classical::RCDResult::fmt_html_fred(&mut html, &mut section, &result);
        assert!(!html.contains("<pre>"), "{html}");
        // Original ERCs (bold header), residue sets and the final two-column table.
        assert!(html.contains("<b>Index</b>"), "{html}");
        assert!(html.matches("<table>").count() >= 4, "{html}");
        assert!(html.contains("Fusion of this ERC set is:"), "{html}");
    }

    #[test]
    fn test_ranking_groups_put_single_w_first() {
        let tableau = Tableau::parse(&load_tiny()).unwrap();
        let result = tableau.run_fred(false);
        let (simple, messy) = result.ranking_groups();
        assert_eq!(result.ranking_strings(), [simple, messy].concat());
    }
}
