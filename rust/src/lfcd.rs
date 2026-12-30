//! Low Faithfulness Constraint Demotion (LFCD) algorithm
//!
//! LFCD extends RCD with a stronger bias toward ranking Faithfulness constraints low.
//! Each stratum-building step applies four heuristics in order:
//!
//! 1. **Favor Markedness**: If any non-demotable Markedness constraint exists, install it
//!    and block all Faithfulness.
//! 2. **Favor Activeness**: Mark Faithfulness constraints as active if they prefer the winner
//!    for at least one non-superset informative pair.  Demote inactive ones when active ones exist.
//! 3. **Favor Specificity**: Demote a Faithfulness constraint if a more specific one exists
//!    (where "more specific" means its violations are a subset).
//! 4. **Favor Autonomy**: Among remaining Faithfulness, install those with the fewest
//!    "helpers" (other constraints that also prefer the winner for the same pair).
//!
//! Source: LowFaithfulnessConstraintDemotion.bas (programmed by Bruce Hayes)

use crate::bcd::locate_violation_subsets;
use crate::classical::RCDResult;
use crate::tableau::Tableau;

/// What VB6 LFCD prints for `Abbrev(i)`. `Main.frm:5298` passes `mAbbrev(), mConstraintName()` into
/// LFCD's `ConstraintName(), Abbrev()` parameters (swapped), so LFCD's log shows full names.
fn log_name(tableau: &Tableau, c_idx: usize) -> String {
    tableau.constraints[c_idx].full_name()
}

/// Check whether a rival candidate has a superset of the winner's violations.
///
/// Returns true if for every constraint c, winner_viols[c] <= rival_viols[c].
/// Such a rival will lose regardless of constraint ranking, so it carries no
/// useful ranking information.
///
/// Reproduces VB6 LFCD.bas:Superset
fn is_superset_rival(winner_viols: &[i32], rival_viols: &[i32]) -> bool {
    winner_viols
        .iter()
        .zip(rival_viols.iter())
        .all(|(&w, &r)| w <= r)
}

/// Mark constraints as demotable if they prefer a loser in any still-informative pair.
fn mark_loser_preferring(
    tableau: &Tableau,
    strata: &[usize],
    still_informative: &[Vec<bool>],
    demotable: &mut [bool],
) {
    crate::ot_log!("Avoid Preference For Losers:");
    let mut found_one = false;
    for (form_idx, form) in tableau.forms.iter().enumerate() {
        let winner = &form.candidates[form.winner_index()];
        for (rival_idx, rival) in form.candidates.iter().enumerate() {
            if rival_idx == form.winner_index() || !still_informative[form_idx][rival_idx] {
                continue;
            }
            for (c_idx, &stratum) in strata.iter().enumerate() {
                if stratum == 0 && winner.violations[c_idx] > rival.violations[c_idx] {
                    // Log only the first evidence for each constraint
                    if !demotable[c_idx] {
                        crate::ot_log!(
                            "  {} is excluded from stratum; prefers loser *[{}] for /{}/.",
                            log_name(tableau, c_idx),
                            rival.form,
                            form.input
                        );
                        found_one = true;
                    }
                    demotable[c_idx] = true;
                }
            }
        }
    }
    if !found_one {
        crate::ot_log!("  Search found no unranked constraints that prefer losers.");
    }
    crate::ot_log!("");
}

/// Demote constraints that are a priori dominated by an unranked constraint.
fn enforce_apriori_demotions(
    tableau: &Tableau,
    apriori: &[Vec<bool>],
    strata: &[usize],
    demotable: &mut [bool],
) {
    // VB6 prints this block only when a priori rankings are switched on.
    if apriori.is_empty() {
        return;
    }
    crate::ot_log!("Enforce a priori rankings:");
    let nc = strata.len();
    let mut found_one = false;
    for outer in 0..nc {
        if strata[outer] == 0 {
            for inner in 0..nc {
                if apriori[outer][inner] && !demotable[inner] {
                    crate::ot_log!("  {} is excluded from stratum.", log_name(tableau, inner));
                    crate::ot_log!(
                        "    It is dominated a priori by {}, which has yet to be ranked.",
                        log_name(tableau, outer)
                    );
                    found_one = true;
                }
                if apriori[outer][inner] {
                    demotable[inner] = true;
                }
            }
        }
    }
    if !found_one {
        crate::ot_log!(
            "  Search found no constraints that must be demoted due to an a priori ranking."
        );
    }
    crate::ot_log!("");
}

/// Read-only inputs shared by the LFCD faithfulness heuristics.
#[derive(Clone, Copy)]
struct FaithfulnessContext<'a> {
    tableau: &'a Tableau,
    strata: &'a [usize],
    still_informative: &'a [Vec<bool>],
    is_faithfulness: &'a [bool],
    violation_subsets: &'a [Vec<bool>],
}

/// Apply the four LFCD faithfulness heuristics: markedness, activeness, specificity, autonomy.
fn apply_faithfulness_heuristics(ctx: FaithfulnessContext, demotable: &mut [bool]) {
    let FaithfulnessContext {
        tableau,
        strata,
        still_informative,
        is_faithfulness,
        violation_subsets,
    } = ctx;
    let nc = strata.len();

    // --- Favor Markedness ---
    crate::ot_log!("Favor Markedness:");
    let there_is_rankable_markedness =
        (0..nc).any(|c_idx| strata[c_idx] == 0 && !demotable[c_idx] && !is_faithfulness[c_idx]);

    if there_is_rankable_markedness {
        for c_idx in 0..nc {
            if strata[c_idx] == 0 && !demotable[c_idx] && !is_faithfulness[c_idx] {
                crate::ot_log!(
                    "  {} is a Markedness constraint that favors no losers, joins new stratum.",
                    log_name(tableau, c_idx)
                );
            }
        }
        for c_idx in 0..nc {
            if is_faithfulness[c_idx] {
                demotable[c_idx] = true;
            }
        }
        crate::ot_log!("  Faithfulness constraints are excluded from stratum.");
        return;
    }
    crate::ot_log!("  There are no rankable Markedness constraints.");

    // --- Favor Activeness ---
    crate::ot_log!("");
    crate::ot_log!("Favor Activeness:");
    let mut active = vec![false; nc];
    let mut at_least_one_faith_active = false;

    for c_idx in 0..nc {
        if strata[c_idx] != 0 || !is_faithfulness[c_idx] || demotable[c_idx] {
            continue;
        }
        'find_active_pair: for (form_idx, form) in tableau.forms.iter().enumerate() {
            let winner = &form.candidates[form.winner_index()];
            for (rival_idx, rival) in form.candidates.iter().enumerate() {
                if rival_idx == form.winner_index() || !still_informative[form_idx][rival_idx] {
                    continue;
                }
                if is_superset_rival(&winner.violations, &rival.violations) {
                    continue;
                }
                if rival.violations[c_idx] > winner.violations[c_idx] {
                    active[c_idx] = true;
                    at_least_one_faith_active = true;
                    crate::ot_log!(
                        "  {} is shown to be active by ruling out *[{}] for /{}/.",
                        log_name(tableau, c_idx),
                        rival.form,
                        form.input
                    );
                    break 'find_active_pair;
                }
            }
        }
    }

    if !at_least_one_faith_active {
        crate::ot_log!(
            "  Only remaining rankable constraints are inactive Faithfulness constraints.  "
        );
        crate::ot_log!("  All of them join the current stratum:");
        for c_idx in 0..nc {
            if strata[c_idx] == 0 && is_faithfulness[c_idx] && !demotable[c_idx] {
                crate::ot_log!("    {}", log_name(tableau, c_idx));
            }
        }
        return;
    }

    // Demote inactive Faithfulness (since active ones are available)
    let mut all_active = true;
    for c_idx in 0..nc {
        if is_faithfulness[c_idx] && !active[c_idx] {
            crate::ot_log!(
                "  {} is excluded from stratum because it is inactive.",
                log_name(tableau, c_idx)
            );
            demotable[c_idx] = true;
            all_active = false;
        }
    }
    if all_active {
        crate::ot_log!("  All unranked Faithfulness constraints are active.");
    }

    // --- Favor Specificity ---
    crate::ot_log!("");
    crate::ot_log!("Favor Specificity:");
    let mut found_specificity = false;
    for c_idx in 0..nc {
        if strata[c_idx] != 0 || demotable[c_idx] || !active[c_idx] || !is_faithfulness[c_idx] {
            continue;
        }
        for inner in 0..nc {
            if inner == c_idx || strata[inner] != 0 || !is_faithfulness[inner] || demotable[inner] {
                continue;
            }
            if violation_subsets[inner][c_idx] {
                crate::ot_log!(
                    "  {} is excluded from stratum because {} is more specific.",
                    log_name(tableau, c_idx),
                    log_name(tableau, inner)
                );
                demotable[c_idx] = true;
                found_specificity = true;
            }
        }
    }
    if !found_specificity {
        crate::ot_log!("  (no cases found)");
    }
    crate::ot_log!("");

    // --- Favor Autonomy ---
    apply_favor_autonomy(ctx, demotable);
}

/// Among remaining non-demotable Faithfulness constraints, prefer those that rule out
/// a loser with the fewest "helpers" (other constraints also preferring the winner).
fn apply_favor_autonomy(ctx: FaithfulnessContext, demotable: &mut [bool]) {
    let FaithfulnessContext {
        tableau,
        strata,
        still_informative,
        is_faithfulness,
        violation_subsets,
    } = ctx;
    crate::ot_log!("Favor Autonomy:");
    let nc = strata.len();
    let mut num_helpers = vec![usize::MAX; nc];

    for (form_idx, form) in tableau.forms.iter().enumerate() {
        let winner = &form.candidates[form.winner_index()];
        for (rival_idx, rival) in form.candidates.iter().enumerate() {
            if rival_idx == form.winner_index() || !still_informative[form_idx][rival_idx] {
                continue;
            }
            if is_superset_rival(&winner.violations, &rival.violations) {
                continue;
            }

            for c_idx in 0..nc {
                if strata[c_idx] != 0 || demotable[c_idx] || !is_faithfulness[c_idx] {
                    continue;
                }
                if rival.violations[c_idx] <= winner.violations[c_idx] {
                    continue;
                }

                let mut local_helpers = 0usize;
                let mut helper_names = Vec::new();
                for inner in 0..nc {
                    if inner == c_idx {
                        continue;
                    }
                    if rival.violations[inner] > winner.violations[inner] {
                        let is_superset_faith =
                            violation_subsets[c_idx][inner] && is_faithfulness[inner];
                        if !is_superset_faith {
                            local_helpers += 1;
                            helper_names.push(log_name(tableau, inner));
                        }
                    }
                }

                if local_helpers < num_helpers[c_idx] {
                    num_helpers[c_idx] = local_helpers;
                    let (plural, tail) = match local_helpers {
                        0 => ("s", "."),
                        1 => ("", ".  The helper is:"),
                        _ => ("s", ".  The helpers are:"),
                    };
                    crate::ot_log!(
                        "  {} is assigned {} helper{}, based on /{}/ -/-> *[{}]{}",
                        log_name(tableau, c_idx),
                        local_helpers,
                        plural,
                        form.input,
                        rival.form,
                        tail
                    );
                    for h in &helper_names {
                        crate::ot_log!("    {}", h);
                    }
                }
            }
        }
    }

    let lowest_helpers = (0..nc)
        .filter(|&c| is_faithfulness[c] && !demotable[c] && strata[c] == 0)
        .map(|c| num_helpers[c])
        .min()
        .unwrap_or(usize::MAX);

    if lowest_helpers < usize::MAX {
        crate::ot_log!("");
        crate::ot_log!(
            "  Lowest number of helpers:  {}",
            crate::vb6::num::print_long(lowest_helpers as i64)
        );
    } else {
        crate::ot_log!("");
        crate::ot_log!("  (none found; no non-superset Faithfulness constraint favors a winner)");
    }

    for c_idx in 0..nc {
        if strata[c_idx] == 0 && !demotable[c_idx] {
            if num_helpers[c_idx] <= lowest_helpers {
                crate::ot_log!(
                    "  Constraint {} joins the current stratum, having {} helpers.",
                    log_name(tableau, c_idx),
                    num_helpers[c_idx]
                );
            } else {
                let plural = if num_helpers[c_idx] == 1 {
                    "helper"
                } else {
                    "helpers"
                };
                crate::ot_log!(
                    "  Constraint {} is excluded from stratum because it has {} {}.",
                    log_name(tableau, c_idx),
                    num_helpers[c_idx],
                    plural
                );
                demotable[c_idx] = true;
            }
        }
    }
}

/// Mark pairs as no longer informative once a newly-ranked constraint prefers the winner.
fn update_informativeness(
    tableau: &Tableau,
    strata: &[usize],
    current_stratum: usize,
    still_informative: &mut [Vec<bool>],
) {
    for (c_idx, &c_stratum) in strata.iter().enumerate() {
        if c_stratum != current_stratum {
            continue;
        }
        for (form_idx, form) in tableau.forms.iter().enumerate() {
            let winner = &form.candidates[form.winner_index()];
            for (rival_idx, rival) in form.candidates.iter().enumerate() {
                if rival_idx == form.winner_index() {
                    continue;
                }
                if rival.violations[c_idx] > winner.violations[c_idx] {
                    still_informative[form_idx][rival_idx] = false;
                }
            }
        }
    }
}

impl Tableau {
    /// Run Low Faithfulness Constraint Demotion to find a ranking.
    pub fn run_lfcd(&self) -> RCDResult {
        self.run_lfcd_with_apriori(&[])
    }

    /// Run LFCD enforcing a priori constraint rankings.
    ///
    /// `apriori[i][j] = true` means constraint i must rank above constraint j.
    ///
    /// Reproduces VB6 LowFaithfulnessConstraintDemotion.bas:Main
    pub fn run_lfcd_with_apriori(&self, apriori: &[Vec<bool>]) -> RCDResult {
        let nc = self.constraints.len();
        // VB6 quirk: `Main.frm:5298` passes `mAbbrev(), mConstraintName()` for LFCD's
        // `ConstraintName(), Abbrev()`, so LFCD classifies faithfulness by ABBREVIATION
        // (LowFaithfulnessConstraintDemotion.bas:113).
        let is_faithfulness: Vec<bool> = self
            .constraints
            .iter()
            .map(|c| crate::tableau::is_faithfulness_name(&c.abbrev()))
            .collect();
        let violation_subsets = locate_violation_subsets(self);

        let mut strata = vec![0usize; nc];
        let mut current_stratum = 0usize;
        let mut still_informative: Vec<Vec<bool>> = self
            .forms
            .iter()
            .map(|form| form.candidates.iter().map(|_| true).collect())
            .collect();

        // LFCD.bas:107-110 (the "Input file:" line needs a path the library does not have).
        crate::ot_log!("******Application of Low Faithfulness Constraint Demotion******");
        crate::ot_log!("");

        loop {
            current_stratum += 1;
            if current_stratum > nc + 1 {
                return RCDResult::new(strata, current_stratum - 1, false);
            }

            crate::ot_log!("");
            crate::ot_log!("******Now doing Stratum #{}******", current_stratum);
            crate::ot_log!("");

            let mut demotable = vec![false; nc];

            mark_loser_preferring(self, &strata, &still_informative, &mut demotable);
            enforce_apriori_demotions(self, apriori, &strata, &mut demotable);
            apply_faithfulness_heuristics(
                FaithfulnessContext {
                    tableau: self,
                    strata: &strata,
                    still_informative: &still_informative,
                    is_faithfulness: &is_faithfulness,
                    violation_subsets: &violation_subsets,
                },
                &mut demotable,
            );

            // Assign non-demotable constraints to current stratum and check termination
            let mut some_are_non_demotable = false;
            let mut some_are_demotable = false;
            for c_idx in 0..nc {
                if strata[c_idx] == 0 {
                    if !demotable[c_idx] {
                        some_are_non_demotable = true;
                        strata[c_idx] = current_stratum;
                    } else {
                        some_are_demotable = true;
                    }
                }
            }

            if !some_are_demotable {
                self.log_results_so_far(&strata, current_stratum, &is_faithfulness);
                crate::ot_log!("");
                crate::ot_log!("Ranking is complete and yields successful grammar.");
                let mut result = RCDResult::new(strata, current_stratum, true);
                // The A Priori section, FRed ERCs and necessity depend only on the menu check in
                // VB6, not on the algorithm, so LFCD treats a priori like RCD.
                result.compute_extra_analyses(self, apriori, true);
                return result;
            } else if !some_are_non_demotable {
                crate::ot_log!("");
                crate::ot_log!(
                    "Ranking has failed.  This constraint set is unable to derive only winners."
                );
                for s in strata.iter_mut() {
                    if *s == 0 {
                        *s = current_stratum;
                    }
                }
                return RCDResult::new(strata, current_stratum, false);
            }

            update_informativeness(self, &strata, current_stratum, &mut still_informative);
            self.log_results_so_far(&strata, current_stratum, &is_faithfulness);
        }
    }
}

#[cfg(test)]
mod tests {
    use crate::tableau::Tableau;

    fn load_tiny_example() -> String {
        std::fs::read_to_string("../examples/TinyIllustrativeFile.txt")
            .expect("Failed to load examples/TinyIllustrativeFile.txt")
    }

    #[test]
    fn test_lfcd_log_capture() {
        crate::log::clear_log();
        let tiny = load_tiny_example();
        let tableau = Tableau::parse(&tiny).unwrap();
        let _result = tableau.run_lfcd();
        let log = crate::log::get_log();

        // Header
        assert!(
            log.contains("Application of Low Faithfulness Constraint Demotion"),
            "Should have LFCD header"
        );
        // Stratum processing
        assert!(log.contains("Now doing Stratum #1"), "Should log stratum 1");
        // Heuristic sections
        assert!(
            log.contains("Avoid Preference For Losers:"),
            "Should have loser-preferring section"
        );
        assert!(
            log.contains("Favor Markedness:"),
            "Should have markedness section"
        );
        assert!(
            log.contains("is a Markedness constraint"),
            "Should log markedness ranking"
        );
        assert!(
            log.contains("Faithfulness constraints are excluded"),
            "Should note faith exclusion"
        );
        // Results summary
        assert!(
            log.contains("Results so far:"),
            "Should have results summary"
        );
        // Success
        assert!(
            log.starts_with("******Application of Low Faithfulness Constraint Demotion******\n\n\n******Now doing Stratum #1******\n\nAvoid Preference For Losers:\n"),
            "Header transcribed literally from VB6"
        );
        assert!(
            log.ends_with("\nRanking is complete and yields successful grammar.\n"),
            "Should end with the VB6 success line"
        );
        assert!(!log.contains("SUCCEEDED") && !log.contains("pairs"));
    }

    #[test]
    fn test_lfcd_tiny_example() {
        let tiny = load_tiny_example();
        let tableau = Tableau::parse(&tiny).unwrap();

        let result = tableau.run_lfcd();

        // LFCD should succeed on the tiny example
        assert!(result.success(), "LFCD should find a valid ranking");

        // *NoOns and *Coda are Markedness → stratum 1 (FAVOR MARKEDNESS)
        // Max and Dep are Faithfulness → stratum 2
        assert_eq!(
            result.get_stratum(0).unwrap(),
            1,
            "*NoOns should be in stratum 1"
        );
        assert_eq!(
            result.get_stratum(1).unwrap(),
            1,
            "*Coda should be in stratum 1"
        );
        assert_eq!(
            result.get_stratum(2).unwrap(),
            2,
            "Max should be in stratum 2"
        );
        assert_eq!(
            result.get_stratum(3).unwrap(),
            2,
            "Dep should be in stratum 2"
        );
    }
}

#[cfg(test)]
mod apriori_tests {

    fn tiny() -> String {
        std::fs::read_to_string("../examples/TinyIllustrativeFile.txt").unwrap()
    }

    /// An a priori file with the given labels (in constraint order); `*No Onset >> *Coda`.
    fn apriori_file(labels: [&str; 4]) -> String {
        let mut rows = vec![format!("\t{}", labels.join("\t"))];
        for (i, label) in labels.iter().enumerate() {
            let cells = ["", "", "", ""].map(str::to_string);
            let mut cells = cells.to_vec();
            if i == 0 {
                cells[1] = "1".to_string();
            }
            rows.push(format!("{label}\t{}", cells.join("\t")));
        }
        rows.join("\n") + "\n"
    }

    const FULL_NAMES: [&str; 4] = ["*No Onset", "*Coda", "Max(t)", "Dep(?)"];
    const ABBREVS: [&str; 4] = ["*NoOns", "*Coda", "Max", "Dep"];

    #[test]
    fn full_name_apriori_file_constrains_ranking() {
        let plain = crate::run_lfcd(&tiny(), "t.txt", "").unwrap();
        let with = crate::run_lfcd(&tiny(), "t.txt", &apriori_file(FULL_NAMES)).unwrap();
        assert!(with.warnings().is_empty());
        // *No Onset (0) and *Coda (1) share a stratum without a priori; with it, *Coda drops.
        assert_eq!(plain.get_stratum(0), plain.get_stratum(1));
        assert!(with.get_stratum(0).unwrap() < with.get_stratum(1).unwrap());
    }

    #[test]
    fn abbreviation_headers_warn_and_match_no_apriori() {
        let plain = crate::run_lfcd(&tiny(), "t.txt", "").unwrap();
        let with = crate::run_lfcd(&tiny(), "t.txt", &apriori_file(ABBREVS)).unwrap();
        let warnings = with.warnings();
        assert_eq!(warnings.len(), 1);
        assert!(warnings[0].contains("column  2, you have the constraint name *NoOns"));
        assert!(warnings[0].contains("is *No Onset."));
        for c in 0..4 {
            assert_eq!(with.get_stratum(c), plain.get_stratum(c));
        }
    }

    #[test]
    fn faithfulness_is_judged_by_abbreviation() {
        // The full name "Max(t)" looks faithful either way; only the abbreviation decides in LFCD
        // (VB6 passes it the arguments swapped).
        let table = |abbrev: &str| {
            format!("\t\t\tM\tMax(t)\n\t\t\tM\t{abbrev}\ninp\tw\t1\t\t\n\tl\t\t1\t1\n")
        };
        let strata = |abbrev: &str| {
            let r = crate::run_lfcd(&table(abbrev), "t.txt", "").unwrap();
            (0..2)
                .map(|c| r.get_stratum(c).unwrap())
                .collect::<Vec<_>>()
        };
        assert_eq!(strata("Max"), vec![1, 2]);
        assert_eq!(strata("Zz"), vec![1, 1]);
    }

    #[test]
    fn multibyte_constraint_names_do_not_panic() {
        assert!(!crate::tableau::is_faithfulness_name(
            "\u{e9}\u{e9}\u{e9}\u{e9}"
        ));
        assert!(!crate::tableau::is_faithfulness_name("\u{2192}x"));
        assert!(crate::tableau::is_faithfulness_name("MAX(\u{e9})"));
        assert!(crate::tableau::is_faithfulness_name("F:\u{e9}"));
    }
}
