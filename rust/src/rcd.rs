//! Recursive Constraint Demotion (RCD) algorithm
//!
//! This module implements the RCD algorithm for finding stratified constraint
//! rankings in Optimality Theory. The algorithm iteratively ranks constraints
//! into strata by identifying which constraints never prefer losers.

use crate::classical::RCDResult;
use crate::tableau::Tableau;

impl Tableau {
    /// Run Recursive Constraint Demotion to find a ranking
    pub fn run_rcd(&self) -> RCDResult {
        self.run_rcd_internal(true, &[])
    }

    /// Run RCD enforcing a priori constraint rankings.
    ///
    /// `apriori[i][j] = true` means constraint i must rank above constraint j.
    pub fn run_rcd_with_apriori(&self, apriori: &[Vec<bool>]) -> RCDResult {
        self.run_rcd_internal(true, apriori)
    }

    /// Run RCD with explicitly specified winner indices (one per form).
    ///
    /// Used internally for factorial typology full listing.
    /// Returns a minimal RCDResult without FRed or necessity analysis.
    pub(crate) fn run_rcd_with_winner_indices(
        &self,
        winner_indices: &[usize],
        apriori: &[Vec<bool>],
    ) -> RCDResult {
        debug_assert_eq!(winner_indices.len(), self.forms.len());
        let num_constraints = self.constraints.len();
        let mut constraint_strata = vec![0usize; num_constraints];
        let mut current_stratum = 0;

        let mut informative_pairs: Vec<(usize, usize, usize)> = Vec::new();
        for (form_idx, (&winner_idx, form)) in winner_indices.iter().zip(&self.forms).enumerate() {
            for (loser_idx, _) in form.candidates.iter().enumerate() {
                if loser_idx != winner_idx {
                    informative_pairs.push((form_idx, winner_idx, loser_idx));
                }
            }
        }

        loop {
            current_stratum += 1;

            let mut demotable = vec![false; num_constraints];
            for &(form_idx, winner_idx, loser_idx) in &informative_pairs {
                let winner = &self.forms[form_idx].candidates[winner_idx];
                let loser = &self.forms[form_idx].candidates[loser_idx];
                for c_idx in 0..num_constraints {
                    if constraint_strata[c_idx] != 0 {
                        continue;
                    }
                    if loser.violations[c_idx] < winner.violations[c_idx] {
                        demotable[c_idx] = true;
                    }
                }
            }

            if !apriori.is_empty() {
                for outer in 0..num_constraints {
                    if constraint_strata[outer] == 0 {
                        for inner in 0..num_constraints {
                            if apriori[outer][inner] {
                                demotable[inner] = true;
                            }
                        }
                    }
                }
            }

            let mut added_any = false;
            for c_idx in 0..num_constraints {
                if constraint_strata[c_idx] == 0 && !demotable[c_idx] {
                    constraint_strata[c_idx] = current_stratum;
                    added_any = true;
                }
            }

            let all_ranked = constraint_strata.iter().all(|&s| s != 0);
            if all_ranked {
                return RCDResult::new(constraint_strata, current_stratum, true);
            }

            if !added_any {
                // VB6 FactorialTypology.bas:1599-1613: failure keeps the pseudo-stratum.
                RCDResult::assign_pseudo_stratum(&mut constraint_strata, current_stratum);
                return RCDResult::new(constraint_strata, current_stratum, false);
            }

            informative_pairs.retain(|&(form_idx, winner_idx, loser_idx)| {
                let winner = &self.forms[form_idx].candidates[winner_idx];
                let loser = &self.forms[form_idx].candidates[loser_idx];
                for (c_idx, &c_stratum) in constraint_strata.iter().enumerate() {
                    if c_stratum == current_stratum
                        && winner.violations[c_idx] < loser.violations[c_idx]
                    {
                        return false;
                    }
                }
                true
            });

            if current_stratum > num_constraints {
                return RCDResult::new(constraint_strata, current_stratum, false);
            }
        }
    }

    /// Log a "Results so far" summary (VB6 `Main.frm` `PrintResultsOfRankingSoFar`, 7208-7270).
    ///
    /// `faithfulness` is the algorithm's own faithfulness classification: BCD and LFCD
    /// compute it; RCD leaves it all-False (see `run_rcd_internal`).
    pub(crate) fn log_results_so_far(
        &self,
        strata: &[usize],
        current_stratum: usize,
        faithfulness: &[bool],
    ) {
        let abbrev = |c_idx: usize| self.constraints[c_idx].abbrev();
        let continuation = "                               ";
        crate::ot_log!("");
        crate::ot_log!("Results so far:");
        crate::ot_log!("");
        // Already ranked, sorted by stratum.
        for s in 1..current_stratum {
            let mut first = true;
            for (c_idx, _) in strata.iter().enumerate().filter(|&(_, &st)| st == s) {
                if first {
                    crate::ot_log!("  Stratum {} (already ranked):  {}", s, abbrev(c_idx));
                    first = false;
                } else {
                    crate::ot_log!("{}{}", continuation, abbrev(c_idx));
                }
            }
        }
        // Ranked in the current stratum.
        let mut first = true;
        for (c_idx, _) in strata
            .iter()
            .enumerate()
            .filter(|&(_, &st)| st == current_stratum)
        {
            if first {
                crate::ot_log!(
                    "  Stratum {} (newly ranked):    {}",
                    current_stratum,
                    abbrev(c_idx)
                );
                first = false;
            } else {
                crate::ot_log!("{}{}", continuation, abbrev(c_idx));
            }
        }
        crate::ot_log!("");
        for (heading, want_faith) in [
            ("  Markedness constraints still unranked:", false),
            ("  Faithfulness constraints still unranked:", true),
        ] {
            crate::ot_log!("{}", heading);
            let unranked: Vec<usize> = (0..strata.len())
                .filter(|&c_idx| strata[c_idx] == 0 && faithfulness[c_idx] == want_faith)
                .collect();
            if unranked.is_empty() {
                crate::ot_log!("    (none)");
            }
            for c_idx in unranked {
                crate::ot_log!("    {}", abbrev(c_idx));
            }
        }
    }

    /// Internal RCD implementation
    pub(crate) fn run_rcd_internal(
        &self,
        compute_extra_analyses: bool,
        apriori: &[Vec<bool>],
    ) -> RCDResult {
        let num_constraints = self.constraints.len();
        let mut constraint_strata = vec![0; num_constraints];
        let mut current_stratum = 0;

        // Track which winner-loser pairs are still informative
        let mut informative_pairs: Vec<(usize, usize, usize)> = Vec::new();

        // Build list of all winner-loser pairs
        // (form_index, winner_index, loser_index)
        for (form_idx, form) in self.forms.iter().enumerate() {
            let winner_idx = form.winner_index();
            for loser_idx in form.rival_indices() {
                informative_pairs.push((form_idx, winner_idx, loser_idx));
            }
        }

        // VB6 RecursiveConstraintDemotion.bas:66-70 (the "Input file:" line needs a path the
        // library does not have). RCD never classifies faithfulness constraints: VB6 line 83
        // loops to `mNumberOfConstraints`, which is implicitly 0 (no `Option Explicit`), so
        // `mFaithfulness` stays all-False and every constraint reports as Markedness.
        let faithfulness = vec![false; num_constraints];
        crate::ot_log!("******Application of Constraint Demotion******");
        crate::ot_log!("");

        // RCD main loop
        loop {
            current_stratum += 1;
            crate::ot_log!("");
            crate::ot_log!("******Now doing Stratum #{}******", current_stratum);
            crate::ot_log!("");

            // Find constraints that are "demotable" (prefer a loser in any informative pair)
            let mut demotable = vec![false; num_constraints];

            for &(form_idx, winner_idx, loser_idx) in &informative_pairs {
                let winner = &self.forms[form_idx].candidates[winner_idx];
                let loser = &self.forms[form_idx].candidates[loser_idx];

                for c_idx in 0..num_constraints {
                    if constraint_strata[c_idx] != 0 || demotable[c_idx] {
                        continue;
                    }

                    if loser.violations[c_idx] < winner.violations[c_idx] {
                        demotable[c_idx] = true;
                        crate::ot_log!(
                            "  {} is excluded from stratum; prefers loser *[{}] for /{}/.",
                            self.constraints[c_idx].abbrev(),
                            loser.form,
                            self.forms[form_idx].input
                        );
                    }
                }
            }

            if !demotable
                .iter()
                .enumerate()
                .any(|(i, &d)| d && constraint_strata[i] == 0)
            {
                crate::ot_log!("  Search found no unranked constraints that prefer losers.");
            }
            crate::ot_log!("");

            // ENFORCE A PRIORI RANKINGS
            if !apriori.is_empty() {
                let mut found_apriori = false;
                for outer in 0..num_constraints {
                    if constraint_strata[outer] == 0 {
                        for inner in 0..num_constraints {
                            if apriori[outer][inner] && !demotable[inner] {
                                crate::ot_log!(
                                    "  {} is excluded from stratum.",
                                    self.constraints[inner].abbrev()
                                );
                                crate::ot_log!(
                                    "    It is dominated a priori by {}, which has yet to be ranked.",
                                    self.constraints[outer].abbrev()
                                );
                                found_apriori = true;
                            }
                            if apriori[outer][inner] {
                                demotable[inner] = true;
                            }
                        }
                    }
                }
                if !found_apriori {
                    crate::ot_log!(
                        "  Search found no constraints that must be demoted due to an a priori ranking."
                    );
                }
                crate::ot_log!("");
            }

            // All non-demotable, unranked constraints go into current stratum
            let mut added_any = false;
            for c_idx in 0..num_constraints {
                if constraint_strata[c_idx] == 0 && !demotable[c_idx] {
                    constraint_strata[c_idx] = current_stratum;
                    added_any = true;
                    crate::ot_log!(
                        "  {} favors no losers, joins new stratum.",
                        self.constraints[c_idx].abbrev()
                    );
                }
            }

            // Check if all constraints are ranked
            let all_ranked = constraint_strata.iter().all(|&s| s != 0);

            // If all constraints ranked, we're done (success even if pairs remain - those are ties)
            if all_ranked {
                self.log_results_so_far(&constraint_strata, current_stratum, &faithfulness);
                crate::ot_log!("");
                crate::ot_log!("Ranking is complete and yields successful grammar.");

                // Create initial result
                let mut result = RCDResult {
                    constraint_strata,
                    num_strata: current_stratum,
                    success: true,
                    constraint_necessity: Vec::new(),
                    fred_result: None,
                    mini_tableaux: None,
                    warnings: Vec::new(),
                };

                // Compute additional analyses only if requested
                if compute_extra_analyses {
                    result.compute_extra_analyses(self, apriori, true);
                }

                return result;
            }

            // If no constraints added but some still unranked, algorithm failed
            if !added_any {
                crate::ot_log!("");
                crate::ot_log!("Ranking has failed.  ");
                if apriori.is_empty() {
                    crate::ot_log!("This constraint set cannot derive only winners.");
                } else {
                    crate::ot_log!(
                        "At least under the a priori rankings specified, this constraint set cannot derive only winners."
                    );
                }
                // VB6 RecursiveConstraintDemotion.bas:229-241, 247-248: unrankable constraints get a
                // pseudo-stratum and NumberOfStrata = CurrentStratum.
                RCDResult::assign_pseudo_stratum(&mut constraint_strata, current_stratum);
                return RCDResult {
                    constraint_strata,
                    num_strata: current_stratum,
                    success: false,
                    constraint_necessity: Vec::new(),
                    fred_result: None,
                    mini_tableaux: None,
                    warnings: Vec::new(),
                };
            }

            // Remove pairs now decided by the current stratum. VB6 (RecursiveConstraintDemotion.bas:253-270)
            // keeps looping even when no pairs remain, so a priori demotions can still split strata.
            informative_pairs.retain(|&(form_idx, winner_idx, loser_idx)| {
                let winner = &self.forms[form_idx].candidates[winner_idx];
                let loser = &self.forms[form_idx].candidates[loser_idx];

                // Check if any constraint in current stratum decides this pair
                for (c_idx, &c_stratum) in constraint_strata.iter().enumerate() {
                    if c_stratum == current_stratum {
                        let winner_viols = winner.violations[c_idx];
                        let loser_viols = loser.violations[c_idx];

                        // If this constraint prefers the winner, pair is decided
                        if winner_viols < loser_viols {
                            return false; // Remove this pair
                        }
                    }
                }
                true // Keep this pair
            });
            self.log_results_so_far(&constraint_strata, current_stratum, &faithfulness);

            // Safety check: avoid infinite loop
            if current_stratum > num_constraints {
                return RCDResult {
                    constraint_strata,
                    num_strata: current_stratum,
                    success: false,
                    constraint_necessity: Vec::new(),
                    fred_result: None,
                    mini_tableaux: None,
                    warnings: Vec::new(),
                };
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use crate::output::ClassicalReportOptions;
    use crate::tableau::Tableau;

    fn opts(diagnostics: bool) -> ClassicalReportOptions<'static> {
        ClassicalReportOptions {
            algorithm_name: "RCD",
            apriori: &[],
            diagnostics,
        }
    }

    fn load_tiny_example() -> String {
        std::fs::read_to_string("../examples/TinyIllustrativeFile.txt")
            .expect("Failed to load examples/TinyIllustrativeFile.txt")
    }

    #[test]
    fn test_rcd_tiny_example() {
        let tiny_example = load_tiny_example();
        let tableau = Tableau::parse(&tiny_example).expect("Failed to parse tiny example");

        let result = tableau.run_rcd();

        // Should succeed
        assert!(result.success, "RCD should find a valid ranking");

        // Should have 2 strata according to expected output
        assert_eq!(result.num_strata, 2, "Should have 2 strata");

        // Check constraint rankings
        // Expected from full_output.txt:
        // Stratum #1: *NoOns, *Coda
        // Stratum #2: Max, Dep

        let constraint_0 = tableau.get_constraint(0).unwrap(); // *NoOns
        let constraint_1 = tableau.get_constraint(1).unwrap(); // *Coda
        let constraint_2 = tableau.get_constraint(2).unwrap(); // Max
        let constraint_3 = tableau.get_constraint(3).unwrap(); // Dep

        println!(
            "Constraint 0 ({}): stratum {}",
            constraint_0.abbrev(),
            result.get_stratum(0).unwrap()
        );
        println!(
            "Constraint 1 ({}): stratum {}",
            constraint_1.abbrev(),
            result.get_stratum(1).unwrap()
        );
        println!(
            "Constraint 2 ({}): stratum {}",
            constraint_2.abbrev(),
            result.get_stratum(2).unwrap()
        );
        println!(
            "Constraint 3 ({}): stratum {}",
            constraint_3.abbrev(),
            result.get_stratum(3).unwrap()
        );

        // *NoOns and *Coda should be in stratum 1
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

        // Max and Dep should be in stratum 2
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

    #[test]
    fn test_rcd_log_capture() {
        crate::log::clear_log();
        let text = load_tiny_example();
        let tableau = Tableau::parse(&text).unwrap();
        let _result = tableau.run_rcd();
        let log = crate::log::get_log();
        // Header
        assert!(
            log.contains("Application of Constraint Demotion"),
            "should have algorithm header"
        );
        // Stratum headers
        assert!(log.contains("Stratum #1"), "should log stratum 1");
        assert!(log.contains("Stratum #2"), "should log stratum 2");
        // Demotable constraints with evidence
        assert!(
            log.contains("Max is excluded from stratum"),
            "should log Max demotion"
        );
        assert!(
            log.contains("Dep is excluded from stratum"),
            "should log Dep demotion"
        );
        // Constraints joining
        assert!(
            log.contains("*NoOns favors no losers, joins new stratum."),
            "should log *NoOns joining"
        );
        assert!(
            log.contains("*Coda favors no losers, joins new stratum."),
            "should log *Coda joining"
        );
        // Results summary
        assert!(
            log.contains("Results so far:"),
            "should have results summary"
        );
        assert!(log.contains("(newly ranked)"), "should show newly ranked");
        // Success
        assert!(
            log.contains("Ranking is complete and yields successful grammar."),
            "should log success"
        );
        // VB6 RCD never classifies faithfulness (RecursiveConstraintDemotion.bas:83), so the
        // summary lists every unranked constraint as markedness; necessity reruns and FRed
        // are not part of the log.
        assert!(log.contains("Faithfulness constraints still unranked:\n    (none)"));
        assert!(log.contains("  Markedness constraints still unranked:\n    Max\n    Dep"));
        assert!(!log.contains("FRed") && !log.contains("RCD SUCCEEDED"));
    }

    /// Build a contradictory tableau where C1 >> C2 and C2 >> C1 are both required.
    ///
    /// Two forms create a contradiction:
    /// - Form 1: winner has 0 C1-viols, 1 C2-viol; rival has 1 C1-viol, 0 C2-viols → needs C1 >> C2
    /// - Form 2: winner has 1 C1-viol, 0 C2-viols; rival has 0 C1-viols, 1 C2-viol → needs C2 >> C1
    fn contradictory_tableau() -> &'static str {
        // Row 1: constraint names (3 leading tabs for input/candidate/frequency columns)
        // Data rows: input\tcandidate\tfrequency\tviols...
        // Empty input = same form as previous row
        "\t\t\tC1\tC2\n\
         input1\twinnerA\t1\t0\t1\n\
         \trivalA\t0\t1\t0\n\
         input2\twinnerB\t1\t1\t0\n\
         \trivalB\t0\t0\t1"
    }

    #[test]
    fn test_diagnostics_finds_contradictions() {
        let tableau = Tableau::parse(contradictory_tableau()).expect("Failed to parse");
        let result = tableau.run_rcd();
        assert!(!result.success, "RCD should fail on contradictory data");

        // Text diagnostics should contain "Contradiction Located"
        let text = result.format_output_with_options(&tableau, "test.txt", &opts(true), false);
        assert!(
            text.contains("Contradiction Located"),
            "Text output should contain contradiction header"
        );
        assert!(
            text.contains("C1 >> C2"),
            "Should report C1 >> C2 ranking requirement"
        );
        assert!(
            text.contains("C2 >> C1"),
            "Should report C2 >> C1 ranking requirement"
        );

        // HTML diagnostics should also contain contradiction info
        let html = result.format_html_output_full(
            &tableau,
            "test.txt",
            &opts(true),
            crate::AxisMode::default(),
        );
        assert!(
            html.contains("Contradiction Located"),
            "HTML output should contain contradiction header"
        );
    }

    /// Three-way cycle C1>>C2>>C3>>C1 over three forms, plus an always-satisfied C0
    /// (RCD ranks C0 in stratum 1 and then fails at stratum 2).
    fn cycle_tableau() -> Tableau {
        Tableau::parse(
            "\t\t\tC0\tC1\tC2\tC3\n\
             a\twa\t1\t0\t0\t1\t0\n\
             \tra\t0\t0\t1\t0\t0\n\
             b\twb\t1\t0\t0\t0\t1\n\
             \trb\t0\t0\t0\t1\t0\n\
             c\twc\t1\t0\t1\t0\t0\n\
             \trc\t0\t0\t0\t0\t1",
        )
        .expect("Failed to parse")
    }

    #[test]
    fn test_failure_gets_pseudo_stratum() {
        // VB6 RecursiveConstraintDemotion.bas:229-248
        let result = cycle_tableau().run_rcd();
        assert!(!result.success);
        assert_eq!(result.num_strata, 2);
        assert_eq!(result.constraint_strata, vec![1, 2, 2, 2]);
    }

    #[test]
    fn test_failure_report_with_diagnostics() {
        let tableau = cycle_tableau();
        let result = tableau.run_rcd();
        let text = result.format_output_with_options(&tableau, "t.txt", &opts(true), false);
        assert!(text.contains("There is no ranking of the proposed constraints"));
        assert!(!text.contains("Stratum #"), "failure lists no strata");
        assert!(!text.contains("To obtain diagnostic tableaux"));
        // Diagnostic tableaux hold the three forms and only the unrankable constraints.
        let diag = text
            .split("Diagnostic Tableaux")
            .nth(1)
            .expect("diagnostic section");
        assert!(
            diag.contains("Tableaux\n"),
            "VB6 prints a Tableaux header after the intro"
        );
        for input in ["/a/", "/b/", "/c/"] {
            assert!(diag.contains(input), "{input} missing");
        }
        assert!(!diag.contains("C0"), "stratum-1 constraint is omitted");
        assert!(
            !diag.contains('!'),
            "diagnostic tableaux print no exclamation points"
        );
        let html = result.format_html_output_full(
            &tableau,
            "t.txt",
            &opts(true),
            crate::AxisMode::default(),
        );
        assert!(html.contains("Diagnostic Tableaux"));
        assert!(!html.contains("No ranking was found"));
    }

    #[test]
    fn test_failure_report_without_diagnostics() {
        let tableau = cycle_tableau();
        let result = tableau.run_rcd();
        let text = result.format_output_with_options(&tableau, "t.txt", &opts(false), false);
        assert!(text.contains("To obtain diagnostic tableaux"));
        assert!(text.contains("You can also diagnose by selecting Show How Ranking Was Done"));
        assert!(
            !text.contains("Tableaux\n\n/a/"),
            "no tableaux are printed on failure"
        );
        assert!(!text.contains("Diagnostic Tableaux"));
    }

    #[test]
    fn test_bcd_failure_keeps_zero_strata_and_prints_empty_diagnostics() {
        // VB6 BCD.bas:366-376 sets NumberOfStrata = CurrentStratum and leaves leftovers at 0,
        // so the diagnostic filter (Main.frm:6962, `Stratum < NumberOfStrata`) drops everything.
        let tableau = cycle_tableau();
        let result = tableau.run_bcd(false);
        assert!(!result.success);
        assert_eq!(result.num_strata, 2);
        assert_eq!(result.constraint_strata, vec![1, 0, 0, 0]);
        assert!(result.compute_diagnostic_filter(&tableau).is_empty());
        let text = result.format_output_with_options(&tableau, "t.txt", &opts(true), false);
        assert!(text.contains("Diagnostic Tableaux"));
        assert!(!text.contains("/a/"));
    }

    /// C1 >> C2 is shown by one pair; C2 >> C1 by `count` pairs.
    fn lopsided_contradiction(count: usize) -> Tableau {
        let mut text = String::from("\t\t\tC1\tC2\nf0\tw0\t1\t0\t1\n\tr0\t0\t1\t0\n");
        for i in 1..=count {
            text.push_str(&format!("f{i}\tw{i}\t1\t1\t0\n\tr{i}\t0\t0\t1\n"));
        }
        Tableau::parse(&text).expect("Failed to parse")
    }

    #[test]
    fn test_contradiction_lists_derivations_and_mini_tableaux() {
        let tableau = Tableau::parse(contradictory_tableau()).expect("Failed to parse");
        let result = tableau.run_rcd();
        result
            .check_diagnostics(&tableau, true)
            .expect("two pairs cannot overflow");
        let text = result.format_output_with_options(&tableau, "test.txt", &opts(true), false);
        // Derivation, then the mini-tableau (PrintMiniTableaux.Main) with `!` on the fatal mark.
        assert!(
            text.contains(
                "The ranking C1 >> C2 is needed, because /input1/  -->  [winnerA], not *[rivalA]\n\
             \n         C1|C2\n>winnerA   |1 \n*rivalA  1!|  \n"
            ),
            "{text}"
        );
    }

    #[test]
    fn test_five_minimal_pairs_print_an_empty_fifth_slot_and_six_overflow() {
        // VB6 stores four pairs and prints five: the fifth reads form 0.
        let tableau = lopsided_contradiction(5);
        let result = tableau.run_rcd();
        result
            .check_diagnostics(&tableau, true)
            .expect("five pairs fit the array");
        let text = result.format_output_with_options(&tableau, "test.txt", &opts(true), false);
        assert!(
            text.contains("//  -->  [], not *[]\n\n  \n> \n* \n"),
            "{text}"
        );
        assert_eq!(text.matches("-->").count(), 1 + 5);

        // Six pairs in the second direction run off the array: VB6 crashes.
        let tableau = lopsided_contradiction(6);
        let result = tableau.run_rcd();
        let err = result.check_diagnostics(&tableau, true).unwrap_err();
        assert_eq!(err.code(), "minimal_pairs_overflow");
        // Without diagnostics there is nothing to crash.
        assert!(result.check_diagnostics(&tableau, false).is_ok());
    }

    #[test]
    fn test_html_five_minimal_pairs_print_an_empty_fifth_mini_tableau() {
        // Four real pairs and the unfilled slot each get a mini-tableau, as in the text report.
        let tableau = lopsided_contradiction(5);
        let result = tableau.run_rcd();
        let html = result.format_html_output_with_options(
            &tableau,
            "test.txt",
            "RCD",
            crate::options::AxisMode::default(),
            true,
        );
        assert!(html.contains("<td>&#x261E;&nbsp;</td>"), "{html}");
        assert_eq!(
            html.matches("&#x261E;&nbsp;").count() - html.matches("&#x261E;&nbsp;w").count(),
            1
        );
    }

    #[test]
    fn test_diagnostics_disabled_no_output() {
        let tableau = Tableau::parse(contradictory_tableau()).expect("Failed to parse");
        let result = tableau.run_rcd();
        assert!(!result.success);

        let text = result.format_output_with_options(&tableau, "test.txt", &opts(false), false);
        assert!(
            !text.contains("Contradiction Located"),
            "Diagnostics should not appear when disabled"
        );
    }
}

#[cfg(test)]
mod apriori_tests {
    use crate::tableau::Tableau;

    #[test]
    fn apriori_still_splits_strata_after_all_pairs_are_decided() {
        // RecursiveConstraintDemotion.bas keeps looping after no pairs remain informative,
        // so B >> C still yields {A}, {B}, {C}.
        let text = "|||A|B|C\n|||A|B|C\nin|w|1|0|1|0\n|l||1|0|0\n".replace('|', "\t");
        let tableau = Tableau::parse(&text).unwrap();
        let mut apriori = vec![vec![false; 3]; 3];
        apriori[1][2] = true;
        let result = tableau.run_rcd_with_apriori(&apriori);
        assert!(result.success);
        assert_eq!(result.constraint_strata, vec![1, 2, 3]);
    }
}
