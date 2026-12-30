//! Factorial typology reports: the main text report, complete listing,
//! FTSum and CompactSum files. Mirrors VB6 `FactorialTypology.bas` output
//! (text file only), including its quirks.

use super::text_print::{para, text_table, SectionCounter};
use super::vb6_tableaux::{
    print_tableaux, TableauStyle, TableauxForm, TableauxInput, TableauxOptions, TableauxRival,
};
use crate::classical::RCDResult;
use crate::factorial_typology::{factorial, find_duplicate_violations, FactorialTypologyResult};
use crate::options::{DuplicateHandling, FtOptions};
use crate::tableau::Tableau;
use crate::vb6::num::str_single;

/// Output patterns per row block of the summary table.
const PATTERNS_PER_BLOCK: usize = 4;
/// Extra width VB6 adds to the first summary column (`Len(input) + 4`).
const SUMMARY_INPUT_COLUMN_PADDING: usize = 4;
/// Width of "Output #" plus the space slot VB6 reserves per column.
const OUTPUT_LABEL_WIDTH: usize = 8;
/// Candidate names in "List of Winners" are padded to this width plus one.
const WINNER_NAME_PAD: usize = 11;
/// Constraint names in the grammar listing are padded to this width.
const GRAMMAR_NAME_WIDTH: usize = 36;
/// The pointing finger of the text file.
const POINTING_FINGER: &str = ">";

fn len(s: &str) -> usize {
    s.chars().count()
}

fn spaces(n: usize) -> String {
    " ".repeat(n)
}

/// What the report is formatted from.
#[derive(Clone, Copy)]
struct ReportContext<'a> {
    /// The tableau as parsed: the duplicate-violations section describes it.
    parsed: &'a Tableau,
    /// The tableau after any merging of duplicates: everything else describes it.
    effective: &'a Tableau,
    filename: &'a str,
    apriori: &'a [Vec<bool>],
    opts: &'a FtOptions,
}

/// Rows of the t-order tables (undecorated input and candidate names).
struct TOrderTables {
    /// `[input, output]` for inputs with exactly one derivable output.
    single_winners: Vec<[String; 2]>,
    /// `[input, output, implied input, implied output]`.
    implications: Vec<[String; 4]>,
    /// `[input, candidate]` pairs that imply nothing.
    non_implicators: Vec<[String; 2]>,
}

impl FactorialTypologyResult {
    /// The whole text report: header, summary, winners, t-orders and, if
    /// requested, the complete listing. Section numbers are assigned in one
    /// place so optional sections (a priori, duplicate violations) shift them.
    ///
    /// `tableau` is the tableau as parsed. The result must come from
    /// [`Tableau::run_factorial_typology_with`] with the same `opts.duplicates`, so that its
    /// indices refer to the tableau after any merging of duplicates.
    /// `apriori` is the parsed a priori rankings table (empty slice = none).
    pub fn format_report(
        &self,
        tableau: &Tableau,
        filename: &str,
        apriori: &[Vec<bool>],
        opts: &FtOptions,
    ) -> String {
        let effective = tableau.with_duplicates_handled(opts.duplicates);
        let mut sections = SectionCounter::default();
        let context = ReportContext {
            parsed: tableau,
            effective: &effective,
            filename,
            apriori,
            opts,
        };
        let mut out = self.format_output(&context, &mut sections);
        if opts.include_full_listing {
            out.push_str(&self.format_full_listing(&effective, apriori, opts, &mut sections));
        }
        out
    }

    /// Everything before the complete listing (VB6 `Main` header through `TOrder`).
    fn format_output(&self, context: &ReportContext, sections: &mut SectionCounter) -> String {
        let ReportContext {
            parsed,
            effective: tableau,
            filename,
            apriori,
            opts,
        } = *context;
        let include_full_listing = opts.include_full_listing;
        let mut out = String::new();

        // PrintOutputFileHeaderForFactorialTypology
        out.push_str("Results of Factorial Typology Search\n\n");
        let now = chrono::Local::now();
        out.push_str(&para(
            &now.format("%-m-%-d-%Y, %-I:%M %p")
                .to_string()
                .to_lowercase(),
        ));
        out.push_str(&para(crate::VERSION_STRING));
        out.push_str(&para(&format!("Source file:  {}", filename)));

        out.push_str(&sections.next_header("Constraints"));
        out.push_str(&constraints_table(tableau));

        if apriori.is_empty() {
            out.push_str(&para("All rankings were considered."));
        } else {
            out.push_str(&sections.next_header("A Priori Rankings"));
            out.push_str(&para(
                "In the following table, \"yes\" means that the constraint of the indicated row PARAwas marked a priori to dominate the constraint in the given column.",
            ));
            out.push_str(&apriori_table(tableau));
        }
        out.push('\n');
        if include_full_listing {
            out.push_str(&para(
                "Summary results appear at end of file.  PARAImmediately below are reports on individual patterns generated.",
            ));
        }

        out.push_str(&duplicate_violations_section(
            parsed,
            opts.duplicates,
            sections,
        ));
        out.push_str(&self.summary_section(tableau, sections));
        out.push_str(&self.winners_section(tableau, sections));
        out.push_str(&self.torder_section(tableau, filename, sections));
        out
    }

    /// `PrintOutSummaryInformationForFactorialTypology`, up to the winners list.
    fn summary_section(&self, tableau: &Tableau, sections: &mut SectionCounter) -> String {
        let nc = tableau.constraints.len();
        let np = self.patterns.len();

        let mut out = String::from("\n");
        out.push_str(&sections.next_header("Summary Information"));
        let grammars = match factorial(nc) {
            Some(n) => format!("is {}", str_single(n).trim()),
            None => "is too large to compute".to_string(),
        };
        out.push_str(&para(&format!(
            "With {} constraints, the number of logically possible grammars {}.",
            nc, grammars
        )));
        out.push_str(&para(&format!(
            "There were {} different output patterns.",
            np
        )));
        // VB6 shows the finger only if `Form1.mMoreThanOneWinner` is False, but only
        // `DeduceWinnersFromFrequencies` sets that flag, and it runs for RCD/BCD/LFCD
        // alone. In a fresh FT run the flag is always False, so the finger always shows.
        out.push_str(&format!(
            "Forms marked as winners in the input file are marked with {}.\n",
            POINTING_FINGER
        ));
        out.push('\n');

        // VB6 quirk: the first column is widened only when an input is longer
        // than the (already padded) running width.
        let first_width = tableau.forms.iter().fold(0, |w, f| {
            if len(&f.input) > w {
                len(&f.input) + SUMMARY_INPUT_COLUMN_PADDING
            } else {
                w
            }
        });

        for (block_idx, block) in self.patterns.chunks(PATTERNS_PER_BLOCK).enumerate() {
            let first_pattern = block_idx * PATTERNS_PER_BLOCK;
            let widths: Vec<usize> = (0..block.len())
                .map(|k| {
                    let label = len(&(first_pattern + k + 1).to_string()) + OUTPUT_LABEL_WIDTH;
                    tableau
                        .forms
                        .iter()
                        .enumerate()
                        .map(|(fi, f)| {
                            let name = len(&f.candidates[block[k][fi]].form);
                            if fi > 0 {
                                name.max(label)
                            } else {
                                name
                            }
                        })
                        .max()
                        .unwrap_or(0)
                })
                .collect();

            out.push_str(&spaces(first_width));
            for (k, width) in widths.iter().enumerate() {
                let number = (first_pattern + k + 1).to_string();
                out.push_str(&format!("  Output #{}", number));
                if k + 1 < block.len() {
                    out.push_str(&spaces(
                        (width + 1).saturating_sub(OUTPUT_LABEL_WIDTH + len(&number)),
                    ));
                }
            }
            out.push('\n');

            for (fi, form) in tableau.forms.iter().enumerate() {
                out.push_str(&format!("/{}/", form.input));
                out.push_str(&spaces(
                    (first_width + 1).saturating_sub(len(&form.input) + 2),
                ));
                for (k, pattern) in block.iter().enumerate() {
                    let cand_idx = pattern[fi];
                    let name = &form.candidates[cand_idx].form;
                    let finger = if self.compacted_index(fi, cand_idx) == 1 {
                        POINTING_FINGER
                    } else {
                        " "
                    };
                    out.push_str(&format!("{}{} ", finger, name));
                    if k + 1 < block.len() {
                        out.push_str(&spaces((widths[k] + 1).saturating_sub(len(name))));
                    }
                }
                out.push('\n');
            }
            out.push('\n');
        }
        out
    }

    /// "List of Winners": every candidate, derivable ones first.
    fn winners_section(&self, tableau: &Tableau, sections: &mut SectionCounter) -> String {
        let mut out = sections.next_header("List of Winners");
        out.push_str(&para(
            "The following specifies for each candidate whether there is at least one ranking that derives it:",
        ));
        for (fi, form) in tableau.forms.iter().enumerate() {
            out.push_str(&format!("/{}/:  \n", form.input));
            for ci in self.restored_candidate_order(fi) {
                let name = &form.candidates[ci].form;
                let status = if self.candidate_derivable[fi][ci] {
                    "yes"
                } else {
                    "no"
                };
                out.push_str(&format!(
                    "   [{}]:  {}{}\n",
                    name,
                    spaces(WINNER_NAME_PAD.saturating_sub(len(name))),
                    status
                ));
            }
        }
        out
    }

    /// `TOrder`: single winners, implications, non-implicators, tabbed-file note.
    fn torder_section(
        &self,
        tableau: &Tableau,
        filename: &str,
        sections: &mut SectionCounter,
    ) -> String {
        let mut out = sections.next_header("T-orders");
        out.push_str(&para(
            "The t-order is the set of implications in a factorical typology.",
        ));

        let tables = self.torder_tables(tableau);
        if !tables.single_winners.is_empty() {
            out.push_str(&para(
                "For the following input-output pairs, no other candidate ever wins, so they are not reported separately in the t-order:",
            ));
            let mut rows = vec![vec!["Input".to_string(), "Output".to_string()]];
            for [input, winner] in &tables.single_winners {
                out.push_str(&para(&format!("{input} --> {winner}")));
                rows.push(vec![input.clone(), winner.clone()]);
            }
            out.push_str(&text_table(&rows));
        }

        let mut rows = vec![[
            "If this input",
            "has this output",
            "then this input",
            "has this output",
        ]
        .map(String::from)
        .to_vec()];
        for [a, b, c, d] in &tables.implications {
            rows.push(vec![
                format!("/{a}/"),
                format!("[{b}]"),
                format!("/{c}/"),
                format!("[{d}]"),
            ]);
        }
        out.push_str(&text_table(&rows));

        if !tables.non_implicators.is_empty() {
            let mut rows = vec![vec!["Input".to_string(), "Candidate".to_string()]];
            rows.extend(tables.non_implicators.iter().map(|r| r.to_vec()));
            out.push_str(&para("Nothing is implicated by these input-output pairs:"));
            out.push_str(&text_table(&rows));
        }

        // VB6 prints gOutputFilePath + gFileName + "." (a machine-specific path).
        let stem = filename.rsplit_once('.').map_or(filename, |(s, _)| s);
        out.push_str(&para(&format!(
            "For a tabbed listing of the t-order found here, see the file PARAFilesFor{stem}\\{stem}."
        )));
        out
    }

    /// The rows of the three t-order tables (undecorated names), shared by the
    /// report section and the TOrder file.
    fn torder_tables(&self, tableau: &Tableau) -> TOrderTables {
        let nf = tableau.forms.len();
        let derivable_count =
            |fi: usize| self.candidate_derivable[fi].iter().filter(|&&d| d).count();
        let single_winners = (0..nf)
            .filter(|&fi| derivable_count(fi) == 1)
            .map(|fi| {
                let form = &tableau.forms[fi];
                let winner = &form.candidates[self.restored_candidate_order(fi)[0]].form;
                [form.input.clone(), winner.clone()]
            })
            .collect();
        let implications = self
            .torder
            .iter()
            .map(|e| {
                let implicator = &tableau.forms[e.implicator_form];
                let implicated = &tableau.forms[e.implicated_form];
                [
                    implicator.input.clone(),
                    implicator.candidates[e.implicator_candidate].form.clone(),
                    implicated.input.clone(),
                    implicated.candidates[e.implicated_candidate].form.clone(),
                ]
            })
            .collect();
        let is_implicator = |fi: usize, ci: usize| {
            self.torder
                .iter()
                .any(|e| e.implicator_form == fi && e.implicator_candidate == ci)
        };
        let non_implicators = tableau
            .forms
            .iter()
            .enumerate()
            .flat_map(|(fi, form)| {
                self.restored_candidate_order(fi)
                    .into_iter()
                    .filter(move |&ci| !is_implicator(fi, ci))
                    .map(move |ci| [form.input.clone(), form.candidates[ci].form.clone()])
            })
            .collect();
        TOrderTables {
            single_winners,
            implications,
            non_implicators,
        }
    }

    /// The tab-delimited `<name>TOrder.txt` file VB6 writes in `TOrder`
    /// (FactorialTypology.bas:2019). VB6 quirk: the single-winners block comes
    /// between the header row and the implication rows.
    pub fn format_torder_file(&self, tableau: &Tableau) -> String {
        let tables = self.torder_tables(tableau);
        let tabbed = |cells: &[String]| format!("{}\n", cells.join("\t"));
        let block_heading = |heading: &str| format!("\n{heading}\nInput\tCandidate\n");

        let mut out = String::from(
            "If this input\tyields this output\tthen this input\tyields this output\n",
        );
        if !tables.single_winners.is_empty() {
            out.push_str(&block_heading(
                "For the following input-output pairs, no other candidate ever wins, so they are not reported separately in the t-order:",
            ));
            out.extend(tables.single_winners.iter().map(|r| tabbed(r)));
        }
        out.extend(tables.implications.iter().map(|r| tabbed(r)));
        if !tables.non_implicators.is_empty() {
            out.push_str(&block_heading(
                "Nothing is implicated by these input-output pairs:",
            ));
            out.extend(tables.non_implicators.iter().map(|r| tabbed(r)));
        }
        out
    }

    /// The complete listing: for each pattern, run RCD and show the grammar.
    fn format_full_listing(
        &self,
        tableau: &Tableau,
        apriori: &[Vec<bool>],
        opts: &FtOptions,
        sections: &mut SectionCounter,
    ) -> String {
        let mut out = sections.next_header("Complete Listing of Output Patterns");
        let first_width = tableau
            .forms
            .iter()
            .map(|f| len(&f.input))
            .max()
            .unwrap_or(0);

        for (pat_idx, pattern) in self.patterns.iter().enumerate() {
            if pat_idx > 0 {
                out.push_str("\n\n------------------------------------------------------------------------------\n");
            }
            out.push_str(&para(&format!("OUTPUT SET #{}:", pat_idx + 1)));
            out.push_str(&para(&format!(
                "These are the winning outputs.  PARA{} specifies outputs marked as winning candidates in the input file.",
                POINTING_FINGER
            )));

            for (fi, &ci) in pattern.iter().enumerate() {
                let form = &tableau.forms[fi];
                // VB6: "(actual)" when the compacted index equals the number of candidates.
                let actual = if self.compacted_index(fi, ci) == form.candidates.len() {
                    " (actual)"
                } else {
                    ""
                };
                out.push_str(&format!(
                    "   /{}/{} -->  {}{} {}\n",
                    form.input,
                    spaces((first_width + 2).saturating_sub(len(&form.input))),
                    POINTING_FINGER,
                    form.candidates[ci].form,
                    actual
                ));
            }
            out.push('\n');

            let rcd = tableau.run_rcd_with_winner_indices(pattern, apriori);
            out.push_str(&para("Grammar:"));
            for stratum in 1..=rcd.num_strata() {
                out.push_str(&format!("   Stratum #{}\n", stratum));
                for (c_idx, c) in tableau.constraints.iter().enumerate() {
                    if rcd.get_stratum(c_idx) == Some(stratum) {
                        out.push_str(&format!(
                            "      {:<w$}[= {}]\n",
                            c.full_name(),
                            c.abbrev(),
                            w = GRAMMAR_NAME_WIDTH
                        ));
                    }
                }
            }
            if opts.include_tableaux {
                out.push_str(&self.pattern_tableaux_and_arguments(
                    tableau, pattern, &rcd, apriori, opts, sections,
                ));
            }
        }
        out
    }

    /// The end of `PrintAlgorithmResults` when `mnuIncludeTableaux` is checked: the
    /// pattern's tableaux, then (`chkArguerOn`) FRed and its mini-tableaux.
    fn pattern_tableaux_and_arguments(
        &self,
        tableau: &Tableau,
        pattern: &[usize],
        rcd: &RCDResult,
        apriori: &[Vec<bool>],
        opts: &FtOptions,
        sections: &mut SectionCounter,
    ) -> String {
        let pattern_tableau = self.pattern_tableau(tableau, pattern);
        let mut out = String::from("\n");
        out.push_str(&para("Tableaux:"));

        let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
        let strata: Vec<usize> = (0..abbrevs.len())
            .map(|c| rcd.get_stratum(c).unwrap_or(0))
            .collect();
        let forms: Vec<TableauxForm> = pattern_tableau
            .forms
            .iter()
            .map(|form| {
                let winner = &form.candidates[form.winner_index()];
                TableauxForm {
                    input: form.input.clone(),
                    winner: winner.form.clone(),
                    winner_violations: winner.violations.clone(),
                    rivals: form
                        .rival_indices()
                        .into_iter()
                        .map(|r| TableauxRival {
                            form: form.candidates[r].form.clone(),
                            violations: form.candidates[r].violations.clone(),
                        })
                        .collect(),
                }
            })
            .collect();
        out.push_str(&print_tableaux(
            TableauxInput {
                abbrevs: &abbrevs,
                strata: &strata,
                forms: &forms,
            },
            TableauxOptions {
                style: TableauStyle::Other,
                axis_mode: opts.axis_mode,
                sort_candidates_by_harmony: opts.sort_candidates_by_harmony,
                exclamation_points: true,
            },
            sections,
        ));

        if opts.include_fred {
            let fred = crate::log::suppressed(|| {
                pattern_tableau.run_fred_with_apriori_verbose(
                    opts.use_mib,
                    apriori,
                    opts.show_details,
                )
            });
            // Each PrintLevel1Header starts with a blank line.
            out.push('\n');
            let mut section = sections.current();
            out.push_str(&fred.format_section_fred(&mut section));
            if opts.include_mini_tableaux && fred.abort.is_none() {
                let minis = rcd.generate_mini_tableaux(&pattern_tableau);
                out.push('\n');
                rcd.fmt_text_mini_tableaux(&mut out, &mut section, &pattern_tableau, &minis);
            }
            *sections = SectionCounter::starting_after(section);
        }
        out
    }

    /// Format the FTSum tab-delimited output.
    ///
    /// Matches VB6 `FSSummary`:
    /// - Header row: `/input1/\t/input2/\t...` (no trailing tab)
    /// - One row per pattern with candidate names (no trailing tab)
    pub fn format_ftsum(&self, tableau: &Tableau) -> String {
        let nf = tableau.forms.len();
        let mut out = String::new();

        // Header row
        for (fi, form) in tableau.forms.iter().enumerate() {
            out.push('/');
            out.push_str(&form.input);
            out.push('/');
            if fi + 1 < nf {
                out.push('\t');
            }
        }
        out.push('\n');

        // One row per pattern
        for pattern in &self.patterns {
            for (fi, &ci) in pattern.iter().enumerate() {
                out.push_str(&tableau.forms[fi].candidates[ci].form);
                if fi + 1 < nf {
                    out.push('\t');
                }
            }
            out.push('\n');
        }

        out
    }

    /// Format the CompactSum tab-delimited output.
    ///
    /// Matches VB6 `CompactFTFile`:
    /// - Collates patterns by distinct surface output sets (ignoring which input each came from)
    /// - Deduplicates rows with identical compact representations
    /// - Each row: `count\tout1\tout2\t...` (trailing tab after each output, matching VB6)
    pub fn format_compact_sum(&self, tableau: &Tableau) -> String {
        let mut compact_valhalla: Vec<String> = Vec::new();

        for pattern in &self.patterns {
            let mut buffer = String::new();
            let mut count = 0usize;

            for (fi, &ci) in pattern.iter().enumerate() {
                let cand_name = &tableau.forms[fi].candidates[ci].form;
                // Check if this output was already recorded from an earlier form in this pattern
                let already_recorded = (0..fi).any(|inner_fi| {
                    let inner_ci = pattern[inner_fi];
                    &tableau.forms[inner_fi].candidates[inner_ci].form == cand_name
                });
                if !already_recorded {
                    buffer.push_str(cand_name);
                    buffer.push('\t');
                    count += 1;
                }
            }

            let full_buffer = format!("{}\t{}", count, buffer);
            if !compact_valhalla.contains(&full_buffer) {
                compact_valhalla.push(full_buffer);
            }
        }

        let mut out = String::new();
        for entry in compact_valhalla {
            out.push_str(&entry);
            out.push('\n');
        }
        out
    }
}

/// The "Constraints" table (header row plus one row per constraint).
fn constraints_table(tableau: &Tableau) -> String {
    let mut rows = vec![["", "Full Name", "Abbr."].map(String::from).to_vec()];
    for (idx, c) in tableau.constraints.iter().enumerate() {
        rows.push(vec![format!("{}.", idx + 1), c.full_name(), c.abbrev()]);
    }
    text_table(&rows)
}

/// The a priori table. VB6 bug reproduced: every data cell is blank.
fn apriori_table(tableau: &Tableau) -> String {
    let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
    let mut rows = vec![std::iter::once(String::new())
        .chain(abbrevs.iter().cloned())
        .collect::<Vec<_>>()];
    for abbrev in &abbrevs {
        let mut row = vec![abbrev.clone()];
        row.resize(abbrevs.len() + 1, String::new());
        rows.push(row);
    }
    text_table(&rows)
}

/// What VB6 prints after the Yes answer to the duplicate-violations prompt.
const MERGE_ANSWER_TEXT: &str = "User elected to address this problem by amalgamating candidates with a single violation profile PARAinto a single virtual candidate.";
/// What VB6 prints after the No answer.
const IGNORE_ANSWER_TEXT: &str = "User elected to ignore this.";

/// `HuntForDuplicateViolations`. VB6 asks the user (merge / ignore / exit); the port takes
/// the answer given in `handling` and says so, as VB6 does.
fn duplicate_violations_section(
    tableau: &Tableau,
    handling: DuplicateHandling,
    sections: &mut SectionCounter,
) -> String {
    let duplicates = find_duplicate_violations(tableau);
    let mut out = String::new();
    for (n, dup) in duplicates.iter().enumerate() {
        let form = &tableau.forms[dup.form];
        let lead = if n == 0 {
            out.push_str(&sections.next_header("Candidates with duplicate violations"));
            "There's a problem with the input file. F"
        } else {
            "Moreover, f"
        };
        out.push_str(&para(&format!(
            "{lead}or input #{}, /{}/, this candidate: PARA   [{}] PARAviolates the same constraints, the same number of times, as this candidate:PARA   [{}]",
            dup.form + 1,
            form.input,
            form.candidates[dup.second].form,
            form.candidates[dup.first].form,
        )));
    }
    if !duplicates.is_empty() {
        out.push_str(&para(match handling {
            DuplicateHandling::Merge => MERGE_ANSWER_TEXT,
            DuplicateHandling::Ignore => IGNORE_ANSWER_TEXT,
        }));
    }
    out
}
