//! Factorial typology reports: the main text report, complete listing,
//! FTSum and CompactSum files. Mirrors VB6 `FactorialTypology.bas` output.

use crate::factorial_typology::{factorial, FactorialTypologyResult};
use crate::tableau::Tableau;

impl FactorialTypologyResult {
    /// Generate formatted text output for factorial typology results.
    ///
    /// Matches VB6 FactorialTypology.bas output format exactly.
    ///
    /// `apriori` is the parsed a priori rankings table (empty slice = none).
    /// `include_full_listing` controls the "Summary results appear at end of file" note
    /// and should match whether `format_full_listing` will be appended.
    pub fn format_output(
        &self,
        tableau: &Tableau,
        filename: &str,
        apriori: &[Vec<bool>],
        include_full_listing: bool,
    ) -> String {
        let mut out = String::new();
        let nf = tableau.forms.len();
        let nc = tableau.constraints.len();
        let np = self.patterns.len();
        let has_apriori = !apriori.is_empty();

        // Section counter (incremented before each PrintLevel1Header call)
        let mut section = 0usize;

        // ── Header ────────────────────────────────────────────────────────────
        // VB6: PrintTopLevelHeader (no filename), then PrintPara for date/version/source
        out.push_str("Results of Factorial Typology Search\n\n");

        let now = chrono::Local::now();
        out.push_str(&format!(
            "{}\n\n",
            now.format("%-m-%-d-%Y, %-I:%M %p")
                .to_string()
                .to_lowercase()
        ));
        out.push_str(crate::VERSION_STRING);
        out.push_str("\n\n");
        out.push_str(&format!("Source file:  {}\n\n\n", filename));

        // ── 1. Constraints ────────────────────────────────────────────────────
        // VB6: PrintLevel1Header("Constraints") then s.PrintTable with 3-col table
        section += 1;
        out.push_str(&format!("\n{}. Constraints\n\n", section));

        // VB6 table col widths: max(header, data) per column.
        // Col 1: number labels ("N."), col 2: full names, col 3: abbreviations.
        let num_digits = nc.to_string().len();
        let col1_w = num_digits + 1; // e.g. "1." = 2, "10." = 3
        let max_full_name = tableau
            .constraints
            .iter()
            .map(|c| c.full_name().len())
            .max()
            .unwrap_or(0)
            .max("Full Name".len());
        let max_abbrev = tableau
            .constraints
            .iter()
            .map(|c| c.abbrev().len())
            .max()
            .unwrap_or(0)
            .max("Abbr.".len());

        // Header row: empty col1, then "Full Name" and "Abbr." headers
        out.push_str(&format!(
            "{:<cw$}  {:<fw$}  {:<aw$}\n",
            "",
            "Full Name",
            "Abbr.",
            cw = col1_w,
            fw = max_full_name,
            aw = max_abbrev,
        ));
        // Data rows
        for (c_idx, constraint) in tableau.constraints.iter().enumerate() {
            let label = format!("{}.", c_idx + 1);
            out.push_str(&format!(
                "{:<cw$}  {:<fw$}  {:<aw$}\n",
                label,
                constraint.full_name(),
                constraint.abbrev(),
                cw = col1_w,
                fw = max_full_name,
                aw = max_abbrev,
            ));
        }
        // s.PrintTable adds 1 trailing blank line
        out.push('\n');

        // ── Post-constraints: a priori section or "All rankings were considered." ──
        if has_apriori {
            // VB6: Form1.PrintOutTheAprioriRankings — uses PrintLevel1Header then table
            section += 1;
            out.push_str(&format!("\n{}. A Priori Rankings\n\n", section));
            out.push_str(
                "In the following table, \"yes\" means that the constraint of the indicated row \n\
                 was marked a priori to dominate the constraint in the given column.\n\n",
            );

            // Build the apriori table. Due to a VB6 bug, all data cells are always blank.
            // Col 1: row labels (abbrevs), col 2..N: column headers (abbrevs), cells = "".
            let abbrevs: Vec<String> =
                tableau.constraints.iter().map(|c| c.abbrev()).collect();
            // Col widths: col1 = max abbrev length; each data col = that col's abbrev length.
            let col1_abbrev_w = abbrevs.iter().map(|a| a.len()).max().unwrap_or(0);
            // Header row
            out.push_str(&format!("{:<w$}", "", w = col1_abbrev_w));
            for abbrev in &abbrevs {
                out.push_str(&format!("  {:<w$}", abbrev, w = abbrev.len()));
            }
            out.push('\n');
            // Data rows (all blank — VB6 bug)
            for row_abbrev in &abbrevs {
                out.push_str(&format!("{:<w$}", row_abbrev, w = col1_abbrev_w));
                for abbrev in &abbrevs {
                    out.push_str(&format!("  {:<w$}", "", w = abbrev.len()));
                }
                out.push('\n');
            }
            out.push_str("\n\n\n");
        } else {
            // VB6: PrintPara("All rankings were considered.") then Print #mTmpFile,
            out.push_str("All rankings were considered.\n");
        }

        // VB6: if full listing, print "Summary results appear at end of file." note
        if include_full_listing {
            out.push_str(
                "\n\nSummary results appear at end of file.  \n\
                 Immediately below are reports on individual patterns generated.\n",
            );
        }

        // ── N. Summary Information ────────────────────────────────────────────
        section += 1;
        out.push_str(&format!("\n\n\n{}. Summary Information\n\n", section));

        let max_grammars = factorial(nc);
        match max_grammars {
            Some(n) => out.push_str(&format!(
                "With {} constraints, the number of logically possible grammars is {}.\n",
                nc, n
            )),
            None => out.push_str(&format!(
                "With {} constraints, the number of logically possible grammars is too large to compute.\n",
                nc
            )),
        }

        out.push_str(&format!("\nThere were {} different output patterns.\n", np));

        if np == 0 {
            out.push_str("No derivable output patterns were found.\n");
            return out;
        }

        // Pattern table — 4 patterns per block
        out.push_str("\nForms marked as winners in the input file are marked with >.\n\n");

        // First col width: "/" + max_input + "/" padded to max_input + 3
        let max_input_width = tableau
            .forms
            .iter()
            .map(|f| f.input.len())
            .max()
            .unwrap_or(0);
        let first_col_width = max_input_width + 4;

        let block_size = 4;
        let mut block_start = 0;
        while block_start < np {
            let block_end = (block_start + block_size).min(np);
            let block = &self.patterns[block_start..block_end];

            // Per-column widths: max(header len, max candidate name) + 2
            let col_widths: Vec<usize> = block
                .iter()
                .enumerate()
                .map(|(bi, _)| {
                    let header_len = format!("Output #{}", block_start + bi + 1).len();
                    let max_cand = block[bi]
                        .iter()
                        .enumerate()
                        .map(|(fi, &ci)| tableau.forms[fi].candidates[ci].form.len())
                        .max()
                        .unwrap_or(0);
                    header_len.max(max_cand) + 2
                })
                .collect();

            // Column headers
            out.push_str(&" ".repeat(first_col_width));
            for (bi, _) in block.iter().enumerate() {
                let header = format!("Output #{}", block_start + bi + 1);
                if bi + 1 < block.len() {
                    out.push_str(&format!("{:<width$}", header, width = col_widths[bi]));
                } else {
                    out.push_str(&header);
                }
            }
            out.push('\n');

            // One row per input form
            for form_idx in 0..nf {
                let form = &tableau.forms[form_idx];
                let input_display = format!("/{}/", form.input);
                out.push_str(&format!(
                    "{:<width$}",
                    input_display,
                    width = first_col_width
                ));

                for (bi, pattern) in block.iter().enumerate() {
                    let cand_idx = pattern[form_idx];
                    let cand_name = &form.candidates[cand_idx].form;
                    // VB6: marks ">" when Valhalla index == 1 (the first/winner candidate).
                    // After InstallTheWinnersAsMereCandidates, position 1 = the first-listed
                    // candidate (index 0 in Rust). This is a known VB6 bug (comment in source:
                    // "This needs fixed: show winners if frequency > 0") — we reproduce it.
                    let marker = if cand_idx == 0 { ">" } else { " " };
                    let cell = format!("{}{}", marker, cand_name);
                    if bi + 1 < block.len() {
                        out.push_str(&format!("{:<width$}", cell, width = col_widths[bi]));
                    } else {
                        out.push_str(&cell);
                    }
                }
                out.push('\n');
            }

            out.push('\n');
            block_start += block_size;
        }

        // ── N. List of Winners ─────────────────────────────────────────────────
        // VB6: PrintLevel1Header("List of Winners"), then per-form / per-candidate output
        section += 1;
        out.push_str(&format!("\n{}. List of Winners\n\n", section));
        out.push_str(
            "The following specifies for each candidate whether there is at least one ranking that derives it:\n\n",
        );

        for (form_idx, form) in tableau.forms.iter().enumerate() {
            // VB6: Print "/input/:  " (with 2 trailing spaces)
            out.push_str(&format!("/{}/:\n", form.input));

            // VB6 iterates candidates in two passes: derivable (yes) first, then
            // non-derivable (no), each group in original file order.
            let print_candidate = |out: &mut String, cand: &crate::tableau::Candidate, derivable: bool| {
                let status = if derivable { "yes" } else { "no" };
                // VB6: "   [rival]:  " + spaces from Len(rival) to 10 + yes/no
                let spaces = 11usize.saturating_sub(cand.form.len());
                out.push_str(&format!(
                    "   [{}]:  {}{}\n",
                    cand.form,
                    " ".repeat(spaces),
                    status,
                ));
            };
            // Derivable candidates first
            for (cand_idx, cand) in form.candidates.iter().enumerate() {
                if self.candidate_derivable[form_idx][cand_idx] {
                    print_candidate(&mut out, cand, true);
                }
            }
            // Non-derivable candidates second
            for (cand_idx, cand) in form.candidates.iter().enumerate() {
                if !self.candidate_derivable[form_idx][cand_idx] {
                    print_candidate(&mut out, cand, false);
                }
            }
            // VB6: no blank line between forms in this section
        }

        // ── N. T-orders ────────────────────────────────────────────────────────
        // VB6 section title is "T-orders" (lowercase s) and uses "factorical" (typo)
        section += 1;
        out.push_str(&format!("\n{}. T-orders\n\n", section));
        out.push_str("The t-order is the set of implications in a factorical typology.\n\n");

        // Always-winning candidates (only one derivable candidate for that form):
        // VB6 uses col headers "Input" and "Output" with raw names (no slashes/brackets)
        let mut always_winners: Vec<(usize, usize)> = Vec::new();
        for form_idx in 0..nf {
            let winning_cands: Vec<usize> = tableau.forms[form_idx]
                .candidates
                .iter()
                .enumerate()
                .filter(|(ci, _)| self.candidate_derivable[form_idx][*ci])
                .map(|(ci, _)| ci)
                .collect();
            if winning_cands.len() == 1 {
                always_winners.push((form_idx, winning_cands[0]));
            }
        }

        if !always_winners.is_empty() {
            out.push_str("For the following input-output pairs, no other candidate ever wins, so they are not reported separately in the t-order:\n\n");
            // VB6 table: col "Input" and "Output", raw names without slashes/brackets
            let col1_w = always_winners
                .iter()
                .map(|(fi, _)| tableau.forms[*fi].input.len())
                .max()
                .unwrap_or(0)
                .max("Input".len());
            let col2_w = always_winners
                .iter()
                .map(|(fi, ci)| tableau.forms[*fi].candidates[*ci].form.len())
                .max()
                .unwrap_or(0)
                .max("Output".len());
            out.push_str(&format!(
                "{:<cw$}  {:<ow$}\n",
                "Input",
                "Output",
                cw = col1_w,
                ow = col2_w,
            ));
            for (form_idx, cand_idx) in &always_winners {
                let form = &tableau.forms[*form_idx];
                out.push_str(&format!(
                    "{:<cw$}  {:<ow$}\n",
                    form.input,
                    form.candidates[*cand_idx].form,
                    cw = col1_w,
                    ow = col2_w,
                ));
            }
            out.push('\n');
        }

        // T-order implication table (VB6: s.PrintTable with 4 cols, dynamic widths)
        if self.torder.is_empty() {
            out.push_str("No t-order implications were found.\n");
        } else {
            let col1_w = self
                .torder
                .iter()
                .map(|e| format!("/{}/", tableau.forms[e.implicator_form].input).len())
                .max()
                .unwrap_or(0)
                .max("If this input".len());
            let col2_w = self
                .torder
                .iter()
                .map(|e| {
                    let f = &tableau.forms[e.implicator_form];
                    format!("[{}]", f.candidates[e.implicator_candidate].form).len()
                })
                .max()
                .unwrap_or(0)
                .max("has this output".len());
            let col3_w = self
                .torder
                .iter()
                .map(|e| format!("/{}/", tableau.forms[e.implicated_form].input).len())
                .max()
                .unwrap_or(0)
                .max("then this input".len());
            let col4_w = self
                .torder
                .iter()
                .map(|e| {
                    let f = &tableau.forms[e.implicated_form];
                    format!("[{}]", f.candidates[e.implicated_candidate].form).len()
                })
                .max()
                .unwrap_or(0)
                .max("has this output".len());

            out.push_str(&format!(
                "{:<c1$}  {:<c2$}  {:<c3$}  {:<c4$}\n",
                "If this input",
                "has this output",
                "then this input",
                "has this output",
                c1 = col1_w,
                c2 = col2_w,
                c3 = col3_w,
                c4 = col4_w,
            ));
            for entry in &self.torder {
                let imp_form = &tableau.forms[entry.implicator_form];
                let imp_cand = &imp_form.candidates[entry.implicator_candidate];
                let ted_form = &tableau.forms[entry.implicated_form];
                let ted_cand = &ted_form.candidates[entry.implicated_candidate];
                out.push_str(&format!(
                    "{:<c1$}  {:<c2$}  {:<c3$}  {:<c4$}\n",
                    format!("/{}/", imp_form.input),
                    format!("[{}]", imp_cand.form),
                    format!("/{}/", ted_form.input),
                    format!("[{}]", ted_cand.form),
                    c1 = col1_w,
                    c2 = col2_w,
                    c3 = col3_w,
                    c4 = col4_w,
                ));
            }
        }

        // Non-implicators: VB6 includes ALL candidates (not just derivable ones)
        // that are not implicators, using raw names without slashes/brackets.
        let implicator_set: Vec<(usize, usize)> = self
            .torder
            .iter()
            .map(|e| (e.implicator_form, e.implicator_candidate))
            .collect();

        let non_implicators: Vec<(usize, usize)> = (0..nf)
            .flat_map(|fi| {
                let imp_set_ref = &implicator_set;
                tableau.forms[fi]
                    .candidates
                    .iter()
                    .enumerate()
                    .filter(move |(ci, _)| !imp_set_ref.contains(&(fi, *ci)))
                    .map(move |(ci, _)| (fi, ci))
                    .collect::<Vec<_>>()
            })
            .collect();

        if !non_implicators.is_empty() {
            out.push_str("\nNothing is implicated by these input-output pairs:\n\n");
            // VB6 table: col "Input" and "Candidate", raw names without slashes/brackets
            let col1_w = non_implicators
                .iter()
                .map(|(fi, _)| tableau.forms[*fi].input.len())
                .max()
                .unwrap_or(0)
                .max("Input".len());
            let col2_w = non_implicators
                .iter()
                .map(|(fi, ci)| tableau.forms[*fi].candidates[*ci].form.len())
                .max()
                .unwrap_or(0)
                .max("Candidate".len());
            out.push_str(&format!(
                "{:<cw$}  {:<ow$}\n",
                "Input",
                "Candidate",
                cw = col1_w,
                ow = col2_w,
            ));
            // VB6 prints non-implicators sorted per form: derivable (yes) first,
            // then non-derivable (no), each group in original file order.
            let print_ni_row = |out: &mut String, form_idx: usize, cand_idx: usize| {
                let form = &tableau.forms[form_idx];
                out.push_str(&format!(
                    "{:<cw$}  {:<ow$}\n",
                    form.input,
                    form.candidates[cand_idx].form,
                    cw = col1_w,
                    ow = col2_w,
                ));
            };
            // Two passes per form (derivable first, then non-derivable)
            for fi in 0..nf {
                for &(f, ci) in &non_implicators {
                    if f == fi && self.candidate_derivable[fi][ci] {
                        print_ni_row(&mut out, fi, ci);
                    }
                }
                for &(f, ci) in &non_implicators {
                    if f == fi && !self.candidate_derivable[fi][ci] {
                        print_ni_row(&mut out, fi, ci);
                    }
                }
            }
            // VB6 adds 2 blank lines after the non-implicators table
            out.push_str("\n\n");
        }

        out
    }

    /// Append the complete listing section: for each pattern, run RCD and show the grammar.
    ///
    /// `section_num` is the 1-based section number for the heading (e.g. 5 or 6 depending
    /// on whether an a priori section was included).
    pub fn format_full_listing(
        &self,
        tableau: &Tableau,
        apriori: &[Vec<bool>],
        section_num: usize,
    ) -> String {
        let nc = tableau.constraints.len();
        let np = self.patterns.len();

        if np == 0 {
            return String::new();
        }

        let mut out = String::new();

        // VB6: PrintLevel1Header adds "\n" before + "N. text\n" + "\n" after
        out.push_str(&format!(
            "\n{}. Complete Listing of Output Patterns\n\n",
            section_num
        ));

        // Width for aligning input column (VB6 uses raw input length, not "/input/" length)
        let max_input_width = tableau.forms.iter().map(|f| f.input.len()).max().unwrap_or(0);

        for (pat_idx, pattern) in self.patterns.iter().enumerate() {
            if pat_idx > 0 {
                out.push_str("\n\n------------------------------------------------------------------------------\n");
            }

            // VB6: PrintPara("OUTPUT SET #N:") adds blank line after
            out.push_str(&format!("OUTPUT SET #{}:\n\n", pat_idx + 1));

            // VB6: "These are the winning outputs.  PARA> specifies..." splits at PARA
            // into two PrintPara calls: first prints the part before PARA + blank line,
            // second prints "> specifies..." + blank line.
            out.push_str(
                "These are the winning outputs.  \n\
                 > specifies outputs marked as winning candidates in the input file.\n\n",
            );

            for (fi, &ci) in pattern.iter().enumerate() {
                let form = &tableau.forms[fi];
                let cand = &form.candidates[ci];
                let input_padded = format!("/{}/", form.input);
                // VB6: ">" is always printed unconditionally (line 1198 of FactorialTypology.bas)
                // VB6: (actual) when candidate index == last candidate (Valhalla == mNumberOfRivals).
                // This only triggers when VB6's InstallTheWinnersAsMereCandidates ran properly,
                // which requires the first-listed candidate (mWinner) to have frequency > 0.
                // When the first-listed candidate has freq=0, the install doesn't mark a winner
                // and the condition is never met.
                let is_actual = ci == form.candidates.len() - 1
                    && form.candidates[0].frequency > 0.0;
                let actual_label = if is_actual { " (actual)" } else { "" };
                // VB6: candidate + " " + optional(" (actual)") — note trailing space always present
                out.push_str(&format!(
                    "   {:<width$} -->  >{} {}\n",
                    input_padded,
                    cand.form,
                    actual_label,
                    width = max_input_width + 4,
                ));
            }

            out.push('\n');

            // Run RCD with this pattern's candidates as winners
            let rcd = tableau.run_rcd_with_winner_indices(pattern, apriori);

            out.push_str("Grammar:\n\n");
            for stratum in 1..=rcd.num_strata() {
                out.push_str(&format!("   Stratum #{}\n", stratum));
                for c_idx in 0..nc {
                    if rcd.get_stratum(c_idx) == Some(stratum) {
                        let c = &tableau.constraints[c_idx];
                        out.push_str(&format!(
                            "      {:<42}[= {}]\n",
                            c.full_name(),
                            c.abbrev()
                        ));
                    }
                }
            }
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
