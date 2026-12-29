//! "Ranking Arguments, based on the Fusional Reduction Algorithm" report section.
//!
//! Mirrors the text FRed output written by VB6 `Fred.bas` (`PrintAHeaderForRankingReport`,
//! `FormTheOriginalERCs`, `RecursiveRoutine`, `FusionOfTotalResidue`, `EntailmentCheck`,
//! `ReportResults`), through `PrintPara` / `PrintLevel1Header` / `PrintTextTable`.

use super::text_print::{para, text_table};
use crate::fred::{w_count, EntailmentOutcome, FRedResult, FredAbort, FredEvent, FredFailure};

/// Indent of an ERC listed on its own line (`Print #mTmpFile, "      "; ERC`).
const ERC_INDENT: &str = "      ";

impl FRedResult {
    /// Section title: `PrintAHeaderForRankingReport`.
    const TITLE: &'static str = "Ranking Arguments, based on the Fusional Reduction Algorithm";

    pub(crate) fn basis_name(&self) -> &'static str {
        if self.use_skeletal_basis {
            "Skeletal Basis"
        } else {
            "Most Informative Basis"
        }
    }

    /// Format the FRed section of the text report. `section` is the running level-1 heading
    /// number; it advances for the section itself and, with detailed arguments, for the
    /// "Final result" heading (`PrintLevel1Header` bumps `gLevel1HeadingNumber`).
    pub(crate) fn format_section_fred(&self, section: &mut usize) -> String {
        *section += 1;
        let mut out = format!("{}. {}\n\n", section, Self::TITLE);

        let purpose = if self.use_skeletal_basis {
            "keep each final ranking argument as pithy as possible"
        } else {
            "minimize the set of final ranking arguments"
        };
        out.push_str(&para(&format!(
            "This run sought to obtain the {}, intended to {purpose}.",
            self.basis_name()
        )));

        // `FormTheOriginalERCs` failed: say why and give up (Fred.bas:188-259).
        if let Some(abort) = &self.abort {
            out.push_str(&para(&abort.message()));
            return out;
        }

        if self.verbose {
            out.push_str(&self.original_ercs_text());
            out.push_str(&para("Recursive ranking search"));
            out.push_str(&self.trace_text());
        } else if self.failure_kind == Some(FredFailure::NoL) {
            out.push_str(&para(NO_L_MESSAGE));
        }
        out.push_str(&self.report_results_text(section));
        out
    }

    /// The text of the verbose detail alone (original ERCs and search tree), for formats that
    /// show it as preformatted text.
    pub(crate) fn detail_text(&self) -> String {
        if !self.verbose || self.abort.is_some() {
            return String::new();
        }
        format!(
            "{}{}{}",
            self.original_ercs_text(),
            para("Recursive ranking search"),
            self.trace_text()
        )
    }

    /// "Original set of ERCs" and its table (Fred.bas:262-287).
    fn original_ercs_text(&self) -> String {
        let mut rows = vec![vec![
            "Index".to_string(),
            "ERC".to_string(),
            "Reason".to_string(),
        ]];
        rows.extend(
            self.original_ercs
                .iter()
                .enumerate()
                .map(|(i, o)| vec![(i + 1).to_string(), o.erc.clone(), o.evidence.clone()]),
        );
        format!("{}{}", para("Original set of ERCs"), text_table(&rows))
    }

    fn erc_lines(ercs: &[String]) -> String {
        ercs.iter()
            .map(|erc| format!("{ERC_INDENT}{erc}\n"))
            .collect()
    }

    /// The recursive search as `RecursiveRoutine` reports it.
    fn trace_text(&self) -> String {
        self.trace
            .iter()
            .map(|event| self.event_text(event))
            .collect()
    }

    fn event_text(&self, event: &FredEvent) -> String {
        let basis = self.basis_name();
        match event {
            FredEvent::Node {
                path,
                from_constraint,
                working_set,
                fusion,
            } => {
                let mut out = para(&format!(
                    "Recursive search has now reached this location in the search tree:  {path}"
                ));
                if let Some((number, abbrev)) = from_constraint {
                    out.push_str(&para(&format!(
                        "Current set of ERCs is based on constraint #{number}, {abbrev}"
                    )));
                }
                if let Some(ercs) = working_set {
                    out.push_str(&para("Working with the following ERC set:"));
                    out.push_str(&Self::erc_lines(ercs));
                }
                out.push('\n');
                out.push_str(&para(&format!("   Fusion of this ERC set is:  {fusion}")));
                out
            }
            FredEvent::FusedWithoutW => para(
                "   The fused ERC set has at least one L and no W.  PARA   \
                 This means that the constraints cannot be ranked to derive the outputs specified.",
            ),
            FredEvent::FusedWithoutL => para(NO_L_MESSAGE),
            FredEvent::Residue { ercs, fusion } => {
                let mut out =
                    para("   The following ERCs form the total information-loss residue:");
                out.push_str(&Self::erc_lines(ercs));
                out.push('\n');
                if !fusion.is_empty() {
                    out.push_str(&para(&format!("   Fusion of total residue:  {fusion}")));
                }
                out
            }
            // `EntailmentCheck` starts with a blank line, whatever it concludes.
            FredEvent::Entailment(outcome) => format!("\n{}", Self::entailment_text(outcome)),
            FredEvent::Retained {
                fusion,
                null_residue,
            } => {
                if *null_residue {
                    para(&format!("   {fusion} has a null residue PARAand thus may be retained in the {basis} of ERCs."))
                } else {
                    para(&format!(
                        "   Thus it may be retained in the {basis} of ERCs."
                    ))
                }
            }
            FredEvent::NotNovel { path } => {
                para(&format!("   ([{path}] not novel so not checked)"))
            }
        }
    }

    fn entailment_text(outcome: &EntailmentOutcome) -> String {
        match outcome {
            EntailmentOutcome::NullResidue => String::new(),
            EntailmentOutcome::SkeletalWithoutL { skeletal } => format!(
                "{}{}",
                para(&format!("   Skeletal basis of the fusion:  {skeletal}")),
                para(&format!(
                    "   {skeletal} has no L's, so it cannot be retained in the Skeletal Basis."
                )),
            ),
            EntailmentOutcome::SkeletalWithL { skeletal, residue } => format!(
                "{}{}",
                para(&format!("   Skeletal basis of the fusion:  {skeletal}")),
                para(&format!(
                    "   {skeletal} includes at least one L and thus is not entailed by {residue}."
                )),
            ),
            // The doubled space after the fusion is in the VB6 string.
            EntailmentOutcome::Entailed { fusion, residue } => para(&format!(
                "   {fusion}  is entailed by {residue} and thus is not a valid conclusion."
            )),
            EntailmentOutcome::NotEntailed { fusion, residue } => {
                para(&format!("   {fusion} is not entailed by {residue}."))
            }
        }
    }

    /// `ReportResults` (Fred.bas:540-610).
    fn report_results_text(&self, section: &mut usize) -> String {
        let mut out = String::from("\n");
        if self.verbose {
            *section += 1;
            out.push_str(&format!(
                "\n{}. Ranking argumentation:  Final result\n\n",
                section
            ));
        }

        if self.failure {
            out.push_str(&para(
                "The constraints cannot be ranked to yield the desired outcomes.",
            ));
            if self.verbose {
                out.push_str(&para("Here are the ERCs found up to the point of failure."));
            }
        } else if self.verbose {
            out.push_str(&para(&format!(
                "The following set of ERCs forms the {} for the ERC set as a whole, \
                 PARAand thus encapsulates the available ranking information.",
                self.basis_name()
            )));
        }

        // Verbose: the bare ERCs, in the order of the rankings below; for failed runs those
        // with no W come last.
        if self.verbose {
            let groups: [fn(usize) -> bool; 3] = [|w| w == 1, |w| w > 1, |w| w == 0];
            for in_group in groups {
                let ercs: Vec<String> = self
                    .valhalla
                    .iter()
                    .filter(|e| in_group(w_count(e)))
                    .cloned()
                    .collect();
                out.push_str(&Self::erc_lines(&ercs));
            }
        }

        out.push('\n');
        out.push_str(&para("The final rankings obtained are as follows:"));

        // The nice simple results first, followed by the messy ones.
        let (simple, messy) = self.ranking_groups();
        for ranking in &simple {
            out.push_str(&format!("{ERC_INDENT}{ranking}\n"));
        }
        out.push('\n');
        for ranking in &messy {
            out.push_str(&format!("{ERC_INDENT}{ranking}\n"));
        }
        // The blank line that precedes the next section's heading.
        out.push('\n');
        out
    }
}

/// Fred.bas:377: printed whether or not the argument details are on.
const NO_L_MESSAGE: &str =
    "   The fused ERC set has no L.  PARA   This means that any ranking will work; there are no ranking arguments here.";

impl FredAbort {
    /// The warning `FormTheOriginalERCs` prints before it gives up (`PARA` marks line breaks).
    pub(crate) fn message(&self) -> String {
        match self {
            FredAbort::Unsatisfiable { input, rival, winner } => format!(
                "Warning:  the constraints cannot be ranked because for input PARA/{input}/, \
                 the rival candidate [{rival}] harmonically bounds the winning candidate PARA[{winner}]."
            ),
            // VB6 forgets to insert the input form after "PARA/" (Fred.bas:221); reproduced.
            FredAbort::DuplicateCandidates { rival, winner } => format!(
                "Warning:  the constraint cannot be ranked because for input PARA/, \
                 the rival candidate [{rival}] has the exact same violations as the winning PARAcandidate {winner}."
            ),
            FredAbort::NoLoserPreferred => {
                "None of the constraints prefers a loser, so no ranking is possible or necessary.".to_string()
            }
        }
    }
}

impl FRedResult {
    /// Standalone FRed report for download: the usual "Results of Applying ... to <file>"
    /// title (as `fmt_text_header` writes for the classical reports), then the FRed section.
    pub(crate) fn format_report(&self, filename: &str) -> String {
        let mut section = 0;
        format!(
            "Results of Applying the Fusional Reduction Algorithm to {filename}\n\n\n{}",
            self.format_section_fred(&mut section)
        )
    }
}
