//! "Ranking Arguments, based on the Fusional Reduction Algorithm" report section.
//!
//! Mirrors the text FRed output written by VB6 `Fred.bas` (`PrintAHeaderForRankingReport`,
//! `FormTheOriginalERCs`, `RecursiveRoutine`, `FusionOfTotalResidue`, `EntailmentCheck`,
//! `ReportResults`), through `PrintPara` / `PrintLevel1Header` / `PrintTextTable`.

use super::classical_html::{html_escape, html_text_table};
use super::text_print::{para, text_table};
use crate::fred::{EntailmentOutcome, FRedResult, FredAbort, FredEvent, FredFailure, w_count};

/// One piece of a trace event's output, rendered as text or as HTML.
enum TracePart {
    /// A `PrintPara` paragraph.
    Para(String),
    /// A set of ERCs: bare lines in text, a one-column `PrintHTMTable` in HTML. `table_rows` is
    /// the number of (empty) rows VB6's HTML table gets when `ercs` is empty.
    Ercs {
        ercs: Vec<String>,
        table_rows: usize,
    },
    /// A blank line (`Print #mTmpFile,`), text only.
    Blank,
}

impl TracePart {
    fn ercs(ercs: Vec<String>) -> Self {
        let table_rows = ercs.len();
        TracePart::Ercs { ercs, table_rows }
    }
}

/// Indent of an ERC listed on its own line (`Print #mTmpFile, "      "; ERC`).
const ERC_INDENT: &str = "      ";

impl FRedResult {
    /// Section title: `PrintAHeaderForRankingReport`.
    const TITLE: &'static str = "Ranking Arguments, based on the Fusional Reduction Algorithm";

    /// The ERCs of `Valhalla` in the order `ReportResults` lists them (Fred.bas:862-885): one
    /// W first, then several, then (failed runs) none.
    pub(crate) fn ercs_in_report_order(&self) -> Vec<String> {
        let groups: [fn(usize) -> bool; 3] = [|w| w == 1, |w| w > 1, |w| w == 0];
        groups
            .into_iter()
            .flat_map(|in_group| {
                self.valhalla
                    .iter()
                    .filter(move |e| in_group(w_count(e)))
                    .cloned()
            })
            .collect()
    }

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

    /// The "Original set of ERCs" table rows, header first (Fred.bas:262-287).
    pub(crate) fn original_ercs_rows(&self) -> Vec<Vec<String>> {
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
        rows
    }

    /// "Original set of ERCs" and its table (Fred.bas:262-287).
    fn original_ercs_text(&self) -> String {
        format!(
            "{}{}",
            para("Original set of ERCs"),
            text_table(&self.original_ercs_rows())
        )
    }

    fn erc_lines(ercs: &[String]) -> String {
        ercs.iter()
            .map(|erc| format!("{ERC_INDENT}{erc}\n"))
            .collect()
    }

    /// The recursive search as `RecursiveRoutine` reports it, as text.
    fn trace_text(&self) -> String {
        self.trace
            .iter()
            .flat_map(|event| self.event_parts(event))
            .map(|part| match part {
                TracePart::Para(text) => para(&text),
                TracePart::Ercs { ercs, .. } => Self::erc_lines(&ercs),
                TracePart::Blank => "\n".to_string(),
            })
            .collect()
    }

    /// The recursive search as HTML: each paragraph a `<p>`, each ERC set the one-column
    /// `PrintHTMTable` VB6 prints in place of the text listing (Fred.bas:292-351, 645).
    pub(crate) fn trace_html(&self) -> String {
        self.trace
            .iter()
            .flat_map(|event| self.event_parts(event))
            .map(|part| match part {
                TracePart::Para(text) => {
                    format!("<p>{}</p>\n", html_escape(&text.replace("PARA", "")))
                }
                TracePart::Ercs { ercs, table_rows } => {
                    let rows: Vec<Vec<String>> = if ercs.is_empty() {
                        vec![vec![String::new()]; table_rows]
                    } else {
                        ercs.into_iter().map(|erc| vec![erc]).collect()
                    };
                    html_text_table(&rows, false)
                }
                TracePart::Blank => String::new(),
            })
            .collect()
    }

    /// One trace event as the paragraphs, ERC listings and blank lines VB6 prints for it.
    fn event_parts(&self, event: &FredEvent) -> Vec<TracePart> {
        let basis = self.basis_name();
        match event {
            FredEvent::Node {
                path,
                from_constraint,
                working_set,
                fusion,
            } => {
                let mut out = vec![TracePart::Para(format!(
                    "Recursive search has now reached this location in the search tree:  {path}"
                ))];
                if let Some((number, abbrev)) = from_constraint {
                    out.push(TracePart::Para(format!(
                        "Current set of ERCs is based on constraint #{number}, {abbrev}"
                    )));
                }
                if let Some(ercs) = working_set {
                    out.push(TracePart::Para(
                        "Working with the following ERC set:".into(),
                    ));
                    out.push(TracePart::ercs(ercs.clone()));
                }
                out.push(TracePart::Blank);
                out.push(TracePart::Para(format!(
                    "   Fusion of this ERC set is:  {fusion}"
                )));
                out
            }
            FredEvent::FusedWithoutW => vec![TracePart::Para(
                "   The fused ERC set has at least one L and no W.  PARA   \
                 This means that the constraints cannot be ranked to derive the outputs specified."
                    .into(),
            )],
            FredEvent::FusedWithoutL => vec![TracePart::Para(NO_L_MESSAGE.into())],
            FredEvent::Residue {
                ercs,
                working_count,
                fusion,
            } => {
                let mut out = vec![
                    TracePart::Para(
                        "   The following ERCs form the total information-loss residue:".into(),
                    ),
                    TracePart::Ercs {
                        ercs: ercs.clone(),
                        table_rows: *working_count,
                    },
                    TracePart::Blank,
                ];
                if !fusion.is_empty() {
                    out.push(TracePart::Para(format!(
                        "   Fusion of total residue:  {fusion}"
                    )));
                }
                out
            }
            // `EntailmentCheck` starts with a blank line, whatever it concludes.
            FredEvent::Entailment(outcome) => {
                let mut out = vec![TracePart::Blank];
                out.extend(Self::entailment_parts(outcome));
                out
            }
            FredEvent::Retained {
                fusion,
                null_residue,
            } => vec![TracePart::Para(if *null_residue {
                format!(
                    "   {fusion} has a null residue PARAand thus may be retained in the {basis} of ERCs."
                )
            } else {
                format!("   Thus it may be retained in the {basis} of ERCs.")
            })],
            FredEvent::NotNovel { path } => vec![TracePart::Para(format!(
                "   ([{path}] not novel so not checked)"
            ))],
        }
    }

    fn entailment_parts(outcome: &EntailmentOutcome) -> Vec<TracePart> {
        let paras = |lines: Vec<String>| lines.into_iter().map(TracePart::Para).collect();
        match outcome {
            EntailmentOutcome::NullResidue => vec![],
            EntailmentOutcome::SkeletalWithoutL { skeletal } => paras(vec![
                format!("   Skeletal basis of the fusion:  {skeletal}"),
                format!(
                    "   {skeletal} has no L's, so it cannot be retained in the Skeletal Basis."
                ),
            ]),
            EntailmentOutcome::SkeletalWithL { skeletal, residue } => paras(vec![
                format!("   Skeletal basis of the fusion:  {skeletal}"),
                format!(
                    "   {skeletal} includes at least one L and thus is not entailed by {residue}."
                ),
            ]),
            // The doubled space after the fusion is in the VB6 string.
            EntailmentOutcome::Entailed { fusion, residue } => paras(vec![format!(
                "   {fusion}  is entailed by {residue} and thus is not a valid conclusion."
            )]),
            EntailmentOutcome::NotEntailed { fusion, residue } => {
                paras(vec![format!("   {fusion} is not entailed by {residue}.")])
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
            out.push_str(&Self::erc_lines(&self.ercs_in_report_order()));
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
const NO_L_MESSAGE: &str = "   The fused ERC set has no L.  PARA   This means that any ranking will work; there are no ranking arguments here.";

impl FredAbort {
    /// The warning `FormTheOriginalERCs` prints before it gives up (`PARA` marks line breaks).
    pub(crate) fn message(&self) -> String {
        match self {
            FredAbort::Unsatisfiable {
                input,
                rival,
                winner,
            } => format!(
                "Warning:  the constraints cannot be ranked because for input PARA/{input}/, \
                 the rival candidate [{rival}] harmonically bounds the winning candidate PARA[{winner}]."
            ),
            // VB6 forgets to insert the input form after "PARA/" (Fred.bas:221); reproduced.
            FredAbort::DuplicateCandidates { rival, winner } => format!(
                "Warning:  the constraint cannot be ranked because for input PARA/, \
                 the rival candidate [{rival}] has the exact same violations as the winning PARAcandidate {winner}."
            ),
            FredAbort::NoLoserPreferred => {
                "None of the constraints prefers a loser, so no ranking is possible or necessary."
                    .to_string()
            }
        }
    }
}
