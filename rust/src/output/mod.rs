//! Report formatting. Each submodule renders one kind of output and names the
//! VB6 module it mirrors. Computation lives in the algorithm modules.

use crate::options::TableauLayout;

pub mod apriori_files;
pub mod classical_html;
pub mod classical_notes;
pub mod classical_text;

/// Broken bar (¦, U+00A6) — used by VB6 as the separator in ranked constraint lists.
pub(crate) const BROKEN_BAR: char = '\u{00A6}';

/// Mark VB6 `PrintTableaux` prints after a rival's fatal violation (`mEx`): `!` normally, a
/// space when the tableau type declines exclamation points (diagnostic tableaux).
pub(crate) const FATAL_MARK: char = '!';
pub(crate) const NO_FATAL_MARK: char = ' ';
pub(crate) mod duplicate_violations;
pub mod factorial_typology;
pub mod fred;
pub mod gla;
pub mod hasse;
pub mod maxent;
pub mod nhg;
pub mod sorted_input;
pub(crate) mod text_print;
pub(crate) mod vb6_tableaux;

/// Settings shared by the text and HTML classical reports (RCD, BCD, LFCD).
#[derive(Clone, Copy)]
pub struct ClassicalReportOptions<'a> {
    /// Full algorithm name for headings, e.g. "Recursive Constraint Demotion".
    pub algorithm_name: &'a str,
    /// Parsed a priori rankings (empty slice = none).
    pub apriori: &'a [Vec<bool>],
    /// Whether to include diagnostic output when ranking fails.
    pub diagnostics: bool,
    /// Axis switching and candidate order of the tableaux.
    pub layout: TableauLayout,
}
