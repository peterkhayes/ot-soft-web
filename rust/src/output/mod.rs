//! Report formatting. Each submodule renders one kind of output and names the
//! VB6 module it mirrors. Computation lives in the algorithm modules.

pub mod classical_html;
pub mod classical_notes;
pub mod classical_text;

/// Broken bar (¦, U+00A6) — used by VB6 as the separator in ranked constraint lists.
pub(crate) const BROKEN_BAR: char = '\u{00A6}';
pub mod factorial_typology;
pub mod fred;
pub mod gla;
pub mod hasse;
pub mod maxent;
pub mod nhg;
pub mod sorted_input;
