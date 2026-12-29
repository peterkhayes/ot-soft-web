//! "Ranking Arguments, based on FRed" report section.
//!
//! Mirrors the FRed output written by VB6 `Fred.bas`.

use crate::fred::FRedResult;
use crate::fred::w_count;

impl FRedResult {
    /// Format Section 4 of the RCD output: "Ranking Arguments, based on FRed".
    pub(crate) fn format_section_fred(&self, section_num: usize) -> String {
        let mut out = String::new();

        let basis_name = if self.use_skeletal_basis {
            "Skeletal Basis"
        } else {
            "Most Informative Basis"
        };
        let purpose = if self.use_skeletal_basis {
            "keep each final ranking argument as pithy as possible"
        } else {
            "minimize the set of final ranking arguments"
        };

        out.push_str(&format!("{}. Ranking Arguments, based on the Fusional Reduction Algorithm\n\n", section_num));
        out.push_str(&format!(
            "This run sought to obtain the {basis_name}, intended to {purpose}.\n\n\n\n"
        ));

        // Include verbose detail text (original ERC set + recursive search tree)
        if !self.detail_text.is_empty() {
            out.push_str(&self.detail_text);
            out.push_str("\n\nRanking argumentation:  Final result\n\n");
        }

        if self.failure {
            out.push_str(
                "The constraints cannot be ranked to yield the desired outcomes.\n\n",
            );
        } else if !self.detail_text.is_empty() {
            let basis_name_full = if self.use_skeletal_basis { "Skeletal Basis" } else { "Most Informative Basis" };
            out.push_str(&format!(
                "The following set of ERCs forms the {} for the ERC set as a whole, \
                 and thus encapsulates the available ranking information.\n\n",
                basis_name_full
            ));
        }

        out.push_str("The final rankings obtained are as follows:\n\n");

        // WCount == 1 first (simple "A >> B" form)
        for erc in &self.valhalla {
            if w_count(erc) == 1 {
                out.push_str(&format!(
                    "      {} >> {}\n",
                    self.constraint_set_string(erc, 'W'),
                    self.constraint_set_string(erc, 'L'),
                ));
            }
        }
        // Blank line after WCount=1 section (matches VB6's `Print #mTmpFile,`).
        out.push('\n');

        // WCount > 1 next ("At least one of {…} >> {…}" form)
        for erc in &self.valhalla {
            if w_count(erc) > 1 {
                out.push_str(&format!(
                    "      {} >> {}\n",
                    self.constraint_set_string(erc, 'W'),
                    self.constraint_set_string(erc, 'L'),
                ));
            }
        }

        // Final blank line to complete 2 blank lines total at the section end.
        out.push('\n');
        out
    }
}
