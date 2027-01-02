//! The two a priori rankings files the A Priori Rankings menu writes as `<name>APriori.txt`:
//!
//! - the blank template of "Make or edit a file containing a priori rankings"
//!   (`APrioriRankings.bas:56-68`);
//! - "Use strata obtained in ranking to construct a priori ranking file"
//!   (`APrioriRankings.bas:PrintAPrioriRankingsConvertedFromStrataAsTable`).
//!
//! A nonblank cell means the column constraint dominates the row constraint.

use crate::tableau::Tableau;

/// Header of tab + each abbreviation, then each abbreviation followed by one tab per constraint.
pub fn apriori_template(tableau: &Tableau) -> String {
    let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
    let mut out = String::new();
    for abbrev in &abbrevs {
        out.push('\t');
        out.push_str(abbrev);
    }
    out.push('\n');
    for abbrev in &abbrevs {
        out.push_str(abbrev);
        out.push_str(&"\t".repeat(abbrevs.len()));
        out.push('\n');
    }
    out
}

/// The strata of a ranking as a priori rankings: constraints in stratum order on both axes,
/// and `1` where the row constraint's stratum is above the column constraint's.
/// `strata[i]` is constraint `i`'s 1-based stratum.
pub fn apriori_from_strata(tableau: &Tableau, strata: &[usize]) -> String {
    let abbrevs: Vec<String> = tableau.constraints.iter().map(|c| c.abbrev()).collect();
    let stratum_count = strata.iter().copied().max().unwrap_or(0);
    // VB6 loops stratum by stratum, then constraint by constraint within each.
    let order: Vec<usize> = (1..=stratum_count)
        .flat_map(|s| (0..abbrevs.len()).filter(move |&c| strata[c] == s))
        .collect();

    let mut out = String::new();
    for &c in &order {
        out.push('\t');
        out.push_str(&abbrevs[c]);
    }
    out.push('\n');
    for &row in &order {
        out.push_str(&abbrevs[row]);
        for &col in &order {
            out.push('\t');
            if strata[row] < strata[col] {
                out.push('1');
            }
        }
        out.push('\n');
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    const TINY: &str = include_str!("../../../examples/TinyIllustrativeFile.txt");

    #[test]
    fn template_has_a_blank_cell_per_pair() {
        let tableau = Tableau::parse(TINY).unwrap();
        assert_eq!(
            apriori_template(&tableau),
            "\t*NoOns\t*Coda\tMax\tDep\n\
             *NoOns\t\t\t\t\n\
             *Coda\t\t\t\t\n\
             Max\t\t\t\t\n\
             Dep\t\t\t\t\n"
        );
    }

    #[test]
    fn strata_file_orders_by_stratum_and_marks_domination() {
        let tableau = Tableau::parse(TINY).unwrap();
        // Max and *NoOns on top, *Coda below, Dep at the bottom.
        let text = apriori_from_strata(&tableau, &[1, 2, 1, 3]);
        assert_eq!(
            text,
            "\t*NoOns\tMax\t*Coda\tDep\n\
             *NoOns\t\t\t1\t1\n\
             Max\t\t\t1\t1\n\
             *Coda\t\t\t\t1\n\
             Dep\t\t\t\t\n"
        );
    }
}
