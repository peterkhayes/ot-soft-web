//! A priori constraint rankings
//!
//! Supports parsing of tab-delimited a priori rankings files and enforcement
//! of those rankings within RCD, LFCD, FT and GLA.
//!
//! File format (same as VB6 APrioriRankings.bas):
//!
//! ```text
//! [tab]  Abbr1  [tab]  Abbr2  [tab]  ...
//! Abbr1  [tab]  [1?]   [tab]  [1?]   [tab]  ...
//! Abbr2  [tab]  [1?]   [tab]  [1?]   [tab]  ...
//! ...
//! ```
//!
//! A non-empty cell at row i / column j means constraint i a priori dominates
//! constraint j (i >> j). Like VB6 (`s.Chomp`), cells and labels are never trimmed:
//! a cell holding only a space, or `0`, still means domination.

use crate::error::OtError;

/// Suffix VB6 appends to `gFileName` to find the a priori rankings file.
const APRIORI_FILE_SUFFIX: &str = "APriori.txt";

/// The file names VB6 puts in its a priori dialogs.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct AprioriFileNames {
    /// The input file, `gFileName + gFileSuffix`.
    pub input: String,
    /// The a priori file, `gFileName + "APriori.txt"`.
    pub apriori: String,
}

impl AprioriFileNames {
    /// Names for an input file called `input_name` (with its extension): the a priori file is
    /// the input's stem plus `APriori.txt`.
    pub fn for_input(input_name: &str) -> Self {
        let stem = match input_name.rfind('.') {
            Some(dot) if dot > 0 => &input_name[..dot],
            _ => input_name,
        };
        AprioriFileNames {
            input: input_name.to_string(),
            apriori: format!("{stem}{APRIORI_FILE_SUFFIX}"),
        }
    }
}

/// Outcome of reading an a priori rankings file.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct AprioriRankings {
    /// `table[i][j] = true` when constraint `i` a priori dominates constraint `j`. Empty when
    /// there are no a priori rankings (none given, or VB6 gave up on the file and went on
    /// without them).
    pub table: Vec<Vec<bool>>,
    /// VB6 MsgBox texts shown while reading the file (at most one).
    pub warnings: Vec<String>,
    /// An a priori file was supplied, whether or not it could be used.
    pub requested: bool,
}

impl AprioriRankings {
    /// "Proceed without a priori rankings", telling the user why.
    fn rejected(warning: String) -> Self {
        AprioriRankings {
            table: Vec::new(),
            warnings: vec![warning],
            requested: true,
        }
    }

    /// The table for RCD. Where other algorithms go on without a rejected file, RCD stops with
    /// "Program error ... 72078" (`RecursiveConstraintDemotion.bas:77` refers to a menu that does
    /// not exist in that module).
    pub(crate) fn for_rcd(self) -> Result<Vec<Vec<bool>>, OtError> {
        if self.requested && self.table.is_empty() {
            let reason = self.warnings.into_iter().next().unwrap_or_default();
            return Err(OtError::AprioriRejected { reason });
        }
        Ok(self.table)
    }
}

/// VB6 `Str` of a positive number: a leading space replaces the sign.
fn vb6_str(n: usize) -> String {
    format!(" {n}")
}

/// Split text into lines the way VB6 `Line Input` reads them: CR, LF and CRLF all end a line,
/// and a final terminator does not start another line. Empty lines are kept.
fn vb6_lines(text: &str) -> Vec<&str> {
    let mut lines = Vec::new();
    let mut start = 0;
    let bytes = text.as_bytes();
    let mut i = 0;
    while i < bytes.len() {
        match bytes[i] {
            b'\n' | b'\r' => {
                lines.push(&text[start..i]);
                if bytes[i] == b'\r' && bytes.get(i + 1) == Some(&b'\n') {
                    i += 1;
                }
                start = i + 1;
            }
            _ => {}
        }
        i += 1;
    }
    if start < text.len() {
        lines.push(&text[start..]);
    }
    lines
}

/// The tab-separated cells of a line; cells past the end read as empty (VB6 `Chomp`/`Residue`).
fn cell(fields: &[&str], index: usize) -> String {
    fields.get(index).copied().unwrap_or("").to_string()
}

/// Parse an a priori rankings file.
///
/// `files`: the file names quoted in warnings.
/// `names`: the constraint names the file's column headers and row labels must match, in order.
/// VB6 passes abbreviations (LFCD, through a swapped call at `Main.frm:5298`, passes full names).
///
/// VB6 `ReadAPrioriRankingsAsTable` returns False on these, and the run then goes on with no a
/// priori rankings (an empty `table`):
/// - a column header or row label that differs from the constraint name (warning),
/// - a constraint that dominates itself (warning),
/// - two constraints that dominate each other (warning),
/// - fewer lines than the constraint count plus one: `Line Input` runs off the end of the file
///   and the error handler has no matching case, so VB6 gives up silently.
///
/// A circular chain of dominations is fatal in VB6 (`End`): `OtError::AprioriCircular`.
///
/// Blank `text` means no a priori rankings were supplied.
pub fn parse_apriori(
    text: &str,
    names: &[String],
    files: &AprioriFileNames,
) -> Result<AprioriRankings, OtError> {
    let AprioriFileNames {
        input: input_file,
        apriori: apriori_file,
    } = files;
    let nc = names.len();
    if text.trim().is_empty() || nc == 0 {
        return Ok(AprioriRankings::default());
    }

    let lines = vb6_lines(text);
    if lines.len() < nc + 1 {
        return Ok(AprioriRankings {
            requested: true,
            ..AprioriRankings::default()
        });
    }

    // ── Header row: nothing in the corner, then one name per constraint ──────
    let header: Vec<&str> = lines[0].split('\t').collect();
    for (i, expected) in names.iter().enumerate() {
        let actual = cell(&header, i + 1);
        if actual != *expected {
            return Ok(AprioriRankings::rejected(format!(
                "Sorry, I can't do a priori rankings.  In your a priori rankings \
                 file, {apriori_file}, column {}, you have \
                 the constraint name {actual}, but in the input file \
                 {input_file}, the constraint that appears in this order is \
                 {expected}. Please fix the file {apriori_file} before \
                 proceeding further.  [Additional note 1/25/13:  trying running your file \
                 from a tabbed text format input file; this seems to be a hard (to me) \
                 problem caused by changes in Windows.]",
                vb6_str(i + 2)
            )));
        }
    }

    // ── Data rows ─────────────────────────────────────────────────────────────
    let mut table = vec![vec![false; nc]; nc];
    for (i, expected) in names.iter().enumerate() {
        let fields: Vec<&str> = lines[i + 1].split('\t').collect();
        let label = cell(&fields, 0);
        if label != *expected {
            return Ok(AprioriRankings::rejected(format!(
                "Sorry, I can't do a priori rankings.  In your a priori rankings \
                 file, {apriori_file}, row {}, you have \
                 the constraint name {label}, but in the input file \
                 {input_file}, the constraint that appears in this order is \
                 {expected}. Please fix the file {apriori_file} if you want \
                 a priori rankings; for now, I will proceed without it.",
                vb6_str(i + 2)
            )));
        }
        for (j, dominates) in table[i].iter_mut().enumerate() {
            *dominates = !cell(&fields, j + 1).is_empty();
        }
    }

    // ── Validation ────────────────────────────────────────────────────────────

    // No self-domination
    if let Some(i) = (0..nc).find(|&i| table[i][i]) {
        return Ok(AprioriRankings::rejected(format!(
            "Error:  your a priori rankings table, {apriori_file}, posits a \
             constraint, {}, that a priori dominates itself. Please fix this problem if you \
             want a priori rankings; for now, I will proceed without them.",
            names[i]
        )));
    }

    // No mutual domination (first offending pair in row-major order)
    let mutual = (0..nc)
        .flat_map(|i| (0..nc).map(move |j| (i, j)))
        .find(|&(i, j)| table[i][j] && table[j][i]);
    if let Some((i, j)) = mutual {
        return Ok(AprioriRankings::rejected(format!(
            "Error:  in your a priori rankings table, {apriori_file}, the \
             constraint {} is posited to dominate the constraint {} and vice versa, which is \
             impossible. Please fix this problem if you want a priori rankings; for now, I \
             will proceed without them.",
            names[i], names[j]
        )));
    }

    // No circular chains (mini-RCD over the a priori table): VB6 ends the program.
    if has_circular_chain(&table, nc) {
        return Err(OtError::AprioriCircular);
    }

    Ok(AprioriRankings {
        table,
        warnings: Vec::new(),
        requested: true,
    })
}

/// Detect circular chains in an a priori table using a simplified RCD.
///
/// Reproduces VB6 APrioriRankings.bas:FindAPrioriContradiction
fn has_circular_chain(table: &[Vec<bool>], nc: usize) -> bool {
    let mut ranked = vec![false; nc];
    let mut remaining = nc;

    loop {
        if remaining == 0 {
            return false; // All ranked — no contradiction
        }

        // Mark constraints demotable if any unranked constraint dominates them
        let mut demotable = vec![false; nc];
        for i in 0..nc {
            if !ranked[i] {
                for j in 0..nc {
                    if !ranked[j] && table[i][j] {
                        demotable[j] = true;
                    }
                }
            }
        }

        // Install non-demotable unranked constraints
        let mut installed_any = false;
        for i in 0..nc {
            if !ranked[i] && !demotable[i] {
                ranked[i] = true;
                remaining -= 1;
                installed_any = true;
            }
        }

        if !installed_any {
            return true; // Stuck — circular chain detected
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn names(names: &[&str]) -> Vec<String> {
        names.iter().map(|s| s.to_string()).collect()
    }

    fn test_files() -> AprioriFileNames {
        AprioriFileNames::for_input("My.File.txt")
    }

    fn parse(text: &str, constraint_names: &[&str]) -> AprioriRankings {
        parse_apriori(text, &names(constraint_names), &test_files()).unwrap()
    }

    fn assert_rejected(rankings: &AprioriRankings, expected_text: &str) {
        assert!(rankings.table.is_empty());
        assert_eq!(rankings.warnings.len(), 1);
        assert!(
            rankings.warnings[0].contains(expected_text),
            "{:?} lacks {expected_text:?}",
            rankings.warnings[0]
        );
    }

    #[test]
    fn empty_text_means_none() {
        assert_eq!(parse("", &["A", "B"]), AprioriRankings::default());
    }

    #[test]
    fn valid_table() {
        let result = parse("\tA\tB\nA\t\t1\nB\t\t\n", &["A", "B"]);
        assert!(result.warnings.is_empty());
        assert_eq!(result.table, vec![vec![false, true], vec![false, false]]);
    }

    #[test]
    fn any_nonempty_cell_dominates_untrimmed() {
        // VB6 `Chomp` does not trim: "0" and " " both count.
        let result = parse("\tA\tB\tC\nA\t\t0\t \nB\t\t\t\nC\t\t\t\n", &["A", "B", "C"]);
        assert_eq!(
            result.table,
            vec![vec![false, true, true], vec![false; 3], vec![false; 3]]
        );
    }

    #[test]
    fn file_names_derive_from_input_name() {
        let files = AprioriFileNames::for_input("My.File.txt");
        assert_eq!(files.input, "My.File.txt");
        assert_eq!(files.apriori, "My.FileAPriori.txt");
        assert_eq!(
            AprioriFileNames::for_input("noext").apriori,
            "noextAPriori.txt"
        );
    }

    #[test]
    fn header_mismatch_warns_with_vb6_text() {
        let result = parse("\tA\tX\nA\t\t\nB\t\t\n", &["A", "B"]);
        assert_rejected(&result, "column  3, you have the constraint name X, but");
        assert_rejected(
            &result,
            "the constraint that appears in this order is B. Please fix",
        );
    }

    #[test]
    fn row_label_mismatch_warns() {
        let result = parse("\tA\tB\nA\t\t\nX\t\t\n", &["A", "B"]);
        assert_rejected(&result, "row  3, you have the constraint name X");
    }

    #[test]
    fn labels_are_not_trimmed() {
        let result = parse("\tA \tB\nA\t\t\nB\t\t\n", &["A", "B"]);
        assert_rejected(&result, "column  2, you have the constraint name A ,");
    }

    #[test]
    fn self_and_mutual_domination_warn() {
        assert_rejected(
            &parse("\tA\tB\nA\t1\t\nB\t\t\n", &["A", "B"]),
            "posits a constraint, A, that a priori dominates itself",
        );
        assert_rejected(
            &parse("\tA\tB\nA\t\t1\nB\t1\t\n", &["A", "B"]),
            "the constraint A is posited to dominate the constraint B and vice versa",
        );
    }

    #[test]
    fn too_few_lines_is_silent() {
        assert_eq!(
            parse("\tA\tB\nA\t\t1\n", &["A", "B"]),
            AprioriRankings {
                requested: true,
                ..AprioriRankings::default()
            }
        );
    }

    #[test]
    fn circular_chain_is_an_error() {
        let text = "\tA\tB\tC\nA\t\t1\t\nB\t\t\t1\nC\t1\t\t\n";
        let err = parse_apriori(text, &names(&["A", "B", "C"]), &test_files()).unwrap_err();
        assert_eq!(err.code(), "apriori_circular");
    }

    #[test]
    fn crlf_and_trailing_newline() {
        let result = parse("\tA\tB\r\nA\t\t1\r\nB\t\t\r\n", &["A", "B"]);
        assert_eq!(result.table, vec![vec![false, true], vec![false, false]]);
    }

    #[test]
    fn rcd_stops_where_others_warn() {
        let tiny = std::fs::read_to_string("../examples/TinyIllustrativeFile.txt").unwrap();
        let bad = "\tX\n\n\n\n\n";
        let lfcd = crate::run_lfcd(&tiny, "Tiny.txt", bad).unwrap().warnings();
        assert!(lfcd[0].contains("file, TinyAPriori.txt, column"));
        assert!(lfcd[0].contains("in the input file Tiny.txt, the constraint"));
        let rcd_error = |apriori| crate::run_rcd(&tiny, "Tiny.txt", apriori).err().unwrap();
        assert_eq!(rcd_error(bad).code(), "apriori_rejected");
        assert!(
            rcd_error(bad)
                .to_string()
                .contains("file, TinyAPriori.txt, column")
        );
        assert_eq!(
            crate::run_factorial_typology(
                &tiny,
                "Tiny.txt",
                bad,
                &crate::options::FtOptions::default()
            )
            .unwrap()
            .warnings()
            .len(),
            1
        );
        // Too few lines: no warning, but RCD still stops.
        let short = "\t*NoOns\n";
        assert_eq!(rcd_error(short).code(), "apriori_rejected");
        assert!(
            crate::run_lfcd(&tiny, "Tiny.txt", short)
                .unwrap()
                .warnings()
                .is_empty()
        );
    }
}
