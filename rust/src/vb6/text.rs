//! VB6 text-file primitives for reading input files: byte decoding, `Line Input`,
//! `Trim`, `s.Chomp`/`s.Residue` and `VacuousLine` (`Main.frm:4404`).

/// Windows-1252 code points for bytes 0x80..=0x9F. The five bytes Windows-1252 leaves
/// undefined (0x81, 0x8D, 0x8F, 0x90, 0x9D) map to the matching C1 control code point.
const WINDOWS_1252_HIGH: [char; 32] = [
    '\u{20AC}', '\u{0081}', '\u{201A}', '\u{0192}', '\u{201E}', '\u{2026}', '\u{2020}', '\u{2021}',
    '\u{02C6}', '\u{2030}', '\u{0160}', '\u{2039}', '\u{0152}', '\u{008D}', '\u{017D}', '\u{008F}',
    '\u{0090}', '\u{2018}', '\u{2019}', '\u{201C}', '\u{201D}', '\u{2022}', '\u{2013}', '\u{2014}',
    '\u{02DC}', '\u{2122}', '\u{0161}', '\u{203A}', '\u{0153}', '\u{009D}', '\u{017E}', '\u{0178}',
];

const UTF8_BOM: &[u8] = &[0xEF, 0xBB, 0xBF];

/// Decode the bytes of an input file into text.
///
/// VB6 reads files as Windows-1252 (one char per byte). Modern editors often save UTF-8, so:
/// valid UTF-8 (with an optional BOM, which is stripped) is taken as UTF-8, and anything else
/// is decoded as Windows-1252. Pure-ASCII files decode identically either way.
pub fn decode_input_bytes(bytes: &[u8]) -> String {
    let unbommed = bytes.strip_prefix(UTF8_BOM).unwrap_or(bytes);
    match std::str::from_utf8(unbommed) {
        Ok(text) => text.to_string(),
        Err(_) => decode_windows_1252(bytes),
    }
}

/// Decode Windows-1252 bytes (every byte sequence is valid).
pub fn decode_windows_1252(bytes: &[u8]) -> String {
    bytes
        .iter()
        .map(|&b| match b {
            0x80..=0x9F => WINDOWS_1252_HIGH[usize::from(b - 0x80)],
            _ => char::from(b),
        })
        .collect()
}

/// Split text into lines as VB6 `Line Input` does: a line ends at CR or CRLF.
///
/// Decision on a lone LF: Microsoft documents only CR and CR+LF for `Line Input`, and VB6
/// probably reads a Unix-style file as one long line (then fails). That could not be verified
/// here, so a lone LF is deliberately accepted as a terminator too: it only changes files VB6
/// could not read usefully, and it keeps LF-saved files (web uploads, test fixtures) working.
/// A final terminator does not start another (empty) line; interior empty lines are kept.
pub fn split_lines(text: &str) -> Vec<&str> {
    let mut lines = Vec::new();
    let mut start = 0;
    let bytes = text.as_bytes();
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'\r' || bytes[i] == b'\n' {
            lines.push(&text[start..i]);
            if bytes[i] == b'\r' && bytes.get(i + 1) == Some(&b'\n') {
                i += 1;
            }
            start = i + 1;
        }
        i += 1;
    }
    if start < text.len() {
        lines.push(&text[start..]);
    }
    lines
}

/// VB6 `Trim`: removes leading and trailing spaces only (not tabs or other whitespace).
pub fn trim(s: &str) -> &str {
    s.trim_matches(' ')
}

/// VB6 `VacuousLine`: a line is blank unless some character has code 32 or higher.
/// (A line of spaces is therefore *not* vacuous.)
pub fn is_vacuous_line(line: &str) -> bool {
    line.chars().all(|c| u32::from(c) < 32)
}

/// Split a line into cells with the VB6 `s.Chomp` / `s.Residue` loop
/// (`If CheckThisLine <> "" Then GoTo RestartPoint`).
///
/// `Residue` drops everything through the first tab, so a single trailing tab produces no
/// extra empty cell, while two trailing tabs produce one. The result is never empty for a
/// non-empty line.
pub fn chomp_cells(line: &str) -> Vec<&str> {
    let mut cells = Vec::new();
    let mut rest = line;
    loop {
        match rest.split_once('\t') {
            Some((cell, residue)) => {
                cells.push(cell);
                rest = residue;
            }
            None => {
                cells.push(rest);
                break;
            }
        }
        if rest.is_empty() {
            break;
        }
    }
    cells
}

/// Character count, VB6 `Len` on an ANSI string. Use for column padding instead of `str::len`.
pub fn char_len(s: &str) -> usize {
    s.chars().count()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn utf8_is_kept_and_bom_stripped() {
        assert_eq!(decode_input_bytes("\u{FEFF}ʔa".as_bytes()), "ʔa");
        assert_eq!(decode_input_bytes("ʔa".as_bytes()), "ʔa");
    }

    #[test]
    fn invalid_utf8_decodes_as_windows_1252() {
        // "café", "naïve" and the Euro sign (0x80) are single bytes in Windows-1252.
        assert_eq!(
            decode_input_bytes(b"caf\xE9 na\xEFve \x80 \x93q\x94"),
            "café naïve € \u{201C}q\u{201D}"
        );
    }

    #[test]
    fn line_input_splits_on_cr_crlf_and_lf() {
        assert_eq!(split_lines("a\r\nb\rc\r\n"), vec!["a", "b", "c"]);
        assert_eq!(split_lines("a\r\n\r\nb"), vec!["a", "", "b"]);
        assert_eq!(split_lines("a\nb\n"), vec!["a", "b"]);
        assert!(split_lines("").is_empty());
    }

    #[test]
    fn chomp_cells_drops_exactly_one_trailing_tab() {
        assert_eq!(chomp_cells("a\tb"), vec!["a", "b"]);
        assert_eq!(chomp_cells("a\tb\t"), vec!["a", "b"]);
        assert_eq!(chomp_cells("a\tb\t\t"), vec!["a", "b", ""]);
        assert_eq!(chomp_cells("\ta"), vec!["", "a"]);
    }

    #[test]
    fn vacuous_means_every_char_below_32() {
        assert!(is_vacuous_line("\t\t"));
        assert!(is_vacuous_line(""));
        assert!(!is_vacuous_line("  "));
    }
}
