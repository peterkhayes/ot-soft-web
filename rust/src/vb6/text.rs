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

use crate::OtError;
use std::str::FromStr;

const UTF8_BOM: &[u8] = &[0xEF, 0xBB, 0xBF];

/// The meta tag Rust-generated HTML declares its charset with. [`encode_html_output`] rewrites
/// it to match the output encoding. (VB6's HTML declares no charset at all.)
pub const HTML_META_CHARSET_UTF8: &str = "<meta charset=\"UTF-8\">";

/// The encoding an input file was stored in. Downloads mirror it (see [`encode_output`]).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum InputEncoding {
    /// VB6's native ANSI encoding; also what any file that is not valid UTF-8 is read as.
    Windows1252,
    /// Valid UTF-8; `bom` records whether the file started with a byte-order mark.
    Utf8 { bom: bool },
}

impl InputEncoding {
    /// Stable identifier used across the wasm boundary (inverse of [`FromStr`]).
    pub fn as_str(self) -> &'static str {
        match self {
            InputEncoding::Windows1252 => "windows-1252",
            InputEncoding::Utf8 { bom: false } => "utf-8",
            InputEncoding::Utf8 { bom: true } => "utf-8-bom",
        }
    }

    /// Charset name for an HTML `<meta>` tag.
    fn html_charset(self) -> &'static str {
        match self {
            InputEncoding::Windows1252 => "windows-1252",
            InputEncoding::Utf8 { .. } => "UTF-8",
        }
    }
}

impl FromStr for InputEncoding {
    type Err = OtError;

    fn from_str(s: &str) -> Result<Self, OtError> {
        [
            InputEncoding::Windows1252,
            InputEncoding::Utf8 { bom: false },
            InputEncoding::Utf8 { bom: true },
        ]
        .into_iter()
        .find(|e| e.as_str() == s)
        .ok_or_else(|| OtError::invalid_argument(format!("Unknown text encoding '{s}'")))
    }
}

/// Decoded input text together with the encoding it was stored in.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodedInput {
    pub text: String,
    pub encoding: InputEncoding,
}

/// Decode the bytes of an input file into text, remembering the detected encoding.
///
/// VB6 reads files as Windows-1252 (one char per byte). Modern editors often save UTF-8, so:
/// valid UTF-8 (with an optional BOM, which is stripped) is taken as UTF-8, and anything else
/// is decoded as Windows-1252. Pure-ASCII files are reported as UTF-8 (they decode identically
/// either way, and ASCII output is byte-identical in both encodings).
pub fn decode_input(bytes: &[u8]) -> DecodedInput {
    let unbommed = bytes.strip_prefix(UTF8_BOM);
    match std::str::from_utf8(unbommed.unwrap_or(bytes)) {
        Ok(text) => DecodedInput {
            text: text.to_string(),
            encoding: InputEncoding::Utf8 {
                bom: unbommed.is_some(),
            },
        },
        Err(_) => DecodedInput {
            text: decode_windows_1252(bytes),
            encoding: InputEncoding::Windows1252,
        },
    }
}

/// [`decode_input`] without the encoding.
pub fn decode_input_bytes(bytes: &[u8]) -> String {
    decode_input(bytes).text
}

/// Encode output text for download, mirroring the input's encoding.
///
/// - Windows-1252 input gives Windows-1252 bytes (byte-compatible with VB6). A character that
///   has no Windows-1252 byte is an error, never substituted: every character Rust itself
///   writes is in Windows-1252, and the text of a Windows-1252 file is too.
/// - UTF-8 input gives UTF-8 bytes, with a BOM only if the text has non-ASCII characters
///   (Excel needs it to detect UTF-8; ASCII files stay BOM-less and identical to VB6's).
///
/// Line endings are left alone.
pub fn encode_output(text: &str, encoding: InputEncoding) -> Result<Vec<u8>, OtError> {
    match encoding {
        InputEncoding::Windows1252 => text.chars().map(encode_windows_1252_char).collect(),
        InputEncoding::Utf8 { .. } if text.is_ascii() => Ok(text.as_bytes().to_vec()),
        InputEncoding::Utf8 { .. } => Ok([UTF8_BOM, text.as_bytes()].concat()),
    }
}

/// [`encode_output`] for Rust-generated HTML: first rewrites the `<meta>` charset declaration
/// ([`HTML_META_CHARSET_UTF8`]) to name the output encoding.
pub fn encode_html_output(html: &str, encoding: InputEncoding) -> Result<Vec<u8>, OtError> {
    if !html.contains(HTML_META_CHARSET_UTF8) {
        return Err(OtError::invalid_argument(
            "HTML output has no charset declaration to adjust",
        ));
    }
    let meta = format!("<meta charset=\"{}\">", encoding.html_charset());
    encode_output(&html.replacen(HTML_META_CHARSET_UTF8, &meta, 1), encoding)
}

fn encode_windows_1252_char(c: char) -> Result<u8, OtError> {
    let cp = u32::from(c);
    let byte = if cp < 0x80 || (0xA0..=0xFF).contains(&cp) {
        u8::try_from(cp).ok()
    } else {
        // 0x80..=0x9F: the table's position is the byte's offset.
        WINDOWS_1252_HIGH
            .iter()
            .position(|&h| h == c)
            .and_then(|i| u8::try_from(0x80 + i).ok())
    };
    byte.ok_or(OtError::UnencodableCharacter { character: c })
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
    fn decode_input_reports_the_encoding() {
        let enc = |b: &[u8]| decode_input(b).encoding;
        assert_eq!(enc(b"abc"), InputEncoding::Utf8 { bom: false });
        assert_eq!(enc(b"\xEF\xBB\xBFabc"), InputEncoding::Utf8 { bom: true });
        assert_eq!(enc(b"caf\xE9"), InputEncoding::Windows1252);
    }

    #[test]
    fn windows_1252_input_round_trips_to_the_same_bytes() {
        let bytes: &[u8] = b"caf\xE9 \x80 \x93q\x94 \xA6 \x81";
        let input = decode_input(bytes);
        assert_eq!(encode_output(&input.text, input.encoding).unwrap(), bytes);
    }

    #[test]
    fn utf8_output_has_a_bom_only_when_non_ascii() {
        let utf8 = InputEncoding::Utf8 { bom: false };
        assert_eq!(encode_output("abc\n", utf8).unwrap(), b"abc\n");
        assert_eq!(
            encode_output("ʔa", utf8).unwrap(),
            [UTF8_BOM, "ʔa".as_bytes()].concat()
        );
    }

    #[test]
    fn unencodable_character_in_windows_1252_fails() {
        assert_eq!(
            encode_output("a ʔ", InputEncoding::Windows1252),
            Err(OtError::UnencodableCharacter { character: 'ʔ' })
        );
        // C1 controls Windows-1252 leaves undefined are not encodable either, except the five
        // that decoding maps back from their bytes.
        assert!(encode_output("\u{0080}", InputEncoding::Windows1252).is_err());
    }

    #[test]
    fn html_output_declares_the_output_charset() {
        let html = format!("<head>{HTML_META_CHARSET_UTF8}</head>é");
        assert_eq!(
            encode_html_output(&html, InputEncoding::Windows1252).unwrap(),
            b"<head><meta charset=\"windows-1252\"></head>\xE9"
        );
        let utf8 = encode_html_output(&html, InputEncoding::Utf8 { bom: false }).unwrap();
        assert!(utf8.starts_with(UTF8_BOM));
        assert!(String::from_utf8_lossy(&utf8).contains(HTML_META_CHARSET_UTF8));
    }

    #[test]
    fn encoding_names_round_trip() {
        for e in [
            InputEncoding::Windows1252,
            InputEncoding::Utf8 { bom: false },
            InputEncoding::Utf8 { bom: true },
        ] {
            assert_eq!(e.as_str().parse::<InputEncoding>().unwrap(), e);
        }
        assert!("latin-9".parse::<InputEncoding>().is_err());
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
