//! Conformance tests: compare Rust output against VB6 OTSoft golden files.
//!
//! Golden files are collected by running VB6 OTSoft on Windows — see
//! `conformance/CLAUDE.md` for instructions.
//!
//! Comparison is **strict by default**: only VB6 run-specific values (dates,
//! version strings, learning time) and CRLF are normalized. A case may relax
//! specific aspects via `"normalize": [...]`, which must be accompanied by a
//! `"normalize_reason"` describing the actual divergence.
//!
//! Missing golden files skip the case unless `REQUIRE_GOLDEN=1` is set.
//!
//! ## HTML conformance
//!
//! HTML test cases (format="html") compare what a reader sees rather than byte-level HTML,
//! because VB6 and Rust use different markup (VB6 prints headings as `<p><b>`, and
//! `<p class="test cl8">` inside `<TD>`; Rust uses `<h2>`, and `class="cl8"` on `<td>`).
//! Each page becomes a list of text lines and table rows in document order; a row is a list of
//! cells, each as (text content, CSS shading class). The two lists must be equal.

use ot_soft::{
    AxisMode, DuplicateHandling, FredOptions, FtOptions, GlaOptions, MaxEntOptions, MaxEntResult,
    NhgOptions, OtError,
};
use regex::Regex;
use serde::Deserialize;
use std::fs;
use std::path::{Path, PathBuf};

// ── Manifest schema ─────────────────────────────────────────────────────────

#[derive(Deserialize)]
struct Manifest {
    cases: Vec<TestCase>,
}

#[derive(Deserialize)]
struct TestCase {
    id: String,
    input_file: String,
    apriori_file: Option<String>,
    /// Custom learning schedule (`gla`, `nhg`).
    #[serde(default)]
    schedule_file: Option<String>,
    algorithm: String,
    #[serde(default)]
    format: OutputFormat,
    params: serde_json::Value,
    golden_file: String,
    /// Temporarily skip this case (with a reason string for documentation).
    #[serde(default)]
    skip: Option<String>,
    /// Section headers to strip before comparison (known VB6 divergences).
    /// Each entry is a substring matched against section headers like "4. Status of...".
    /// The entire section (up to the next numbered section or EOF) is removed from both outputs.
    #[serde(default)]
    ignore_sections: Vec<String>,
    /// Leniencies applied on top of strict comparison. Requires `normalize_reason`.
    #[serde(default)]
    normalize: Vec<Leniency>,
    /// Why the leniencies in `normalize` are needed (the actual divergence).
    #[serde(default)]
    normalize_reason: Option<String>,
    /// VB6 crashes or abandons the run on this case, and Rust must return an error.
    #[serde(default)]
    expected_error: Option<ExpectedError>,
}

/// How both programs fail on a case. The golden file records what VB6 showed.
#[derive(Deserialize)]
struct ExpectedError {
    /// The automation's `CaseStatus` (first line of the golden file).
    vb6_status: String,
    /// `OtError::code()`.
    rust_code: String,
}

/// A documented relaxation of strict comparison.
#[derive(Debug, Clone, Copy, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "snake_case")]
enum Leniency {
    /// Text: tabs become spaces, runs of spaces collapse, trailing space trimmed.
    Whitespace,
    /// Text: ignore blank-line count/placement (drops all blank lines).
    BlankLines,
    /// Text: round floats with 5+ decimals to 4 places.
    Floats,
    /// Text: treat U+FFFD (lossy Latin-1 read of `¦`) as `¦`.
    BrokenBar,
    /// HTML: merge shading classes (cl4/cl8 = border; cl9/cl10/none = no border).
    HtmlShading,
    /// HTML: ignore trailing colons in cell text.
    HtmlColons,
    /// Skip the `dialogs.txt` comparison (VB6 MsgBoxes vs Rust warnings).
    Dialogs,
    /// Text: compare layout only, for learners with random draws. Every number becomes `#` and
    /// runs of spaces collapse (columns are padded to the width of their numbers).
    Numbers,
}

impl TestCase {
    fn lenient(&self, l: Leniency) -> bool {
        self.normalize.contains(&l)
    }
}

#[derive(Debug, Deserialize, Default, PartialEq)]
#[serde(rename_all = "lowercase")]
enum OutputFormat {
    #[default]
    Text,
    Html,
}

// ── Helpers ─────────────────────────────────────────────────────────────────

/// Repository root (two levels up from rust/tests/).
fn repo_root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .parent()
        .expect("rust/ should be inside repo root")
        .to_path_buf()
}

/// Decode a golden file: UTF-8 if valid, otherwise Windows-1252 (VB6 writes ANSI
/// bytes such as 0xA6 for `¦`).
fn decode_golden(bytes: &[u8]) -> String {
    // VB6 writes Windows-1252 (not Latin-1: 0x80-0x9F are curly quotes, dashes, etc.).
    ot_soft::vb6::text::decode_input_bytes(bytes)
}

/// Compare the encoded bytes of a golden and the Rust output, after the usual normalization
/// (so CRLF to LF is the only byte-level difference tolerated). VB6 writes Windows-1252, so the
/// Rust output is encoded as Windows-1252 (which also fails if it holds an unencodable
/// character) and must match the golden byte for byte. Goldens that are not Windows-1252
/// (valid non-ASCII UTF-8) are reported rather than silently compared as text.
fn compare_encoded_bytes(
    case: &TestCase,
    label: &str,
    golden_bytes: &[u8],
    rust: &str,
) -> Option<String> {
    use ot_soft::vb6::text::{InputEncoding, decode_input, decode_windows_1252, encode_output};
    let golden = decode_input(golden_bytes);
    if golden.encoding != InputEncoding::Windows1252 && !golden.text.is_ascii() {
        return Some(format!("{label}: golden is not Windows-1252"));
    }
    // Windows-1252 decoding is lossless, so normalizing the decoded text normalizes the bytes.
    let encode = |text: &str| encode_output(&normalize(text, case), InputEncoding::Windows1252);
    let expected = encode(&decode_windows_1252(golden_bytes));
    let actual = encode(rust);
    match (expected, actual) {
        (Ok(e), Ok(a)) if e == a => None,
        (Ok(e), Ok(a)) => Some(format!(
            "{label}: encoded bytes differ ({} golden bytes, {} actual bytes)",
            e.len(),
            a.len()
        )),
        (_, Err(err)) | (Err(err), _) => {
            Some(format!("{label}: cannot encode as Windows-1252: {err}"))
        }
    }
}

/// Maximum number of diff lines reported per case.
const MAX_DIFF_LINES: usize = 60;

/// Normalize output text for comparison.
///
/// Strict baseline: only CRLF and VB6 run-specific values (date, version, FT output path,
/// learning time) are normalized. Everything else is opt-in per case.
fn normalize(text: &str, case: &TestCase) -> String {
    // Only CRLF line ends are normalized (VB6 writes CRLF, Rust LF). A lone CR is
    // kept so that it shows up as a diff instead of being silently dropped.
    let text = text.replace("\r\n", "\n");

    // "2-06-2026, 8:39 p.m.": exactly the VB6 `NiceDate, NiceTime` format, so that a value
    // formatted in any other way shows up as a diff.
    let date_re = Regex::new(r"(?m)^\d{1,2}-\d{2}-\d{4}, \d{1,2}:\d{2} [ap]\.m\.$").unwrap();
    let text = date_re.replace_all(&text, "<DATE>");

    // "OTSoft 2.7, release date 2/1/2026" / "OTSoft version 2.7, ..." (FT).
    let version_re = Regex::new(r"(?m)^OTSoft\s+(?:version\s+)?\d+\.\d+.*$").unwrap();
    let text = version_re.replace_all(&text, "<VERSION>");

    // FT: the machine-specific output path VB6 prints after "For a tabbed listing...".
    let tabbed_path_re = Regex::new(r"(?m)^(For a tabbed listing[^\n]*\n)[^\n]*$").unwrap();
    let text = tabbed_path_re.replace_all(&text, "${1}<OUTPUT PATH>");

    // HowIRanked: VB6's "Input file:  <path>" line and the blank line after it. The library
    // has no path, so the Rust log omits both (see rcd.rs).
    let input_file_re = Regex::new(r"(?m)^Input file:  [^\n]*\n\n").unwrap();
    let text = input_file_re.replace_all(&text, "");

    let learning_time_re = Regex::new(r"(?m)^Learning time:\s+\S+\s+minutes$").unwrap();
    let mut text = learning_time_re
        .replace_all(&text, "Learning time: <TIME> minutes")
        .into_owned();

    if case.lenient(Leniency::BrokenBar) {
        text = text.replace('\u{FFFD}', "\u{00A6}");
    }
    if case.lenient(Leniency::Whitespace) {
        let space_re = Regex::new(r" {2,}").unwrap();
        text = text
            .replace('\t', " ")
            .lines()
            .map(|l| space_re.replace_all(l.trim_end(), " ").into_owned())
            .collect::<Vec<_>>()
            .join("\n");
    }
    if case.lenient(Leniency::Floats) {
        let float_re = Regex::new(r"\d+\.\d{5,}").unwrap();
        text = float_re
            .replace_all(&text, |caps: &regex::Captures| {
                match caps[0].parse::<f64>() {
                    Ok(v) => format!("{v:.4}"),
                    Err(_) => caps[0].to_string(),
                }
            })
            .into_owned();
    }
    if case.lenient(Leniency::Numbers) {
        let number_re = Regex::new(r"-?(?:\d+\.?\d*|\.\d+)(?:E[+-]\d+)?").unwrap();
        let space_re = Regex::new(r" +").unwrap();
        text = number_re.replace_all(&text, "#").into_owned();
        text = space_re.replace_all(&text, " ").into_owned();
    }
    if case.lenient(Leniency::BlankLines) {
        text = text
            .lines()
            .filter(|l| !l.trim().is_empty())
            .collect::<Vec<_>>()
            .join("\n");
    }
    text
}

/// Strip entire numbered sections whose headers contain any of the given substrings.
///
/// Sections are delimited by lines matching `\d+\. ` (e.g. "4. Status of...").
/// Everything from a matching header up to (but not including) the next section
/// header (or EOF) is removed.
fn strip_sections(text: &str, ignore: &[String]) -> String {
    if ignore.is_empty() {
        return text.to_string();
    }

    let section_header = Regex::new(r"^\d+\.\s").unwrap();
    let mut result = Vec::new();
    let mut skipping = false;

    for line in text.lines() {
        if section_header.is_match(line) {
            skipping = ignore.iter().any(|pat| line.contains(pat.as_str()));
        }
        if !skipping {
            result.push(line);
        }
    }

    result.join("\n")
}

// ── HTML extraction: visible text and table rows, in document order ─────────

/// A single cell in an extracted HTML tableau grid.
#[derive(Debug, PartialEq)]
struct HtmlCell {
    /// Text content with HTML tags and entities decoded, trimmed.
    text: String,
    /// CSS shading class (cl4, cl8, cl9, cl10), if any.
    class: Option<String>,
}

/// One visible piece of an HTML page.
#[derive(Debug, PartialEq)]
enum HtmlItem {
    /// A nonempty line of text outside table cells.
    Text(String),
    /// A table row; `table` and `row` count from 0 (`row` within its table).
    Row {
        table: usize,
        row: usize,
        cells: Vec<HtmlCell>,
    },
}

/// Marks the page title (shown in the browser tab) among the text lines.
const TITLE_MARK: &str = "[title] ";

/// Extract what a reader sees, in document order: text lines and table rows.
///
/// Splits on `</table>` boundaries, so it works with both proper
/// `<table>...</table>` wrappers (Rust HTML) and VB6's bare `<tr>/<td>`
/// sequences that lack opening `<table>` tags but do have closing ones.
/// Everything that is not in a cell is text, so no visible text is dropped.
fn extract_html_items(html: &str) -> Vec<HtmlItem> {
    // Whitespace is collapsed below, which would be wrong inside <pre>.
    assert!(
        !html.to_ascii_lowercase().contains("<pre"),
        "HTML comparison does not support <pre>"
    );
    let invisible_re =
        Regex::new(r"(?is)<!--.*?-->|<style\b.*?</style>|<script\b.*?</script>").unwrap();
    let html = invisible_re.replace_all(html, "");
    let title_re = Regex::new(r"(?i)<title[^>]*>").unwrap();
    let html = title_re.replace_all(&html, |c: &regex::Captures| {
        format!("{}{TITLE_MARK}", &c[0])
    });

    let table_end_re = Regex::new(r"(?i)</table>").unwrap();
    let row_re = Regex::new(r"(?is)<tr[^>]*>(.*?)</tr>").unwrap();
    // Split cells on <td or <th openings rather than requiring matched
    // open/close tags — VB6 HTML often omits </td> closing tags.
    let cell_start_re = Regex::new(r"(?i)<(?:td|th)\b").unwrap();

    let mut items = Vec::new();
    let mut table = 0;
    for segment in table_end_re.split(&html) {
        let mut row = 0;
        let mut text_start = 0;
        for row_cap in row_re.captures_iter(segment) {
            let row_html = row_cap.get(1).expect("row_re has one group");
            let starts: Vec<usize> = cell_start_re
                .find_iter(row_html.as_str())
                .map(|m| row_html.start() + m.start())
                .collect();
            // A row without cells is left to be read as text.
            let Some(&first_cell) = starts.first() else {
                continue;
            };
            items.extend(html_text_lines(&segment[text_start..first_cell]));
            text_start = row_html.end();

            let ends = starts[1..].iter().copied().chain([row_html.end()]);
            let cells = starts
                .iter()
                .zip(ends)
                .map(|(&start, end)| html_cell(&segment[start..end]))
                .collect();
            items.push(HtmlItem::Row { table, row, cells });
            row += 1;
        }
        items.extend(html_text_lines(&segment[text_start..]));
        if row > 0 {
            table += 1;
        }
    }
    items
}

/// Parse one cell. Classes are detected on both `<td>`/`<th>` attributes (Rust) and
/// nested `<p>` elements (VB6).
fn html_cell(cell_html: &str) -> HtmlCell {
    let class_re = Regex::new(r#"class="[^"]*\b(cl(?:4|8|9|10))\b[^"]*""#).unwrap();
    let class = class_re.captures(cell_html).map(|c| c[1].to_string());
    let text = decode_html_entities(&strip_html_tags(cell_html));
    // `split_whitespace` includes no-break spaces: they are padding inside cells.
    let text = text.split_whitespace().collect::<Vec<_>>().join(" ");
    HtmlCell { text, class }
}

/// The lines of text a browser shows for HTML outside table cells: block tags and `<br>` break
/// lines, other tags vanish, whitespace collapses (but not no-break spaces). Empty lines are
/// dropped: they are only vertical spacing, which VB6 varies with runs of `<p>`.
fn html_text_lines(html: &str) -> Vec<HtmlItem> {
    let block_re = Regex::new(
        r"(?i)</?(?:html|head|title|body|div|center|blockquote|p|h[1-6]|br|hr|ul|ol|li|dl|dt|dd|table|caption|thead|tbody|tfoot|tr|td|th)\b[^>]*>",
    )
    .unwrap();
    block_re
        .split(html)
        .map(|block| {
            // Collapse before decoding, so that only literal whitespace collapses.
            let text = strip_html_tags(block)
                .split_ascii_whitespace()
                .collect::<Vec<_>>()
                .join(" ");
            decode_html_entities(&text)
        })
        .filter(|line| !line.is_empty())
        .map(HtmlItem::Text)
        .collect()
}

/// Remove tags. As in a browser, a `<` that does not start a tag is text.
fn strip_html_tags(html: &str) -> String {
    let tag_re = Regex::new(r"</?[A-Za-z!][^>]*>").unwrap();
    tag_re.replace_all(html, "").into_owned()
}

/// Decode the entities OTSoft prints, in one pass (so `&amp;lt;` stays `&lt;`). Others are left
/// as they are and show up as a diff. As in a browser, `;` is optional after the oldest names
/// (VB6 prints a bare `&nbsp`).
fn decode_html_entities(s: &str) -> String {
    let entity_re =
        Regex::new(r"&(?:#[xX]([0-9A-Fa-f]{1,6});|#([0-9]{1,7});|(nbsp|amp|lt|gt|quot);?|(rarr);)")
            .unwrap();
    entity_re
        .replace_all(s, |caps: &regex::Captures| {
            let numeric = |group: usize, radix: u32| {
                let digits = caps.get(group)?.as_str();
                char::from_u32(u32::from_str_radix(digits, radix).ok()?)
            };
            let named = caps
                .get(3)
                .or(caps.get(4))
                .and_then(|name| match name.as_str() {
                    "nbsp" => Some('\u{A0}'),
                    "amp" => Some('&'),
                    "lt" => Some('<'),
                    "gt" => Some('>'),
                    "quot" => Some('"'),
                    "rarr" => Some('→'),
                    _ => None,
                });
            numeric(1, 16)
                .or_else(|| numeric(2, 10))
                .or(named)
                .map_or_else(|| caps[0].to_string(), String::from)
        })
        .into_owned()
}

/// Render a page as one line per text line or table row, for diffing. Text gets the same
/// run-specific normalization as text files. Each cell is `[class] text`; with `HtmlShading`
/// leniency the class collapses to `border` / `-`; with `HtmlColons` trailing colons are dropped.
fn html_lines(html: &str, case: &TestCase) -> Vec<String> {
    // The title is "OTSoft <version> <file name>"; only the version is run-specific.
    let title_version_re = Regex::new(r"^(\[title\] OTSoft) \d+(?:\.\d+)*").unwrap();
    let render_cell = |c: &HtmlCell| {
        let class = match (case.lenient(Leniency::HtmlShading), c.class.as_deref()) {
            (true, Some("cl4" | "cl8")) => "border",
            (true, _) => "-",
            (false, Some(cl)) => cl,
            (false, None) => "-",
        };
        let text = if case.lenient(Leniency::HtmlColons) {
            c.text.trim_end_matches(':').trim()
        } else {
            c.text.as_str()
        };
        format!("[{class}] {text:?}")
    };
    extract_html_items(html)
        .iter()
        .map(|item| match item {
            HtmlItem::Text(text) => {
                let text = title_version_re.replace(text, "$1 <VERSION>");
                format!("text: {}", normalize(&text, case))
            }
            HtmlItem::Row { table, row, cells } => {
                let cells: Vec<String> = cells.iter().map(render_cell).collect();
                format!("T{table} R{row}: {}", cells.join(" | "))
            }
        })
        .collect()
}

// ── Diff ────────────────────────────────────────────────────────────────────

/// Line-level diff ops via LCS (common prefix/suffix trimmed first).
/// Falls back to a positional diff if the middle is huge.
fn diff_lines(expected: &[String], actual: &[String]) -> Vec<String> {
    let pre = expected
        .iter()
        .zip(actual)
        .take_while(|(e, a)| e == a)
        .count();
    let (e, a) = (&expected[pre..], &actual[pre..]);
    let suf = e
        .iter()
        .rev()
        .zip(a.iter().rev())
        .take_while(|(x, y)| x == y)
        .count();
    let (e, a) = (&e[..e.len() - suf], &a[..a.len() - suf]);

    let mut out = Vec::new();
    if e.len().saturating_mul(a.len()) > 25_000_000 {
        out.extend(e.iter().map(|l| format!("- {l}")));
        out.extend(a.iter().map(|l| format!("+ {l}")));
        return out;
    }
    // lcs[i][j] = LCS length of e[i..], a[j..]
    let mut lcs = vec![vec![0u32; a.len() + 1]; e.len() + 1];
    for i in (0..e.len()).rev() {
        for j in (0..a.len()).rev() {
            lcs[i][j] = if e[i] == a[j] {
                lcs[i + 1][j + 1] + 1
            } else {
                lcs[i + 1][j].max(lcs[i][j + 1])
            };
        }
    }
    let (mut i, mut j) = (0, 0);
    while i < e.len() || j < a.len() {
        if i < e.len() && j < a.len() && e[i] == a[j] {
            i += 1;
            j += 1;
        } else if j >= a.len() || (i < e.len() && lcs[i + 1][j] >= lcs[i][j + 1]) {
            out.push(format!("- {}", e[i]));
            i += 1;
        } else {
            out.push(format!("+ {}", a[j]));
            j += 1;
        }
    }
    out
}

/// Report all differing lines (`-` golden, `+` Rust), capped at `MAX_DIFF_LINES`.
fn line_diff(expected: &[String], actual: &[String], case_id: &str) -> Option<String> {
    let ops = diff_lines(expected, actual);
    if ops.is_empty() {
        return None;
    }
    let mut msg = format!(
        "{case_id}: output mismatch ({} golden lines, {} actual lines, {} differing)\n",
        expected.len(),
        actual.len(),
        ops.len()
    );
    for op in ops.iter().take(MAX_DIFF_LINES) {
        msg.push_str(&format!("  {op:?}\n"));
    }
    if ops.len() > MAX_DIFF_LINES {
        msg.push_str(&format!(
            "  ... {} more differing lines\n",
            ops.len() - MAX_DIFF_LINES
        ));
    }
    Some(msg)
}

fn text_lines(s: &str) -> Vec<String> {
    s.split('\n').map(str::to_string).collect()
}

/// Compare a golden against Rust output for one case.
fn compare_case(case: &TestCase, golden_bytes: &[u8], golden: &str, rust: &str) -> Option<String> {
    if case.format == OutputFormat::Html {
        line_diff(&html_lines(golden, case), &html_lines(rust, case), &case.id)
    } else {
        let exp = strip_sections(&normalize(golden, case), &case.ignore_sections);
        let act = strip_sections(&normalize(rust, case), &case.ignore_sections);
        line_diff(&text_lines(&exp), &text_lines(&act), &case.id)
            .or_else(|| compare_encoded_bytes_if_strict(case, &case.id, golden_bytes, rust))
    }
}

/// Byte comparison, only for cases that compare strictly: the normalizations (whitespace,
/// float rounding, ...) are text-level and have no byte-level counterpart.
fn compare_encoded_bytes_if_strict(
    case: &TestCase,
    label: &str,
    golden_bytes: &[u8],
    rust: &str,
) -> Option<String> {
    if case.normalize.is_empty() && case.ignore_sections.is_empty() {
        compare_encoded_bytes(case, label, golden_bytes, rust)
    } else {
        None
    }
}

// ── Dialogs: VB6 MsgBoxes vs Rust warnings ──────────────────────────────────

/// Side files of a case live in `<golden dir>/<case id>/`.
fn side_file_dir(case: &TestCase, root: &Path) -> PathBuf {
    root.join(&case.golden_file)
        .parent()
        .expect("golden_file should have a parent directory")
        .join(&case.id)
}

/// Parse `dialogs.txt` (`# title`, text lines, `> button`, blank line between
/// blocks; see `format_dialog_records` in `conformance/automation/supervisor.py`)
/// into the dialog texts, in order.
fn parse_dialogs(text: &str) -> Vec<String> {
    let mut dialogs = Vec::new();
    let mut current: Option<Vec<&str>> = None;
    for line in text.lines() {
        match current.as_mut() {
            None if line.starts_with("# ") => current = Some(Vec::new()),
            None => assert!(line.is_empty(), "dialogs.txt: unexpected line {line:?}"),
            Some(body) if line.starts_with("> ") => {
                dialogs.push(body.join("\n"));
                current = None;
            }
            Some(body) => body.push(line),
        }
    }
    assert!(current.is_none(), "dialogs.txt: unterminated dialog block");
    dialogs
}

/// Compare the VB6 dialogs of a case (none if `dialogs.txt` is absent) with the
/// warnings Rust reports, in order.
fn compare_dialogs(case: &TestCase, root: &Path) -> Option<String> {
    if case.lenient(Leniency::Dialogs) {
        return None;
    }
    let expected = fs::read(side_file_dir(case, root).join(DIALOGS_FILE))
        .map(|b| parse_dialogs(&decode_golden(&b).replace("\r\n", "\n")))
        .unwrap_or_default();
    let actual = match run_warnings(case, root) {
        Ok(w) => w,
        Err(e) => return Some(format!("{}: Rust error collecting warnings: {e}", case.id)),
    };
    if expected == actual {
        return None;
    }
    let split = |v: &[String]| -> Vec<String> {
        v.iter()
            .flat_map(|d| d.lines().map(str::to_string).chain(["".to_string()]))
            .collect()
    };
    line_diff(&split(&expected), &split(&actual), &case.id)
        .map(|d| d.replacen("output mismatch", "dialogs mismatch", 1))
}

/// The warnings (ported VB6 MsgBoxes) of the Rust run for a case.
fn run_warnings(case: &TestCase, root: &Path) -> Result<Vec<String>, String> {
    let (input, apriori) = read_inputs(case, root)?;
    let schedule = read_schedule(case, root)?;
    let input_name = Path::new(&case.input_file)
        .file_name()
        .and_then(|n| n.to_str())
        .expect("input_file should have a filename");
    let warnings = match case.algorithm.as_str() {
        "rcd" => ot_soft::run_rcd(&input, input_name, &apriori).map(|r| r.warnings()),
        "lfcd" => ot_soft::run_lfcd(&input, input_name, &apriori).map(|r| r.warnings()),
        "bcd" => {
            let specific = case.params["specific"].as_bool().unwrap_or(false);
            ot_soft::run_bcd(&input, specific).map(|r| r.warnings())
        }
        "maxent" => {
            ot_soft::run_maxent(&input, &build_maxent_options(&case.params)).map(|r| r.warnings())
        }
        "factorial_typology" => ot_soft::run_factorial_typology(
            &input,
            input_name,
            &apriori,
            &build_ft_options(&case.params),
        )
        .map(|r| r.warnings()),
        "gla" => ot_soft::run_gla(
            &input,
            &build_gla_options(&case.params, input_name, &apriori, &schedule),
        )
        .map(|r| r.warnings()),
        "nhg" => ot_soft::parse_tableau(&input)
            .and_then(|t| {
                t.run_nhg(&build_nhg_options(
                    &case.params,
                    input_name,
                    &apriori,
                    &schedule,
                ))
            })
            .map(|r| r.warnings()),
        alg => return Err(format!("unsupported algorithm: {alg}")),
    };
    warnings.map_err(|e| e.to_string())
}

// ── Side files: extra VB6 output files ──────────────────────────────────────

/// File name of the dialogs side file (compared by `compare_dialogs`).
const DIALOGS_FILE: &str = "dialogs.txt";

/// Compare every collected side file of a case (all files in the case's side-file
/// directory except `dialogs.txt`) with the matching Rust exporter.
fn compare_side_files(case: &TestCase, root: &Path) -> Vec<String> {
    let Ok(entries) = fs::read_dir(side_file_dir(case, root)) else {
        return Vec::new();
    };
    let mut names: Vec<String> = entries
        .map(|e| {
            e.expect("read side-file dir")
                .file_name()
                .to_string_lossy()
                .into_owned()
        })
        .filter(|n| n != DIALOGS_FILE)
        .collect();
    names.sort();
    names
        .iter()
        .filter_map(|name| {
            let label = format!("{} [{name}]", case.id);
            let golden_bytes =
                fs::read(side_file_dir(case, root).join(name)).expect("read side file");
            let golden = decode_golden(&golden_bytes);
            match side_file_output(case, root, name) {
                Ok(rust) => line_diff(
                    &text_lines(&normalize(&golden, case)),
                    &text_lines(&normalize(&rust, case)),
                    &label,
                )
                .or_else(|| compare_encoded_bytes_if_strict(case, &label, &golden_bytes, &rust)),
                Err(e) => Some(format!("{label}: {e}")),
            }
        })
        .collect()
}

/// The Rust counterpart of a VB6 side file, chosen by its name. A name with no
/// Rust exporter is an error, never a silent skip.
fn side_file_output(case: &TestCase, root: &Path, name: &str) -> Result<String, String> {
    let (input, apriori) = read_inputs(case, root)?;
    let stem = Path::new(&case.input_file)
        .file_stem()
        .and_then(|s| s.to_str())
        .expect("input_file should have a UTF-8 stem");
    let alg = case.algorithm.as_str();
    let output = if name == format!("{stem}Sorted.txt") {
        let sort = case.params["sort_candidates"].as_bool().unwrap_or(true);
        let fred = build_fred_options(&case.params);
        ot_soft::format_sorted_input_file(&input, &apriori, alg, sort, &fred)
    } else if name == format!("HowIRanked{stem}.txt") {
        ot_soft::clear_log();
        run_warnings(case, root)?;
        Ok(ot_soft::get_log())
    } else if name == format!("StringencyRelationsAmongContraintsFor{stem}.txt") {
        ot_soft::format_stringency_relations_output(&input)
    } else if name == format!("{stem}FTSum.txt") {
        ot_soft::format_ft_sum(&input, &apriori, &build_ft_options(&case.params))
    } else if name == format!("{stem}CompactSum.txt") {
        ot_soft::format_compact_sum_output(&input, &apriori, &build_ft_options(&case.params))
    } else if name == format!("{stem}TOrder.txt") {
        ot_soft::format_torder_file(&input, &apriori, &build_ft_options(&case.params))
    } else if name == format!("{stem}HistoryOfWeights.txt") {
        maxent_history(&input, case, MaxEntResult::history)
    } else if name == format!("{stem}HistoryOfOutputProbabilities.txt") {
        maxent_history(&input, case, MaxEntResult::output_prob_history)
    } else if alg == "gla" {
        return gla_side_file(case, root, name.strip_prefix(stem).unwrap_or(name));
    } else if alg == "nhg" {
        return nhg_side_file(case, root, name.strip_prefix(stem).unwrap_or(name));
    } else {
        return Err(format!("no Rust exporter for side file {name}"));
    };
    output.map_err(|e| e.to_string())
}

/// An NHG history file, by the part of its name after the input file's stem.
fn nhg_side_file(case: &TestCase, root: &Path, suffix: &str) -> Result<String, String> {
    let (input, apriori) = read_inputs(case, root)?;
    let mut opts = build_nhg_options(&case.params, "", &apriori, &read_schedule(case, root)?);
    opts.generate_history = suffix == "History.xls";
    opts.generate_full_history = suffix == "FullHistory.xls";
    let result = ot_soft::parse_tableau(&input)
        .and_then(|t| t.run_nhg(&opts))
        .map_err(|e| e.to_string())?;
    result
        .history()
        .or(result.full_history())
        .ok_or_else(|| format!("no Rust exporter for NHG side file *{suffix}"))
}

/// `CollateRuns.txt`, the main output of a case with `multiple_runs`.
fn collate_runs(input: &str, opts: &GlaOptions, runs: u32) -> Result<String, ot_soft::OtError> {
    let mut runner = ot_soft::GlaMultipleRunsRunner::new(input, runs, opts)?;
    while !runner.run_chunk(1)? {}
    Ok(runner.take_result())
}

/// A GLA side file, by the part of its name after the input file's stem.
fn gla_side_file(case: &TestCase, root: &Path, suffix: &str) -> Result<String, String> {
    let (input, apriori) = read_inputs(case, root)?;
    let mut opts = build_gla_options(&case.params, "", &apriori, &read_schedule(case, root)?);
    opts.generate_history = suffix == "History.txt";
    opts.generate_full_history = suffix == "FullHistory.txt";
    opts.generate_candidate_prob_history = suffix == "HistoryOfCandidateProbabilities.txt";
    let result = ot_soft::run_gla(&input, &opts).map_err(|e| e.to_string())?;
    let tableau = ot_soft::parse_tableau(&input).map_err(|e| e.to_string())?;
    let output = match suffix {
        "TabbedOutput.txt" => Some(result.tabbed_output(&tableau)),
        "History.txt" => result.history(),
        "FullHistory.txt" => result.full_history(),
        "HistoryOfCandidateProbabilities.txt" => result.candidate_prob_history(),
        _ => return Err(format!("no Rust exporter for GLA side file *{suffix}")),
    };
    Ok(output.expect("the requested history was generated"))
}

/// A MaxEnt history file (`history` picks which) from a run with the case's options.
fn maxent_history(
    input: &str,
    case: &TestCase,
    history: fn(&MaxEntResult) -> Option<String>,
) -> Result<String, ot_soft::OtError> {
    let result = ot_soft::run_maxent(input, &build_maxent_options(&case.params))?;
    Ok(history(&result).expect("MaxEnt history files are on by default"))
}

/// Read an input file as bytes and decode it like the web app (UTF-8, else Windows-1252).
fn read_input_text(path: impl AsRef<Path>) -> std::io::Result<String> {
    fs::read(path).map(|bytes| ot_soft::vb6::text::decode_input_bytes(&bytes))
}

/// The custom learning schedule of a case (empty if none).
fn read_schedule(case: &TestCase, root: &Path) -> Result<String, String> {
    match &case.schedule_file {
        Some(p) => read_input_text(root.join(p)).map_err(|e| format!("read {p}: {e}")),
        None => Ok(String::new()),
    }
}

/// The input and a priori texts of a case (a priori empty if none).
fn read_inputs(case: &TestCase, root: &Path) -> Result<(String, String), String> {
    let read = |p: &str| read_input_text(root.join(p)).map_err(|e| format!("read {p}: {e}"));
    let apriori = match &case.apriori_file {
        Some(p) => read(p)?,
        None => String::new(),
    };
    Ok((read(&case.input_file)?, apriori))
}

// ── Dispatch: run algorithm and format output ───────────────────────────────

fn run_case(case: &TestCase, root: &Path) -> Result<String, String> {
    run_case_typed(case, root)?.map_err(|e| e.to_string())
}

/// Like [`run_case`], but keeps the library's typed error apart from harness errors.
fn run_case_typed(case: &TestCase, root: &Path) -> Result<Result<String, OtError>, String> {
    let (input_text, apriori_text) = read_inputs(case, root)?;
    let schedule = read_schedule(case, root)?;

    let filename = Path::new(&case.input_file)
        .file_name()
        .expect("input_file should have a filename")
        .to_str()
        .expect("input_file should be valid UTF-8");

    let output = match (case.algorithm.as_str(), &case.format) {
        ("rcd", OutputFormat::Text) => {
            let fred_opts = build_fred_options(&case.params);
            ot_soft::format_rcd_output(&input_text, filename, &apriori_text, &fred_opts)
        }
        ("rcd", OutputFormat::Html) => {
            let fred_opts = build_fred_options(&case.params);
            ot_soft::format_rcd_html_output(&input_text, filename, &apriori_text, &fred_opts)
        }
        ("bcd", OutputFormat::Text) => {
            let specific = case.params["specific"].as_bool().unwrap_or(false);
            let fred_opts = build_fred_options(&case.params);
            ot_soft::format_bcd_output(&input_text, filename, specific, &fred_opts)
        }
        ("bcd", OutputFormat::Html) => {
            let specific = case.params["specific"].as_bool().unwrap_or(false);
            let fred_opts = build_fred_options(&case.params);
            ot_soft::format_bcd_html_output(&input_text, filename, specific, &fred_opts)
        }
        ("lfcd", OutputFormat::Text) => {
            let fred_opts = build_fred_options(&case.params);
            ot_soft::format_lfcd_output(&input_text, filename, &apriori_text, &fred_opts)
        }
        ("lfcd", OutputFormat::Html) => {
            let fred_opts = build_fred_options(&case.params);
            ot_soft::format_lfcd_html_output(&input_text, filename, &apriori_text, &fred_opts)
        }
        ("maxent", OutputFormat::Text) => {
            let opts = build_maxent_options(&case.params);
            ot_soft::format_maxent_output(&input_text, filename, &opts)
        }
        ("factorial_typology", OutputFormat::Text) => {
            let opts = build_ft_options(&case.params);
            ot_soft::format_factorial_typology_output(&input_text, filename, &apriori_text, &opts)
        }
        ("gla", OutputFormat::Text) => {
            let opts = build_gla_options(&case.params, filename, &apriori_text, &schedule);
            match case.params["multiple_runs"].as_u64() {
                Some(runs) => collate_runs(&input_text, &opts, runs as u32),
                None => ot_soft::format_gla_output(&input_text, filename, &opts),
            }
        }
        ("nhg", OutputFormat::Text) => {
            let opts = build_nhg_options(&case.params, filename, &apriori_text, &schedule);
            ot_soft::format_nhg_output(&input_text, filename, &opts)
        }
        (alg, fmt) => return Err(format!("unsupported algorithm/format: {alg}/{fmt:?}")),
    };
    Ok(output)
}

/// The `axis_mode` param (names as in `AXIS_MODES`, `conformance/automation/settings_file.py`).
/// The automation's baseline settings say "never".
fn param_axis_mode(params: &serde_json::Value) -> AxisMode {
    match params["axis_mode"].as_str() {
        None | Some("never") => AxisMode::NeverSwitch,
        Some("where_needed") => AxisMode::SwitchWhereNeeded,
        Some("all") => AxisMode::SwitchAll,
        Some(other) => panic!("unknown axis_mode {other:?}"),
    }
}

fn param_bool(params: &serde_json::Value, name: &str, default: bool) -> bool {
    params[name].as_bool().unwrap_or(default)
}

/// A numeric param that a learner case must give (VB6 has no meaningful default for it).
fn required_number(params: &serde_json::Value, name: &str) -> f64 {
    params[name]
        .as_f64()
        .unwrap_or_else(|| panic!("learner cases need a numeric param {name:?}"))
}

fn duplicate_handling(params: &serde_json::Value) -> DuplicateHandling {
    if param_bool(params, "merge_duplicates", false) {
        DuplicateHandling::Merge
    } else {
        DuplicateHandling::Ignore
    }
}

fn build_gla_options(
    params: &serde_json::Value,
    filename: &str,
    apriori: &str,
    schedule: &str,
) -> GlaOptions {
    let mut opts = GlaOptions::new();
    opts.maxent_mode = match params["framework"].as_str() {
        None | Some("stochastic_ot") => false,
        Some("maxent") => true,
        Some(other) => panic!("unknown framework {other:?}"),
    };
    opts.cycles = required_number(params, "trials") as usize;
    opts.initial_plasticity = required_number(params, "initial_plasticity");
    opts.final_plasticity = required_number(params, "final_plasticity");
    opts.test_trials = required_number(params, "test_trials") as usize;
    opts.include_tableaux = param_bool(params, "include_tableaux", false);
    opts.exact_proportions = param_bool(params, "exact_proportions", false);
    opts.magri_update_rule = param_bool(params, "magri", false);
    opts.sort_candidates_by_harmony = param_bool(params, "sort_candidates", true);
    opts.axis_mode = param_axis_mode(params);
    opts.duplicates = duplicate_handling(params);
    opts.set_input_file_name(filename.to_string());
    opts.set_apriori_text(apriori.to_string());
    opts.set_learning_schedule(schedule.to_string());
    opts
}

fn build_nhg_options(
    params: &serde_json::Value,
    filename: &str,
    apriori: &str,
    schedule: &str,
) -> NhgOptions {
    let mut opts = NhgOptions::new();
    opts.cycles = required_number(params, "trials") as usize;
    opts.initial_plasticity = required_number(params, "initial_plasticity");
    opts.final_plasticity = required_number(params, "final_plasticity");
    opts.test_trials = required_number(params, "test_trials") as usize;
    opts.include_tableaux = param_bool(params, "include_tableaux", false);
    opts.exact_proportions = param_bool(params, "exact_proportions", false);
    opts.sort_candidates_by_harmony = param_bool(params, "sort_candidates", true);
    opts.axis_mode = param_axis_mode(params);
    opts.noise_by_cell = param_bool(params, "nhg_noise_by_cell", false);
    opts.post_mult_noise = param_bool(params, "nhg_noise_after_multiplication", false);
    opts.noise_for_zero_cells = param_bool(params, "nhg_noise_zero_cells", false);
    opts.late_noise = param_bool(params, "nhg_noise_candidates", false);
    opts.exponential_nhg = param_bool(params, "nhg_exponential", false);
    opts.negative_weights_ok = param_bool(params, "nhg_negative_weights", false);
    opts.resolve_ties_by_skipping = param_bool(params, "resolve_ties_by_skipping", false);
    opts.set_input_file_name(filename.to_string());
    opts.set_apriori_text(apriori.to_string());
    opts.set_learning_schedule(schedule.to_string());
    opts
}

fn build_fred_options(params: &serde_json::Value) -> FredOptions {
    let mut opts = FredOptions::new();
    if let Some(v) = params.get("include_fred").and_then(|v| v.as_bool()) {
        opts.include_fred = v;
    }
    if let Some(v) = params.get("use_mib").and_then(|v| v.as_bool()) {
        opts.use_mib = v;
    }
    if let Some(v) = params.get("show_details").and_then(|v| v.as_bool()) {
        opts.show_details = v;
    }
    if let Some(v) = params
        .get("include_mini_tableaux")
        .and_then(|v| v.as_bool())
    {
        opts.include_mini_tableaux = v;
    }
    if let Some(v) = params.get("diagnostics").and_then(|v| v.as_bool()) {
        opts.diagnostics = v;
    }
    opts.axis_mode = param_axis_mode(params);
    if let Some(v) = params.get("sort_candidates").and_then(|v| v.as_bool()) {
        opts.sort_candidates_by_harmony = v;
    }
    opts
}

fn build_maxent_options(params: &serde_json::Value) -> MaxEntOptions {
    let mut opts = MaxEntOptions::new();
    if let Some(v) = params.get("iterations").and_then(|v| v.as_u64()) {
        opts.iterations = v as usize;
    }
    if let Some(v) = params.get("weight_min").and_then(|v| v.as_f64()) {
        opts.weight_min = v;
    }
    if let Some(v) = params.get("weight_max").and_then(|v| v.as_f64()) {
        opts.weight_max = v;
    }
    if let Some(v) = params.get("use_prior").and_then(|v| v.as_bool()) {
        opts.use_prior = v;
    }
    if let Some(v) = params.get("sigma_squared").and_then(|v| v.as_f64()) {
        opts.sigma_squared = v;
    }
    match &params["decimal_places"] {
        serde_json::Value::Null => {}
        serde_json::Value::String(text) => opts.set_decimal_places_text(text.clone()),
        v => opts.decimal_places = v.as_i64().expect("decimal_places is a whole number") as i32,
    }
    opts
}

fn build_ft_options(params: &serde_json::Value) -> FtOptions {
    let mut opts = FtOptions::new();
    if let Some(v) = params.get("include_full_listing").and_then(|v| v.as_bool()) {
        opts.include_full_listing = v;
    }
    if let Some(v) = params.get("include_tableaux").and_then(|v| v.as_bool()) {
        opts.include_tableaux = v;
    }
    let fred = build_fred_options(params);
    opts.include_fred = fred.include_fred;
    opts.use_mib = fred.use_mib;
    opts.show_details = fred.show_details;
    opts.include_mini_tableaux = fred.include_mini_tableaux;
    opts.axis_mode = param_axis_mode(params);
    opts.sort_candidates_by_harmony = param_bool(params, "sort_candidates", true);
    opts.duplicates = duplicate_handling(params);
    opts
}

// ── Test ────────────────────────────────────────────────────────────────────

/// The committed test sets (keep in step with `DEFAULT_MANIFESTS` in
/// `conformance/automation/manifest_runner.py`).
const MANIFESTS: [&str; 2] = [
    "conformance/manifest.real.json",
    "conformance/manifest.synthetic.json",
];

/// The cases to run: the committed manifests, or the one named by `CONFORMANCE_MANIFEST`
/// (relative to the repo root; used for random sweeps).
fn load_cases(root: &Path) -> Vec<TestCase> {
    let manifests = match std::env::var("CONFORMANCE_MANIFEST") {
        Ok(path) if !path.is_empty() => vec![path],
        _ => MANIFESTS.map(String::from).to_vec(),
    };
    let cases: Vec<TestCase> = manifests
        .iter()
        .flat_map(|path| {
            let text = fs::read_to_string(root.join(path))
                .unwrap_or_else(|e| panic!("read manifest {path}: {e}"));
            serde_json::from_str::<Manifest>(&text)
                .unwrap_or_else(|e| panic!("parse manifest {path}: {e}"))
                .cases
        })
        .collect();
    let mut ids = std::collections::HashSet::new();
    for case in &cases {
        assert!(ids.insert(&case.id), "case id used twice: {}", case.id);
    }
    cases
}

/// A case where VB6 fails: Rust must return the matching error code.
fn check_expected_error(
    case: &TestCase,
    root: &Path,
    expected: &ExpectedError,
    golden: &str,
) -> Option<String> {
    let status = format!("status: {}", expected.vb6_status);
    if golden.lines().next() != Some(status.as_str()) {
        return Some(format!(
            "{}: golden does not start with {status:?}",
            case.id
        ));
    }
    match run_case_typed(case, root) {
        Ok(Err(e)) if e.code() == expected.rust_code => None,
        Ok(Err(e)) => Some(format!(
            "{}: expected error {}, got {}: {e}",
            case.id,
            expected.rust_code,
            e.code()
        )),
        Ok(Ok(_)) => Some(format!(
            "{}: expected error {}, but Rust succeeded",
            case.id, expected.rust_code
        )),
        Err(e) => Some(format!("{}: {e}", case.id)),
    }
}

#[test]
fn conformance_tests() {
    let root = repo_root();
    let require_golden = std::env::var("REQUIRE_GOLDEN").is_ok_and(|v| !v.is_empty() && v != "0");

    let mut ran = 0;
    let mut skipped = 0;
    let mut failures: Vec<String> = Vec::new();

    for case in &load_cases(&root) {
        if !case.normalize.is_empty() && case.normalize_reason.is_none() {
            failures.push(format!(
                "{}: `normalize` requires `normalize_reason`",
                case.id
            ));
            continue;
        }
        if let Some(reason) = &case.skip {
            eprintln!("conformance: [SKIP] {} — {reason}", case.id);
            skipped += 1;
            continue;
        }

        let golden_path = root.join(&case.golden_file);
        let golden_bytes = match fs::read(&golden_path) {
            Ok(b) => b,
            Err(_) if require_golden => {
                failures.push(format!(
                    "{}: golden file missing (REQUIRE_GOLDEN=1)",
                    case.id
                ));
                continue;
            }
            Err(_) => {
                eprintln!("conformance: [SKIP] {} — golden file missing", case.id);
                skipped += 1;
                continue;
            }
        };
        let golden_text = decode_golden(&golden_bytes);

        ran += 1;
        if let Some(expected) = &case.expected_error {
            failures.extend(check_expected_error(case, &root, expected, &golden_text));
            continue;
        }
        match run_case(case, &root) {
            Ok(out) => failures.extend(compare_case(case, &golden_bytes, &golden_text, &out)),
            Err(e) => failures.push(format!("{}: Rust error: {e}", case.id)),
        }
        failures.extend(compare_dialogs(case, &root));
        failures.extend(compare_side_files(case, &root));
    }

    eprintln!(
        "conformance: {ran} ran, {skipped} skipped, {} failed",
        failures.len()
    );

    if !failures.is_empty() {
        panic!("Conformance test failures:\n\n{}", failures.join("\n"));
    }
}

// ── GLA structural conformance ───────────────────────────────────────────────
//
// GLA (Stochastic OT and online MaxEnt) is non-deterministic, so exact byte
// comparison against a golden file isn't possible.  Instead we verify that
// format_gla_output produces the correct structure: section headings present,
// mode name in header, and that SOT-only vs MaxEnt-only sections are correctly
// included or excluded.

/// Whether an input file has candidates of one input with identical violations. If so, VB6 GLA
/// reports them in an extra first section (`HuntForDuplicateViolations`).
#[derive(Clone, Copy, PartialEq)]
enum Duplicates {
    Absent,
    Present,
}

/// Assert that a report has exactly these sections, numbered in this order.
fn assert_section_numbers(output: &str, label: &str, duplicates: Duplicates, headings: &[&str]) {
    let first =
        (duplicates == Duplicates::Present).then_some("Candidates with duplicate violations");
    let expected: Vec<String> = first
        .into_iter()
        .chain(headings.iter().copied())
        .enumerate()
        .map(|(i, heading)| format!("{}. {heading}", i + 1))
        .collect();
    let section_re = Regex::new(r"(?m)^\d+\. .*$").unwrap();
    let actual: Vec<&str> = section_re.find_iter(output).map(|m| m.as_str()).collect();
    assert_eq!(actual, expected, "{label}: section headings");
}

/// Assert expected structure for a Stochastic OT formatted output.
fn assert_gla_sot_structure(output: &str, label: &str, duplicates: Duplicates) {
    assert!(
        output.contains("Gradual Learning Algorithm -- Stochastic OT"),
        "{label}: missing 'Stochastic OT' in header"
    );
    assert!(
        output.contains("OTSoft 2.7"),
        "{label}: missing version line"
    );
    assert_section_numbers(
        output,
        label,
        duplicates,
        &[
            "Ranking Values Found",
            "Matchup to Input Frequencies",
            "Ranking Value to Ranking Probability Conversion",
            "Active Constraints",
            "Testing the Grammar:  Details",
            "Parameter Values Used by the GLA",
        ],
    );
    assert!(
        !output.contains("(sorted)"),
        "{label}: VB6 prints no sorted ranking values section"
    );
    assert!(
        output.contains("Log likelihood of the data:"),
        "{label}: missing log likelihood line"
    );
    // MaxEnt-only sections must NOT appear
    assert!(
        !output.contains(". Weights Found"),
        "{label}: SOT output should not contain 'Weights Found'"
    );
}

/// Assert expected structure for a GLA-MaxEnt formatted output.
fn assert_gla_maxent_structure(output: &str, label: &str, duplicates: Duplicates) {
    assert!(
        output.contains("Gradual Learning Algorithm -- MaxEnt"),
        "{label}: missing 'MaxEnt' in header"
    );
    assert!(
        output.contains("OTSoft 2.7"),
        "{label}: missing version line"
    );
    assert_section_numbers(
        output,
        label,
        duplicates,
        &[
            "Weights Found",
            "Matchup to Input Frequencies",
            "Parameter Values Used by the GLA",
        ],
    );
    assert!(
        output.contains("Log likelihood of the data:"),
        "{label}: missing log likelihood line"
    );
    // SOT-only sections must NOT appear in MaxEnt output
    assert!(
        !output.contains("Testing the Grammar:  Details"),
        "{label}: MaxEnt output should not contain 'Testing the Grammar:  Details'"
    );
    assert!(
        !output.contains("Ranking Value to Ranking Probability Conversion"),
        "{label}: MaxEnt output should not contain pairwise probability section"
    );
    assert!(
        !output.contains(". Ranking Values Found"),
        "{label}: MaxEnt output should not contain 'Ranking Values Found'"
    );
}

#[test]
fn gla_structural_conformance() {
    let root = repo_root();

    // Both example files are tested; skip gracefully if an input file is missing.
    let cases: &[(&str, &str)] = &[
        (
            "examples/TinyIllustrativeFile.txt",
            "TinyIllustrativeFile.txt",
        ),
        (
            "examples/IlokanoHiatusResolution.txt",
            "IlokanoHiatusResolution.txt",
        ),
    ];

    for &(rel_path, filename) in cases {
        let input_text = match read_input_text(root.join(rel_path)) {
            Ok(t) => t,
            Err(_) => {
                eprintln!("gla_structural: [SKIP] {filename} — input file missing");
                continue;
            }
        };

        // Use a short training run (500 cycles) so the test is fast.

        // Stochastic OT
        let mut sot_opts = GlaOptions::new();
        sot_opts.maxent_mode = false;
        sot_opts.cycles = 500;
        sot_opts.test_trials = 100;
        let sot_output = ot_soft::format_gla_output(&input_text, filename, &sot_opts)
            .unwrap_or_else(|e| panic!("GLA-SOT failed for {filename}: {e}"));
        assert_gla_sot_structure(&sot_output, &format!("{filename}/sot"), Duplicates::Absent);

        // MaxEnt
        let mut maxent_opts = GlaOptions::new();
        maxent_opts.maxent_mode = true;
        maxent_opts.cycles = 500;
        maxent_opts.test_trials = 100;
        let maxent_output = ot_soft::format_gla_output(&input_text, filename, &maxent_opts)
            .unwrap_or_else(|e| panic!("GLA-MaxEnt failed for {filename}: {e}"));
        assert_gla_maxent_structure(
            &maxent_output,
            &format!("{filename}/maxent"),
            Duplicates::Absent,
        );
    }
}

// ── GLA convergence assertions ───────────────────────────────────────────────
//
// For TinyIllustrativeFile the RCD solution is known: *NoOns and *Coda rank
// strictly above Max and Dep.  After a full default training run, GLA should
// reliably produce ranking values (SOT) or weights (MaxEnt) that respect this
// ordering.  Constraint indices match the column order in the input file:
//   0 = *NoOns, 1 = *Coda, 2 = Max, 3 = Dep

#[test]
fn gla_convergence_tiny_illustrative() {
    let root = repo_root();
    let input_text = match read_input_text(root.join("examples/TinyIllustrativeFile.txt")) {
        Ok(t) => t,
        Err(_) => {
            eprintln!("gla_convergence: [SKIP] TinyIllustrativeFile.txt not found");
            return;
        }
    };

    // Use the default cycle count (1M) and plasticity schedule.  On this tiny
    // 4-constraint / 3-form file a complete run takes well under a second.

    // ── Stochastic OT ──────────────────────────────────────────────────────
    let mut sot_opts = GlaOptions::new();
    sot_opts.maxent_mode = false;
    sot_opts.test_trials = 1000; // enough trials for reliable frequency estimates
    let sot =
        ot_soft::run_gla(&input_text, &sot_opts).expect("GLA-SOT failed on TinyIllustrativeFile");

    // Constraint indices from TinyIllustrativeFile column order:
    //   0 = *NoOns,  1 = *Coda,  2 = Max,  3 = Dep
    let nosons = sot.get_ranking_value(0);
    let coda = sot.get_ranking_value(1);
    let max = sot.get_ranking_value(2);
    let dep = sot.get_ranking_value(3);

    // RCD stratum 1 (*NoOns, *Coda) must rank strictly above stratum 2 (Max, Dep).
    assert!(
        nosons > max,
        "SOT: *NoOns ({nosons:.4}) should rank above Max ({max:.4})"
    );
    assert!(
        nosons > dep,
        "SOT: *NoOns ({nosons:.4}) should rank above Dep ({dep:.4})"
    );
    assert!(
        coda > max,
        "SOT: *Coda ({coda:.4}) should rank above Max ({max:.4})"
    );
    assert!(
        coda > dep,
        "SOT: *Coda ({coda:.4}) should rank above Dep ({dep:.4})"
    );

    // Predicted winners: SOT test_probs are sampled — with 1000 trials and a
    // converged grammar the winner's frequency should be overwhelming.
    // Form 0 /a/: ?a=cand 0 wins over a=cand 1
    // Form 1 /tat/: ta=cand 0 wins over tat=cand 1
    // Form 2 /at/: ?a=cand 0 wins over ?at=cand 1, a=cand 2, at=cand 3
    for (form_idx, form_name) in [(0, "/a/"), (1, "/tat/"), (2, "/at/")] {
        let winner_prob = sot.get_test_prob(form_idx, 0);
        assert!(
            winner_prob > 0.5,
            "SOT: {form_name} winner (cand 0) should have predicted freq > 0.5, got {winner_prob:.4}"
        );
    }

    // ── Online MaxEnt ───────────────────────────────────────────────────────
    // MaxEnt weight ordering differs from SOT ranking: the grammar is correct iff
    //   w[Dep]   < w[*NoOns]  — so that ?a beats a  in /a/
    //   w[Max]   < w[*Coda]   — so that ta beats tat in /tat/
    // (The /at/ condition follows from both of the above.)
    //
    // Note: we compare weights directly rather than checking predicted probabilities,
    // because linearly-separable categorical data can drive weights to extreme values
    // that cause exp(-harmony) to underflow to 0 even for the correct winner.
    let mut me_opts = GlaOptions::new();
    me_opts.maxent_mode = true;
    me_opts.test_trials = 0;
    let me =
        ot_soft::run_gla(&input_text, &me_opts).expect("GLA-MaxEnt failed on TinyIllustrativeFile");

    let nosons = me.get_ranking_value(0); // *NoOns  (index 0 = col order in file)
    let coda = me.get_ranking_value(1); // *Coda
    let max_w = me.get_ranking_value(2); // Max
    let dep = me.get_ranking_value(3); // Dep

    // ?a wins /a/   iff H(?a) = w_Dep   < H(a)  = w_*NoOns
    assert!(
        dep < nosons,
        "MaxEnt: Dep weight ({dep:.4}) should be less than *NoOns ({nosons:.4})\n\
         (all weights: *NoOns={nosons:.4}, *Coda={coda:.4}, Max={max_w:.4}, Dep={dep:.4})"
    );
    // ta  wins /tat/ iff H(ta) = w_Max   < H(tat) = w_*Coda
    assert!(
        max_w < coda,
        "MaxEnt: Max weight ({max_w:.4}) should be less than *Coda ({coda:.4})\n\
         (all weights: *NoOns={nosons:.4}, *Coda={coda:.4}, Max={max_w:.4}, Dep={dep:.4})"
    );
}

// ── GLA structural conformance for AnttilaFinnishGenitivePlurals ─────────────
//
// This file has frequency data and 25 inputs, making it a more realistic test
// than TinyIllustrativeFile.  We verify structural correctness and that the
// grammar converges to produce reasonable predictions.

#[test]
fn gla_structural_anttila() {
    let root = repo_root();
    let input_text = match read_input_text(root.join("examples/AnttilaFinnishGenitivePlurals.txt"))
    {
        Ok(t) => t,
        Err(_) => {
            eprintln!("gla_structural_anttila: [SKIP] AnttilaFinnishGenitivePlurals.txt not found");
            return;
        }
    };

    let filename = "AnttilaFinnishGenitivePlurals.txt";

    // Stochastic OT — short run for speed
    let mut sot_opts = GlaOptions::new();
    sot_opts.maxent_mode = false;
    sot_opts.cycles = 500;
    sot_opts.test_trials = 100;
    let sot_output = ot_soft::format_gla_output(&input_text, filename, &sot_opts)
        .unwrap_or_else(|e| panic!("GLA-SOT failed for Anttila: {e}"));
    assert_gla_sot_structure(&sot_output, "Anttila/sot", Duplicates::Present);

    // GLA-MaxEnt — short run for speed
    let mut maxent_opts = GlaOptions::new();
    maxent_opts.maxent_mode = true;
    maxent_opts.cycles = 500;
    maxent_opts.test_trials = 100;
    let maxent_output = ot_soft::format_gla_output(&input_text, filename, &maxent_opts)
        .unwrap_or_else(|e| panic!("GLA-MaxEnt failed for Anttila: {e}"));
    assert_gla_maxent_structure(&maxent_output, "Anttila/maxent", Duplicates::Present);
}

// ── NHG structural conformance ──────────────────────────────────────────────
//
// NHG is stochastic, so we verify structural correctness and basic convergence
// properties rather than exact output matching.

fn assert_nhg_structure(output: &str, label: &str) {
    assert!(
        output.contains("Noisy Harmonic Grammar"),
        "{label}: missing 'Noisy Harmonic Grammar' in header"
    );
    assert!(
        output.contains("OTSoft 2.7"),
        "{label}: missing version line"
    );
    assert!(
        output.contains("1. Weights Found"),
        "{label}: missing section 1 (Weights Found)"
    );
    assert!(
        output.contains("2. Matchup to Input Frequencies"),
        "{label}: missing section 2 (Matchup to Input Frequencies)"
    );
    assert!(
        output.contains("3. Testing the Grammar:  Details"),
        "{label}: missing section 3 (Testing the Grammar:  Details)"
    );
    assert!(
        output.contains("Log likelihood of the data: "),
        "{label}: missing log likelihood line"
    );
    assert!(
        output.contains("4. Parameter Values Used"),
        "{label}: missing section 4 (Parameter Values Used)"
    );
}

#[test]
fn nhg_structural_conformance() {
    let root = repo_root();

    let cases: &[(&str, &str)] = &[
        (
            "examples/TinyIllustrativeFile.txt",
            "TinyIllustrativeFile.txt",
        ),
        (
            "examples/IlokanoHiatusResolution.txt",
            "IlokanoHiatusResolution.txt",
        ),
        (
            "examples/AnttilaFinnishGenitivePlurals.txt",
            "AnttilaFinnishGenitivePlurals.txt",
        ),
    ];

    for &(rel_path, filename) in cases {
        let input_text = match read_input_text(root.join(rel_path)) {
            Ok(t) => t,
            Err(_) => {
                eprintln!("nhg_structural: [SKIP] {filename} — input file missing");
                continue;
            }
        };

        let mut opts = NhgOptions::new();
        opts.cycles = 500;
        opts.test_trials = 100;
        let output = ot_soft::format_nhg_output(&input_text, filename, &opts)
            .unwrap_or_else(|e| panic!("NHG failed for {filename}: {e}"));
        assert_nhg_structure(&output, filename);
    }
}

// ── Unit tests for HTML extraction ──────────────────────────────────────────

#[cfg(test)]
mod html_extraction_tests {
    use super::*;

    /// Only the tables of a page, as grids of rows × cells.
    fn extract_html_tables(html: &str) -> Vec<Vec<Vec<HtmlCell>>> {
        let mut tables: Vec<Vec<Vec<HtmlCell>>> = Vec::new();
        for item in extract_html_items(html) {
            if let HtmlItem::Row { table, cells, .. } = item {
                tables.resize_with(table + 1, Vec::new);
                tables[table].push(cells);
            }
        }
        tables
    }

    #[test]
    fn extract_rust_style_html() {
        let html = r#"
        <table>
          <tr>
            <th>/a/</th>
            <th class="cl8">*NoOns</th>
            <th class="cl10">*Coda</th>
          </tr>
          <tr>
            <td>&#x261E;&nbsp;?a</td>
            <td class="cl8">&nbsp;</td>
            <td class="cl9">*</td>
          </tr>
          <tr>
            <td>&nbsp;&nbsp;&nbsp;a</td>
            <td class="cl8">*!</td>
            <td class="cl9">&nbsp;</td>
          </tr>
        </table>
        "#;

        let tables = extract_html_tables(html);
        assert_eq!(tables.len(), 1);
        let table = &tables[0];
        assert_eq!(table.len(), 3); // header + winner + loser

        // Header row
        assert_eq!(table[0][0].text, "/a/");
        assert_eq!(table[0][1].text, "*NoOns");
        assert_eq!(table[0][1].class, Some("cl8".into()));
        assert_eq!(table[0][2].class, Some("cl10".into()));

        // Winner row
        assert_eq!(table[1][0].text, "☞ ?a");
        assert_eq!(table[1][1].class, Some("cl8".into()));
        assert_eq!(table[1][2].class, Some("cl9".into()));

        // Loser row
        assert_eq!(table[2][1].text, "*!");
        assert_eq!(table[2][1].class, Some("cl8".into()));
    }

    #[test]
    fn extract_vb6_style_html() {
        // VB6 puts classes on <p> elements nested inside <TD>
        let html = r#"
        <TABLE>
          <TR>
            <TD>/a/: </TD>
            <TD ALIGN=Center>
            <p class="test cl8">
            *NoOns</TD>
            <TD ALIGN=Center>
            *Coda</TD>
          </TR>
          <TR>
            <TD>☞ ?a</TD>
            <TD ALIGN=Center>
            <p class="test cl8">
            &nbsp;</TD>
            <TD ALIGN=Center>
            <p class="test cl9">
            *</TD>
          </TR>
        </TABLE>
        "#;

        let tables = extract_html_tables(html);
        assert_eq!(tables.len(), 1);
        let table = &tables[0];

        // Header: *NoOns cell has cl8
        assert_eq!(table[0][1].text, "*NoOns");
        assert_eq!(table[0][1].class, Some("cl8".into()));
        // *Coda has no class
        assert_eq!(table[0][2].text, "*Coda");
        assert_eq!(table[0][2].class, None);

        // Winner: cl8 on first violation cell, cl9 on second
        assert_eq!(table[1][1].class, Some("cl8".into()));
        assert_eq!(table[1][2].class, Some("cl9".into()));
    }

    fn text(line: &str) -> HtmlItem {
        HtmlItem::Text(line.to_string())
    }

    #[test]
    fn text_breaks_at_blocks_and_collapses_whitespace() {
        // Inline tags do not break or space text; empty blocks give no lines.
        let html = "<style>p { }</style><body><p><p><b>1. </b>\r\n  <i>Re</i>sult</b><p>\none<br>two\n\tthree<h2>four</h2>five";
        assert_eq!(
            extract_html_items(html),
            ["1. Result", "one", "two three", "four", "five"].map(text)
        );
    }

    #[test]
    fn text_decodes_entities_once() {
        let html = "<p>a &gt;&gt; b >> c &amp;lt; &quot;d&quot; &#9758;&#x261E; &rarr; 1 < 2</p><p>x&nbsp;&nbsp y &bogus;</p>";
        assert_eq!(
            extract_html_items(html),
            [
                "a >> b >> c &lt; \"d\" ☞☞ → 1 < 2",
                "x\u{A0}\u{A0} y &bogus;"
            ]
            .map(text)
        );
    }

    #[test]
    fn text_keeps_its_place_among_tables() {
        // VB6 style: no <table> opening, no </td>. Text astray inside a table is kept too.
        let html = "<title>T</title>before<tr><td>a</tr>within<tr>stray<td>b</tr></table>\
                    between<table><tr><td>c</td></tr></table>after";
        let row = |table, row, cell: &str| HtmlItem::Row {
            table,
            row,
            cells: vec![HtmlCell {
                text: cell.to_string(),
                class: None,
            }],
        };
        assert_eq!(
            extract_html_items(html),
            [
                text("[title] T"),
                text("before"),
                row(0, 0, "a"),
                text("within"),
                text("stray"),
                row(0, 1, "b"),
                text("between"),
                row(1, 0, "c"),
                text("after"),
            ]
        );
    }

    #[test]
    fn comparison_detects_changed_dropped_and_moved_text() {
        let case: TestCase = serde_json::from_str(
            r#"{"id": "t", "input_file": "", "apriori_file": null, "algorithm": "rcd",
                "format": "html", "params": {}, "golden_file": ""}"#,
        )
        .unwrap();
        let vb6 = "<title>OTSoft 2.7 f.txt</title><p><p>3-01-2026, 3:53 p.m.\
                   <p><b>1. Result</b><p><p>Found.<p><tr><td>x</tr></table><p>";
        let diff = |rust: &str| compare_case(&case, vb6.as_bytes(), vb6, rust);

        let rust = "<title>OTSoft 2.8 f.txt</title><p>12-30-2026, 11:05 a.m.</p>\
                    <h2>1. Result</h2><p>Found.</p><table><tr><td>x</td></tr></table>";
        assert_eq!(diff(rust), None);
        for (what, from, to) in [
            ("changed heading", "1. Result", "1. Results"),
            ("dropped paragraph", "<p>Found.</p>", ""),
            ("changed title", "f.txt", "g.txt"),
            ("other date format", "a.m.", "am"),
        ] {
            assert!(diff(&rust.replace(from, to)).is_some(), "{what}");
        }
        let moved = rust.replace("<p>Found.</p>", "") + "<p>Found.</p>";
        assert!(diff(&moved).is_some(), "moved paragraph");
    }
}

#[cfg(test)]
mod diff_tests {
    use super::*;

    #[test]
    fn diff_reports_all_changed_lines() {
        let e = text_lines("a\nb\nc\nd");
        let a = text_lines("a\nB\nc\nD");
        assert_eq!(diff_lines(&e, &a), vec!["- b", "+ B", "- d", "+ D"]);
        assert!(diff_lines(&e, &e).is_empty());
    }
}
