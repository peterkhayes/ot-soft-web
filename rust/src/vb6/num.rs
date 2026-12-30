//! VB6 numeric semantics: `Val`, `IsNumeric`, `CLng`, and `Single` handling.

/// Characters VB6 `Val` ignores anywhere inside a number.
const VAL_IGNORED: [char; 4] = [' ', '\t', '\n', '\r'];

/// Round a value to VB6 `Single` precision (an `f32`), keeping it as `f64`.
pub fn to_single(value: f64) -> f64 {
    (value as f32) as f64
}

/// Significant digits VB6 shows for a `Single`.
const SINGLE_SIGNIFICANT_DIGITS: usize = 7;
/// Significant digits VB6 shows for a `Double`.
const DOUBLE_SIGNIFICANT_DIGITS: usize = 15;
/// VB6 `Str()` of a `Single`: seven significant digits, a leading space for
/// non-negative values (the sign slot), no leading zero below 1 (`" .5"`), and
/// E-notation with a signed two-digit exponent when the fixed form would need more
/// than seven integer digits or more than seven digits after the point
/// (`" 3.99168E+07"`, `" 9.828874E-02"`, but `" .0844279"` and `" .0009529"`; MaxEnt
/// history goldens). Callers typically `Trim` the result.
pub fn str_single(value: f32) -> String {
    str_with_digits(f64::from(value), SINGLE_SIGNIFICANT_DIGITS)
}

/// VB6 `Str()` of a `Double`: as [`str_single`] but with fifteen significant digits.
pub fn str_double(value: f64) -> String {
    str_with_digits(value, DOUBLE_SIGNIFICANT_DIGITS)
}

/// Shared body of `Str` for floating-point types with `significant_digits` of precision.
fn str_with_digits(value: f64, significant_digits: usize) -> String {
    let max_fixed_exponent = significant_digits as i32 - 1;
    let sign = if value.is_sign_negative() && value != 0.0 {
        "-"
    } else {
        " "
    };
    if value == 0.0 {
        return format!("{sign}0");
    }
    // Exact decimal expansion, rounded to the significant digits.
    let scientific = format!("{:.*e}", significant_digits - 1, value.abs());
    let (mantissa, exponent) = scientific
        .split_once('e')
        .expect("`e` format has an exponent");
    let exponent: i32 = exponent.parse().expect("`e` format exponent is an integer");
    let digits: String = mantissa.chars().filter(|c| *c != '.').collect();
    let digits = digits.trim_end_matches('0');

    // Below 1, the fixed form's digits after the point are the leading zeros plus `digits`.
    let fixed = if exponent < 0 {
        (-exponent - 1) as usize + digits.len() <= significant_digits
    } else {
        exponent <= max_fixed_exponent
    };
    let body = if fixed {
        if exponent < 0 {
            format!(".{}{}", "0".repeat((-exponent - 1) as usize), digits)
        } else {
            let int_len = exponent as usize + 1;
            let padded = format!("{digits:0<int_len$}");
            let (int_part, frac_part) = padded.split_at(int_len);
            if frac_part.is_empty() {
                int_part.to_string()
            } else {
                format!("{int_part}.{frac_part}")
            }
        }
    } else {
        let (first, rest) = digits.split_at(1);
        let mantissa = if rest.is_empty() {
            first.to_string()
        } else {
            format!("{first}.{rest}")
        };
        let exp_sign = if exponent < 0 { '-' } else { '+' };
        format!("{mantissa}E{exp_sign}{:02}", exponent.abs())
    };
    format!("{sign}{body}")
}

/// VB6 `CStr(<Single>)` (implicit Single-to-String conversion). Unlike `Str` it has no sign
/// slot and keeps the leading zero below 1 (`0.5`, not `.5`).
pub fn cstr_single(value: f32) -> String {
    let trimmed = str_single(value).trim().to_string();
    match trimmed.strip_prefix('-') {
        Some(rest) if rest.starts_with('.') => format!("-0{rest}"),
        _ if trimmed.starts_with('.') => format!("0{trimmed}"),
        _ => trimmed,
    }
}

/// What VB6 `Print #file, <Single>;` writes: the `Str` text, but with the leading zero
/// below 1 (`" 0.2801093 "`, as `CStr`), plus a trailing space.
pub fn print_single(value: f32) -> String {
    print_number(&str_single(value))
}

/// What VB6 `Print #file, <Double>;` writes: as [`print_single`] (leading zero assumed
/// by analogy; no `Double` golden yet).
pub fn print_double(value: f64) -> String {
    print_number(&str_double(value))
}

/// `Print #` text from `Str` text: keep the sign slot, add the leading zero, add a space.
fn print_number(str_text: &str) -> String {
    let (sign, body) = str_text.split_at(1);
    let zero = if body.starts_with('.') { "0" } else { "" };
    format!("{sign}{zero}{body} ")
}

/// VB6 `Str()` of a `Long`: a sign slot, then the digits (` 5`, `-5`).
pub fn str_long(value: i64) -> String {
    if value < 0 {
        value.to_string()
    } else {
        format!(" {value}")
    }
}

/// What VB6 `Print #file, <Long>;` writes: a sign slot, the digits, and a trailing space.
pub fn print_long(value: i64) -> String {
    format!("{} ", str_long(value))
}

/// VB6 `Format(<Single>, "##,##0.000...")` with `places` decimals: thousands separators, ties
/// rounded away from zero, and the minus sign kept for negative values that round to zero
/// (`-0.000`).
///
/// VB6 rounds twice: first to the seven digits a `Single` shows, then to `places`
/// (23.774496 is 23.7745, hence 23.775).
pub fn format_fixed(value: f32, places: usize) -> String {
    format_with_digits(f64::from(value), places, SINGLE_SIGNIFICANT_DIGITS)
}

/// VB6 `Format(<Double>, "##,##0.000...")`: as [`format_fixed`], from the fifteen digits of a
/// `Double`.
pub fn format_fixed_double(value: f64, places: usize) -> String {
    format_with_digits(value, places, DOUBLE_SIGNIFICANT_DIGITS)
}

/// Integer and fractional digits of `value` (not negative) rounded to `significant_digits`,
/// with at least `min_fraction` fractional digits.
fn decimal_digits(value: f64, significant_digits: usize, min_fraction: usize) -> (String, String) {
    let scientific = format!("{:.*e}", significant_digits - 1, value);
    let (mantissa, exponent) = scientific
        .split_once('e')
        .expect("`e` format has an exponent");
    let exponent: i32 = exponent.parse().expect("`e` format exponent is an integer");
    let digits = mantissa.replace('.', "");
    let (int_part, frac_part) = if exponent < 0 {
        let zeros = "0".repeat((-exponent - 1) as usize);
        ("0".to_string(), format!("{zeros}{digits}"))
    } else {
        let int_len = exponent as usize + 1;
        let padded = format!("{digits:0<int_len$}");
        let (int_part, frac_part) = padded.split_at(int_len);
        (int_part.to_string(), frac_part.to_string())
    };
    (int_part, format!("{frac_part:0<min_fraction$}"))
}

/// Shared body of `Format` for floating-point types with `significant_digits` of precision.
fn format_with_digits(value: f64, places: usize, significant_digits: usize) -> String {
    let (int_part, frac_part) = decimal_digits(value.abs(), significant_digits, places + 1);
    let kept = int_part.len() + places;
    let digits: Vec<u8> = format!("{int_part}{frac_part}")
        .bytes()
        .map(|b| b - b'0')
        .collect();
    let mut rounded: Vec<u8> = digits[..kept].to_vec();
    if digits[kept] >= 5 {
        let mut i = kept;
        loop {
            if i == 0 {
                rounded.insert(0, 1);
                break;
            }
            i -= 1;
            if rounded[i] == 9 {
                rounded[i] = 0;
            } else {
                rounded[i] += 1;
                break;
            }
        }
    }
    let int_len = rounded.len() - places;
    let to_text = |ds: &[u8]| -> String { ds.iter().map(|d| (d + b'0') as char).collect() };
    let int_digits = to_text(&rounded[..int_len]);
    let mut grouped = String::new();
    for (i, ch) in int_digits.chars().enumerate() {
        if i > 0 && (int_digits.len() - i) % 3 == 0 {
            grouped.push(',');
        }
        grouped.push(ch);
    }
    let sign = if value < 0.0 { "-" } else { "" };
    if places == 0 {
        format!("{sign}{grouped}")
    } else {
        format!("{sign}{grouped}.{}", to_text(&rounded[int_len..]))
    }
}

/// VB6 `Val`: parse the longest numeric prefix of `s`, returning 0 if none.
///
/// - Spaces, tabs, CR and LF are ignored everywhere (`Val("1 2 3") = 123`).
/// - Accepts a leading sign, decimal point, and exponent (`E`/`e`/`D`/`d`).
/// - `&H...` (hex) and `&O...` / `&...` (octal) prefixes; as in VB6, up to
///   4 hex digits (or 6 octal digits) wrap to a signed 16-bit Integer and up
///   to 8 hex digits (11 octal digits) wrap to a signed 32-bit Long.
/// - Thousands separators stop the parse (`Val("1,000") = 1`).
pub fn val(s: &str) -> f64 {
    let chars: Vec<char> = s.chars().filter(|c| !VAL_IGNORED.contains(c)).collect();
    if chars.first() == Some(&'&') {
        return val_radix(&chars[1..]);
    }
    let mut pos = 0;
    let mut text = String::new();
    if let Some(&c) = chars.get(pos)
        && (c == '+' || c == '-')
    {
        text.push(c);
        pos += 1;
    }
    let mut digits = 0;
    while let Some(&c) = chars.get(pos).filter(|c| c.is_ascii_digit()) {
        text.push(c);
        digits += 1;
        pos += 1;
    }
    if chars.get(pos) == Some(&'.') {
        text.push('.');
        pos += 1;
        while let Some(&c) = chars.get(pos).filter(|c| c.is_ascii_digit()) {
            text.push(c);
            digits += 1;
            pos += 1;
        }
    }
    if digits == 0 {
        return 0.0;
    }
    if chars
        .get(pos)
        .is_some_and(|c| matches!(c, 'e' | 'E' | 'd' | 'D'))
    {
        let mut exp = String::from("e");
        let mut p = pos + 1;
        if let Some(&c) = chars.get(p).filter(|c| **c == '+' || **c == '-') {
            exp.push(c);
            p += 1;
        }
        let start = p;
        while let Some(&c) = chars.get(p).filter(|c| c.is_ascii_digit()) {
            exp.push(c);
            p += 1;
        }
        if p > start {
            text.push_str(&exp);
        }
    }
    text.parse::<f64>().unwrap_or(0.0)
}

/// Parse the part of a `Val` string after `&`: `H`/`h` hex, `O`/`o` or bare
/// digits octal.
fn val_radix(rest: &[char]) -> f64 {
    let (radix, digits_start, wrap_16, wrap_32) = match rest.first() {
        Some('H' | 'h') => (16, 1, 4, 8),
        Some('O' | 'o') => (8, 1, 6, 11),
        _ => (8, 0, 6, 11),
    };
    let digits: Vec<u32> = rest[digits_start.min(rest.len())..]
        .iter()
        .map_while(|c| c.to_digit(radix))
        .collect();
    let value = digits
        .iter()
        .fold(0u64, |acc, &d| acc * radix as u64 + d as u64);
    let n = digits.len();
    if n == 0 {
        0.0
    } else if n <= wrap_16 && (radix == 16 || value <= 0xFFFF) {
        (value as u16 as i16) as f64
    } else if n <= wrap_32 {
        (value as u32 as i32) as f64
    } else {
        0.0
    }
}

/// VB6 `IsNumeric` for a string argument (en-US locale).
///
/// Leading/trailing whitespace is trimmed. Accepts a leading or trailing
/// sign, a leading `$`, parentheses for negatives, comma thousands
/// separators in the integer part, a decimal point, an `E`/`D` exponent, and
/// `&H`/`&O` literals. Empty/blank strings are not numeric. Note that
/// `IsNumeric` is more permissive than `Val`: `"1,000"` and `"$5"` are
/// numeric, though `Val` reads only `1` and `0` from them.
pub fn is_numeric(s: &str) -> bool {
    let t = s.trim_matches(|c: char| VAL_IGNORED.contains(&c));
    if t.is_empty() {
        return false;
    }
    if let Some(rest) = t.strip_prefix('&') {
        let (radix, body) = match rest.chars().next() {
            Some('H' | 'h') => (16, &rest[1..]),
            Some('O' | 'o') => (8, &rest[1..]),
            _ => (8, rest),
        };
        let body = body.trim_end_matches('&');
        return !body.is_empty() && body.chars().all(|c| c.is_digit(radix));
    }
    let mut t = t;
    if let Some(inner) = t.strip_prefix('(').and_then(|r| r.strip_suffix(')')) {
        t = inner.trim();
    }
    let mut chars: Vec<char> = t.chars().collect();
    if matches!(chars.first(), Some('+' | '-')) {
        chars.remove(0);
    } else if matches!(chars.last(), Some('+' | '-')) {
        chars.pop();
    }
    while chars.first().is_some_and(|c| c.is_whitespace()) {
        chars.remove(0);
    }
    if chars.first() == Some(&'$') {
        chars.remove(0);
    }
    let mut pos = 0;
    let mut digits = 0;
    while let Some(c) = chars.get(pos).filter(|c| c.is_ascii_digit() || **c == ',') {
        if c.is_ascii_digit() {
            digits += 1;
        }
        pos += 1;
    }
    if chars.get(pos) == Some(&'.') {
        pos += 1;
        while chars.get(pos).is_some_and(|c| c.is_ascii_digit()) {
            digits += 1;
            pos += 1;
        }
    }
    if digits == 0 {
        return false;
    }
    if chars
        .get(pos)
        .is_some_and(|c| matches!(c, 'e' | 'E' | 'd' | 'D'))
    {
        pos += 1;
        if chars.get(pos).is_some_and(|c| *c == '+' || *c == '-') {
            pos += 1;
        }
        let start = pos;
        while chars.get(pos).is_some_and(|c| c.is_ascii_digit()) {
            pos += 1;
        }
        if pos == start {
            return false;
        }
    }
    pos == chars.len()
}

/// VB6 `CLng`: round to the nearest integer, ties to even (banker's
/// rounding). VB6 raises an overflow error outside the `Long` range; here
/// the result saturates.
pub fn clng(value: f64) -> i32 {
    value.round_ties_even() as i32
}

/// `s.IsAnInteger` (`s.bas:75`): after `Trim` and an optional leading `-`, every character is a
/// digit. (So `""` and `"-"` count as integers.)
pub fn is_an_integer(s: &str) -> bool {
    let trimmed = super::text::trim(s);
    let digits = trimmed.strip_prefix('-').unwrap_or(trimmed);
    digits.chars().all(|c| c.is_ascii_digit())
}

/// Parse a violation cell as VB6's text-file reader does: if `IsNumeric`,
/// `CLng(Val(cell))` (so `"1.5"` becomes 2 and `"2.5"` becomes 2); otherwise
/// the cell is left at its default of 0.
pub fn parse_violation(cell: &str) -> i32 {
    if is_numeric(cell) { clng(val(cell)) } else { 0 }
}

/// Parse a frequency cell as VB6 does: `Val` stored into a `Single`.
pub fn parse_frequency(cell: &str) -> f64 {
    to_single(val(cell))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn val_matches_vb6() {
        assert_eq!(val("  1 2 3"), 123.0);
        assert_eq!(val("2abc"), 2.0);
        assert_eq!(val("abc"), 0.0);
        assert_eq!(val(""), 0.0);
        assert_eq!(val("&HFF"), 255.0);
        assert_eq!(val("&HFFFF"), -1.0);
        assert_eq!(val("&O17"), 15.0);
        assert_eq!(val("1e2"), 100.0);
        assert_eq!(val("1.5D1"), 15.0);
        assert_eq!(val("1e"), 1.0);
        assert_eq!(val(".5"), 0.5);
        assert_eq!(val("5."), 5.0);
        assert_eq!(val("-3.5x"), -3.5);
        assert_eq!(val("- 3"), -3.0);
        assert_eq!(val("."), 0.0);
        assert_eq!(val("1,000"), 1.0);
        assert_eq!(val("\t7\t"), 7.0);
    }

    #[test]
    fn is_numeric_matches_vb6() {
        for s in [
            "1", " 1.5 ", "-2", "+2", "5-", ".5", "1e5", "1,000", "&HFF", "$5", "(3)", "1D2",
        ] {
            assert!(is_numeric(s), "{s:?} should be numeric");
        }
        for s in [
            "", "  ", "x", "1x", "1 2", ".", "-", "1e", "&H", "&HG", "1.2.3",
        ] {
            assert!(!is_numeric(s), "{s:?} should not be numeric");
        }
    }

    #[test]
    fn clng_uses_bankers_rounding() {
        assert_eq!(clng(1.5), 2);
        assert_eq!(clng(2.5), 2);
        assert_eq!(clng(3.5), 4);
        assert_eq!(clng(-1.5), -2);
        assert_eq!(clng(-2.5), -2);
        assert_eq!(clng(0.4), 0);
    }

    #[test]
    fn violation_parsing() {
        assert_eq!(parse_violation("1.0"), 1);
        assert_eq!(parse_violation("1.5"), 2);
        assert_eq!(parse_violation("2.5"), 2);
        assert_eq!(parse_violation("1,000"), 1);
        assert_eq!(parse_violation("x"), 0);
        assert_eq!(parse_violation(""), 0);
    }

    #[test]
    fn str_single_matches_vb6() {
        assert_eq!(str_single(0.0), " 0");
        assert_eq!(str_single(24.0), " 24");
        assert_eq!(str_single(-1.0), "-1");
        assert_eq!(str_single(0.5), " .5");
        assert_eq!(str_single(-2.25), "-2.25");
        assert_eq!(str_single(1234567.0), " 1234567");
        assert_eq!(str_single(3628800.0), " 3628800");
        assert_eq!(str_single(39916800.0), " 3.99168E+07");
        assert_eq!(str_single(6227020800.0), " 6.227021E+09");
        assert_eq!(str_single(0.00123), " .00123");
        assert_eq!(str_single(0.0009529), " .0009529");
        assert_eq!(str_single(0.0844279), " .0844279");
        assert_eq!(str_single(0.09828874), " 9.828874E-02");
        assert_eq!(str_single(0.001429231), " 1.429231E-03");
        assert_eq!(str_single(1e-9), " 1E-09");
        assert_eq!(str_single(1.0e10), " 1E+10");
    }

    #[test]
    fn print_double_and_long_match_vb6() {
        assert_eq!(print_double(1.0), " 1 ");
        assert_eq!(print_double(std::f64::consts::E), " 2.71828182845905 ");
        assert_eq!(print_double(0.25), " 0.25 ");
        assert_eq!(print_long(3031), " 3031 ");
        assert_eq!(print_long(-2), "-2 ");
        assert_eq!(print_long(0), " 0 ");
    }

    #[test]
    fn single_precision_round_trip() {
        assert_eq!(parse_frequency("33.3") as f32, 33.3_f32);
        assert_eq!(parse_frequency("2abc"), 2.0);
        assert_eq!(parse_frequency("0.5"), 0.5);
    }

    #[test]
    fn cstr_and_print_single() {
        assert_eq!(cstr_single(0.5), "0.5");
        assert_eq!(cstr_single(-0.25), "-0.25");
        assert_eq!(cstr_single(3.0), "3");
        assert_eq!(cstr_single(0.0001), "0.0001");
        assert_eq!(print_single(0.0), " 0 ");
        assert_eq!(print_single(-1.5), "-1.5 ");
        assert_eq!(print_single(0.2801093), " 0.2801093 ");
        assert_eq!(print_single(-0.5), "-0.5 ");
        assert_eq!(print_single(0.05476769), " 5.476769E-02 ");
    }

    #[test]
    fn format_fixed_matches_vb6_format() {
        assert_eq!(format_fixed(0.0, 3), "0.000");
        assert_eq!(format_fixed(1.0, 3), "1.000");
        assert_eq!(format_fixed(-2.772589, 3), "-2.773");
        assert_eq!(format_fixed(1234.5, 3), "1,234.500");
        assert_eq!(format_fixed(0.5, 0), "1");
        assert_eq!(format_fixed(0.125, 2), "0.13");
        assert_eq!(format_fixed(999.9996, 3), "1,000.000");
        assert_eq!(format_fixed(-0.0001, 3), "-0.000");
        assert_eq!(format_fixed(1234567.0, 1), "1,234,567.0");
        // Rounded to seven digits first (random sweep, MaxEnt weights).
        assert_eq!(format_fixed(23.774_496, 3), "23.775");
        assert_eq!(format_fixed(11.859_498, 3), "11.860");
    }
}
