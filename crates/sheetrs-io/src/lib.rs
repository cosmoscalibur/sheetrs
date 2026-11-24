//! Lexical rules that the format readers share, as `LibreOffice` 26.8 applies them to the
//! text of a file.

mod number_format;
pub use number_format::{
    NumberFormatKind, built_in_number_format, number_format_kind, office_number_format,
};

use sheetrs_core::DateSystem;

/// The whitespace skipped around a shared string reference and a date: XML whitespace, the
/// spaces U+2000 to U+200B and the line and paragraph separators.
#[must_use]
pub fn is_wide_whitespace(character: char) -> bool {
    matches!(
        character,
        ' ' | '\t' | '\r' | '\n' | '\u{2000}'..='\u{200B}' | '\u{2028}' | '\u{2029}'
    )
}

/// The longest prefix of `text` of the form `digits[.digits][e[+-]digits]` or `.digits[...]`,
/// if it has at least one digit in its mantissa.
#[must_use]
pub fn decimal_prefix(text: &str) -> Option<&str> {
    let bytes = text.as_bytes();
    let count_digits = |from: usize| {
        bytes.get(from..).map_or(0, |tail| {
            tail.iter().take_while(|byte| byte.is_ascii_digit()).count()
        })
    };
    let integer = count_digits(0);
    let mut end = integer;
    let mut mantissa_digits = integer;
    if bytes.get(end) == Some(&b'.') {
        let fraction = count_digits(end + 1);
        end += 1 + fraction;
        mantissa_digits += fraction;
    }
    if mantissa_digits == 0 {
        return None;
    }
    if matches!(bytes.get(end), Some(b'e' | b'E')) {
        let sign = usize::from(matches!(bytes.get(end + 1), Some(b'+' | b'-')));
        let exponent = count_digits(end + 1 + sign);
        if exponent > 0 {
            end += 1 + sign + exponent;
        }
    }
    text.get(..end)
}

/// What a date-time does with the fraction of its seconds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Fraction {
    /// The fraction is dropped.
    Dropped,
    /// The fraction counts in the serial number.
    Kept,
}

/// How a format reads the text of a date-time.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DateRules {
    /// What happens to the fraction of the seconds.
    pub fraction: Fraction,
    /// Whether a year before 1 counts as in the calendar without a year 0, where -1 is the year
    /// before 1, or as the astronomical year of that number.
    pub no_year_zero: bool,
}

impl DateRules {
    /// The dates of an XLSX cell of type `d`.
    pub const XLSX: Self = Self {
        fraction: Fraction::Dropped,
        no_year_zero: false,
    };
    /// The dates of an ODS `office:date-value`.
    pub const ODS: Self = Self {
        fraction: Fraction::Kept,
        no_year_zero: true,
    };
}

/// The day and the time of day of an ISO 8601 date-time, as `iso_date` reads them.
struct DateTime<'a> {
    /// The serial number of the day, after the offset.
    day: i64,
    /// Seconds of the day, after the offset.
    seconds: i64,
    /// The digits after the decimal point of the seconds.
    fraction_digits: &'a str,
}

/// Splits `text` into its day and time of day, or `None` when it is not an ISO 8601 date-time.
fn date_time(text: &str, system: DateSystem, rules: DateRules) -> Option<DateTime<'_>> {
    let text = text.trim_matches(is_wide_whitespace);
    let (year, rest) = split_year(text)?;
    let (month, rest) = fixed_digits(rest.strip_prefix('-')?, 2)?;
    let (day, rest) = fixed_digits(rest.strip_prefix('-')?, 2)?;
    let astronomical_year = if rules.no_year_zero && year < 0 {
        year + 1
    } else {
        year
    };
    let (month, day) = (u32::try_from(month).ok()?, u32::try_from(day).ok()?);
    // A cell of type `d` of an XLSX worksheet goes through the date class of the office, which
    // before year 1 is not a calendar; the date of ODS is the astronomical one.
    let days = if rules.no_year_zero {
        system.serial_of_date(astronomical_year, month, day)?
    } else {
        system.serial_of_office_date(astronomical_year, month, day)?
    };
    let (seconds_of_day, fraction_digits, rest) = match rest.strip_prefix(['T', 't']) {
        Some(time) => time_of_day(time)?,
        None => (0, "", rest),
    };
    let seconds = seconds_of_day - utc_offset(rest)?;
    Some(DateTime {
        day: days + seconds.div_euclid(86_400),
        seconds: seconds.rem_euclid(86_400),
        fraction_digits,
    })
}

/// The serial number of an ISO 8601 date or date-time (`2020-01-02`, `2020-01-02T10:30:00+01:00`),
/// or `None` when the text is not one.
///
/// The year has one or more digits, an optional minus sign and a value from -32768 to 32767
/// other than 0. Fractional seconds are dropped or kept as the rules say. `Z` is UTC; a
/// positive offset counts its hours only and a negative one counts its minutes twice, up to 14
/// hours.
#[must_use]
pub fn iso_date(text: &str, system: DateSystem, rules: DateRules) -> Option<f64> {
    let DateTime {
        day,
        seconds: time,
        fraction_digits,
    } = date_time(text, system, rules)?;
    // Summed in this order, which is the one that reproduces `LibreOffice` bit for bit.
    let whole_days = f64::from(i32::try_from(day).ok()?);
    let fraction_of =
        |count: i64, per_day: f64| Some(f64::from(i32::try_from(count).ok()?) / per_day);
    let seconds = match rules.fraction {
        Fraction::Dropped => f64::from(i32::try_from(time % 60).ok()?),
        Fraction::Kept => {
            let digits = fraction_digits
                .get(..fraction_digits.len().min(9))
                .unwrap_or_default();
            let tail: f64 = format!("0.{digits}").parse().unwrap_or(0.0);
            f64::from(i32::try_from(time % 60).ok()?) + if digits.is_empty() { 0.0 } else { tail }
        }
    };
    Some(
        whole_days
            + fraction_of(time / 3600, 24.0)?
            + fraction_of(time % 3600 / 60, 1440.0)?
            + seconds / 86_400.0,
    )
}

/// The serial number of the day of an ISO 8601 date or date-time, without its time of day.
#[must_use]
pub fn iso_day(text: &str, system: DateSystem, rules: DateRules) -> Option<i64> {
    date_time(text, system, rules).map(|date_time| date_time.day)
}

fn split_year(text: &str) -> Option<(i64, &str)> {
    let (negative, unsigned) = match text.strip_prefix('-') {
        Some(after) => (true, after),
        None => (false, text),
    };
    let digits = unsigned.bytes().take_while(u8::is_ascii_digit).count();
    let (year_digits, rest) = unsigned.split_at(digits);
    let significant = year_digits.trim_start_matches('0');
    if year_digits.is_empty() || significant.len() > 5 {
        return None;
    }
    let magnitude: i64 = if significant.is_empty() {
        0
    } else {
        significant.parse().ok()?
    };
    let year = if negative { -magnitude } else { magnitude };
    ((-32_768..=32_767).contains(&year) && year != 0).then_some((year, rest))
}

/// `count` ASCII digits as a number, and what follows them.
fn fixed_digits(text: &str, count: usize) -> Option<(i64, &str)> {
    let digits = text.get(..count)?;
    if !digits.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    Some((digits.parse().ok()?, text.get(count..)?))
}

/// `hh:mm:ss` with optional fractional seconds, as seconds of the day, and what follows.
///
/// The fraction needs a `.` or `,` and at least one digit, and is returned as its digits. Hour
/// 24 is midnight at the end of the day and takes no fraction in its first nine digits.
fn time_of_day(text: &str) -> Option<(i64, &str, &str)> {
    let (hours, rest) = fixed_digits(text, 2)?;
    let (minutes, rest) = fixed_digits(rest.strip_prefix(':')?, 2)?;
    let (seconds, rest) = fixed_digits(rest.strip_prefix(':')?, 2)?;
    if hours > 24 || minutes > 59 || seconds > 59 {
        return None;
    }
    let (fraction_digits, rest) = match rest.strip_prefix(['.', ',']) {
        Some(fraction) => {
            let digits = fraction.bytes().take_while(u8::is_ascii_digit).count();
            if digits == 0 {
                return None;
            }
            fraction.split_at(digits)
        }
        None => ("", rest),
    };
    let leading_fraction_is_zero = fraction_digits.bytes().take(9).all(|digit| digit == b'0');
    if hours == 24 && (minutes + seconds > 0 || !leading_fraction_is_zero) {
        return None;
    }
    Some((hours * 3600 + minutes * 60 + seconds, fraction_digits, rest))
}

/// The offset in seconds of a trailing `Z`, `+hh:mm`, `-hh:mm` or nothing, as the oracle counts it.
fn utc_offset(text: &str) -> Option<i64> {
    if text.is_empty() || text == "Z" || text == "z" {
        return Some(0);
    }
    let positive = match text.get(..1)? {
        "+" => true,
        "-" => false,
        _ => return None,
    };
    let (hours, rest) = fixed_digits(text.get(1..)?, 2)?;
    let (minutes, rest) = fixed_digits(rest.strip_prefix(':')?, 2)?;
    if !rest.is_empty() || minutes > 59 || hours > 14 || (hours == 14 && minutes > 0) {
        return None;
    }
    Some(if positive {
        hours * 3600
    } else {
        -(hours * 3600 + 2 * minutes * 60)
    })
}

/// The whitespace of XML 1.0.
pub const XML_WHITESPACE: [char; 4] = [' ', '\t', '\r', '\n'];

/// The integer a stored text starts with, after the whitespace `skip` accepts and an optional
/// sign; text without digits, or a number beyond the 32-bit range, is zero.
#[must_use]
pub fn integer_prefix_skipping(text: &str, skip: fn(char) -> bool) -> i64 {
    let rest = text.trim_start_matches(skip);
    let (negative, unsigned) = match rest.strip_prefix('-') {
        Some(after) => (true, after),
        None => (false, rest.strip_prefix('+').unwrap_or(rest)),
    };
    let digits_end = unsigned.bytes().take_while(u8::is_ascii_digit).count();
    let magnitude = unsigned
        .get(..digits_end)
        .and_then(|digits| digits.parse::<i64>().ok())
        .unwrap_or(0);
    let value = if negative { -magnitude } else { magnitude };
    if i32::try_from(value).is_ok() {
        value
    } else {
        0
    }
}

fn is_xml_whitespace(character: char) -> bool {
    XML_WHITESPACE.contains(&character)
}

/// The integer of an attribute such as a row number or a shared formula group, which skips
/// only XML whitespace.
#[must_use]
pub fn integer_prefix(text: &str) -> i64 {
    integer_prefix_skipping(text, is_xml_whitespace)
}

/// A finite non-zero number rounded to 15 significant digits, as `LibreOffice` shows it: the
/// digits without trailing zeros and the power of ten of the first one.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FifteenDigits {
    /// Whether the number is negative.
    pub negative: bool,
    /// The significant digits, at least one.
    pub digits: String,
    /// The exponent of the first digit: 3 for `1234.5`, -2 for `0.0123`.
    pub exponent: i32,
}

/// Rounds `number` to 15 significant digits; `None` for zero, infinities and NaN.
#[must_use]
pub fn fifteen_digits(number: f64) -> Option<FifteenDigits> {
    if number == 0.0 || !number.is_finite() {
        return None;
    }
    // `LibreOffice` rounds the shortest decimal that reads back as the number, not the exact
    // binary value: half rounds up at the sixteenth digit.
    let shortest = format!("{number:e}");
    let (mantissa, exponent) = shortest.split_once('e')?;
    let (negative, mantissa) = mantissa
        .strip_prefix('-')
        .map_or((false, mantissa), |rest| (true, rest));
    let mut digits: Vec<u8> = mantissa.bytes().filter(u8::is_ascii_digit).collect();
    let mut exponent: i32 = exponent.parse().ok()?;
    let (exact_digits, exact_exponent) = (digits.clone(), exponent);
    if digits.len() > 15 {
        let round_up = digits[15] >= b'5';
        digits.truncate(15);
        if round_up {
            let mut place = digits.len();
            loop {
                if place == 0 {
                    digits.insert(0, b'1');
                    digits.truncate(15);
                    exponent += 1;
                    break;
                }
                place -= 1;
                if digits[place] == b'9' {
                    digits[place] = b'0';
                } else {
                    digits[place] += 1;
                    break;
                }
            }
        }
    }
    // Rounded to 15 digits, the largest numbers no longer fit a double; they keep the digits
    // that tell them apart.
    if exponent == f64::MAX_10_EXP && digits.len() > 1 {
        let rounded = format!(
            "{}.{}e{exponent}",
            digits[0] as char,
            String::from_utf8_lossy(&digits[1..])
        );
        if rounded.parse::<f64>().is_ok_and(f64::is_infinite) {
            digits = exact_digits;
            exponent = exact_exponent;
        }
    }
    while digits.len() > 1 && digits.last() == Some(&b'0') {
        digits.pop();
    }
    Some(FifteenDigits {
        negative,
        digits: String::from_utf8(digits).ok()?,
        exponent,
    })
}

impl FifteenDigits {
    /// The number in full, without an exponent: `0.00015`, `1234.5`, `1000000`. A number whose
    /// first digit is the quadrillions keeps all the digits of its whole part, which is
    /// `number` rounded to an integer.
    #[must_use]
    pub fn plain(&self, number: f64) -> String {
        if self.exponent == 15 {
            return format!("{number:.0}");
        }
        let sign = if self.negative { "-" } else { "" };
        let digits = self.digits.as_str();
        let body = match usize::try_from(self.exponent + 1) {
            Ok(whole) if whole >= digits.len() => {
                format!("{digits}{}", "0".repeat(whole - digits.len()))
            }
            Ok(0) => format!("0.{digits}"),
            Ok(whole) => format!("{}.{}", &digits[..whole], &digits[whole..]),
            Err(_) => format!(
                "0.{}{digits}",
                "0".repeat(usize::try_from(-self.exponent - 1).unwrap_or(0))
            ),
        };
        format!("{sign}{body}")
    }

    /// The number as a mantissa and an exponent: `1.5E+016`. The exponent has at least three
    /// digits when it is positive and `negative_width` when it is negative.
    #[must_use]
    pub fn scientific(&self, negative_width: usize) -> String {
        let sign = if self.negative { "-" } else { "" };
        let (first, rest) = self.digits.split_at(1);
        let point = if rest.is_empty() { "" } else { "." };
        let (exponent_sign, width) = if self.exponent < 0 {
            ('-', negative_width)
        } else {
            ('+', 3)
        };
        format!(
            "{sign}{first}{point}{rest}E{exponent_sign}{:0width$}",
            self.exponent.abs()
        )
    }
}

/// Whether `formula` calls one of `functions`: a name, in any case, followed by an opening
/// parenthesis that spaces may separate from it. Names inside text and inside quoted sheet names
/// are not calls.
#[must_use]
pub fn calls_any(formula: &str, functions: &[&str]) -> bool {
    let bytes = formula.as_bytes();
    let is_name = |byte: &u8| byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'.');
    let mut at = 0;
    while let Some(&byte) = bytes.get(at) {
        match byte {
            b'"' | b'\'' => {
                // Text, or a quoted name: it ends at the first quote that is not doubled.
                at += 1;
                while let Some(&inner) = bytes.get(at) {
                    at += 1;
                    if inner == byte {
                        if bytes.get(at) == Some(&byte) {
                            at += 1;
                        } else {
                            break;
                        }
                    }
                }
            }
            _ if is_name(&byte) => {
                let length = bytes
                    .get(at..)
                    .map_or(0, |tail| tail.iter().take_while(|b| is_name(b)).count());
                let name = bytes.get(at..at + length).unwrap_or_default();
                let after = bytes.get(at + length..).map_or(&[][..], |tail| {
                    let spaces = tail.iter().take_while(|b| **b == b' ').count();
                    tail.get(spaces..).unwrap_or_default()
                });
                if after.first() == Some(&b'(')
                    && functions
                        .iter()
                        .any(|function| function.as_bytes().eq_ignore_ascii_case(name))
                {
                    return true;
                }
                at += length;
            }
            _ => at += 1,
        }
    }
    false
}

/// How a format names the sheet that replaces one with a name that cannot be used.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SheetNaming {
    /// XLSX: an empty name is `Sheet`, and the number of the replacement counts the sheet that the
    /// office starts with.
    Xlsx,
    /// ODS: an empty name is replaced like one that cannot be used.
    Ods,
}

/// Whether a name is one that a sheet can have: none of `[ ] * ? : / \`, and no apostrophe at
/// either end.
fn usable_sheet_name(name: &str) -> bool {
    !name.contains(['[', ']', '*', '?', ':', '/', '\\'])
        && !name.starts_with('\'')
        && !name.ends_with('\'')
}

/// The name that the next sheet of a workbook gets when its file names it `name` and the sheets
/// `existing` are already there, as `LibreOffice` names it.
///
/// A name that cannot be used becomes `Sheet` and a number: the count of the sheets there are
/// plus one (in XLSX at least two), up to the first that is free. An empty name is `Sheet` in XLSX
/// and a name that cannot be used in ODS. A name that is taken, in any case, gets `_2`, `_3` and
/// so on after it, up to the first that is free.
#[must_use]
pub fn sheet_name(existing: &[&str], name: &str, naming: SheetNaming) -> String {
    let taken = |candidate: &str| {
        let lower = candidate.to_lowercase();
        existing.iter().any(|other| other.to_lowercase() == lower)
    };
    let replaced = !usable_sheet_name(name) || (name.is_empty() && naming == SheetNaming::Ods);
    let name = if replaced {
        let count = existing.len();
        let mut number = match naming {
            SheetNaming::Xlsx => count.max(1) + 1,
            SheetNaming::Ods => count + 1,
        };
        while taken(&format!("Sheet{number}")) {
            number += 1;
        }
        format!("Sheet{number}")
    } else if name.is_empty() {
        "Sheet".to_owned()
    } else {
        name.to_owned()
    };
    let mut given = name.clone();
    let mut number = 2;
    while taken(&given) {
        given = format!("{name}_{number}");
        number += 1;
    }
    given
}

/// Whether `byte` stays as it is in the path of an address: the characters that the office does
/// not escape (`%` is kept so that an escape that is there stays, and `#` is the start of a
/// fragment).
fn address_byte_stays(byte: u8, query: bool) -> bool {
    byte.is_ascii_alphanumeric()
        || b"-._~!$&'()*+,;=:@/%#".contains(&byte)
        || (query && byte == b'?')
}

/// `path` with its `.` and `..` segments removed, which the office does for the address of a
/// document.
fn without_dot_segments(path: &str) -> String {
    let absolute = path.starts_with('/');
    let mut kept: Vec<&str> = Vec::new();
    for segment in path.split('/') {
        match segment {
            "." => {}
            ".." if kept.last().is_some_and(|last| *last != "..") => {
                kept.pop();
            }
            ".." if absolute => {}
            other => kept.push(other),
        }
    }
    let joined = kept.join("/");
    // A path that ended in a segment of dots ends in a slash.
    let ends_in_dots = path.ends_with("/.") || path.ends_with("/..");
    if ends_in_dots && !joined.ends_with('/') {
        format!("{joined}/")
    } else {
        joined
    }
}

fn escape_address(text: &str, query: bool) -> String {
    use std::fmt::Write as _;
    let mut out = String::with_capacity(text.len());
    for byte in text.bytes() {
        if address_byte_stays(byte, query) {
            out.push(char::from(byte));
        } else {
            let _ = write!(out, "%{byte:02X}");
        }
    }
    out
}

/// The address by which `LibreOffice` names the document that a link of an XLSX package targets
/// (`ExternalDocLinks`, observed in `external_name_observations.tsv`): a path of Windows is a
/// `file` address (`C:\x\a.xlsx` is `file:///C:/x/a.xlsx`, `\\host\share\a.xlsx` is
/// `file://host/share/a.xlsx`), an absolute path is a `file` address, the scheme is in lower
/// case, the characters that an address does not hold as they are (a space, `[`, `]`, a character
/// that is not ASCII, and `?` in a `file` address) are escaped and the segments `.` and `..` are
/// removed. A path relative to the workbook stays relative, because the place of the workbook is
/// not known to a reader of a stream; the office names it by its address in the folder of the
/// workbook.
#[must_use]
pub fn external_document_name(target: &str) -> String {
    let slashed = |text: &str| text.replace('\\', "/");
    let bytes = target.as_bytes();
    // `C:\x` and `C:/x`.
    if bytes.len() >= 3
        && bytes[0].is_ascii_alphabetic()
        && bytes[1] == b':'
        && matches!(bytes[2], b'\\' | b'/')
    {
        let path = without_dot_segments(&slashed(&target[2..]));
        return format!("file:///{}:{}", &target[..1], escape_address(&path, false));
    }
    if let Some(unc) = target.strip_prefix("\\\\") {
        let (host, path) = slashed(unc)
            .split_once('/')
            .map_or((slashed(unc), String::new()), |(host, path)| {
                (host.to_owned(), format!("/{path}"))
            });
        return format!(
            "file://{host}{}",
            escape_address(&without_dot_segments(&path), false)
        );
    }
    let scheme_end = target.find(':').filter(|at| {
        *at > 1
            && target[..*at].starts_with(|first: char| first.is_ascii_alphabetic())
            && target[..*at]
                .chars()
                .all(|c| c.is_ascii_alphanumeric() || matches!(c, '+' | '-' | '.'))
    });
    if let Some(at) = scheme_end {
        let scheme = target[..at].to_ascii_lowercase();
        let rest = &target[at + 1..];
        let file = scheme == "file";
        let (authority, path) = match rest.strip_prefix("//") {
            Some(after) => after
                .find('/')
                .map_or((after, ""), |slash| (&after[..slash], &after[slash..])),
            None => ("", rest),
        };
        if file || !authority.is_empty() || rest.starts_with("//") {
            let path = without_dot_segments(&slashed(path));
            let path = if path.starts_with('/') || path.is_empty() {
                path
            } else {
                format!("/{path}")
            };
            return format!("{scheme}://{authority}{}", escape_address(&path, !file));
        }
        return format!("{scheme}:{}", escape_address(rest, true));
    }
    if target.starts_with('/') {
        return format!(
            "file://{}",
            escape_address(&without_dot_segments(target), false)
        );
    }
    escape_address(&without_dot_segments(&slashed(target)), false)
}

/// The address by which the office names the document that `name` (as [`external_document_name`]
/// gives it) stands for, when the workbook is in `folder`, which is an address such as
/// `file:///home/someone/books`: a path relative to the workbook is looked for in the folder.
#[must_use]
pub fn external_document_in(name: &str, folder: &str) -> String {
    let has_scheme = name.find(':').is_some_and(|at| {
        at > 1
            && name[..at]
                .bytes()
                .all(|b| b.is_ascii_alphanumeric() || b"+-.".contains(&b))
    });
    // The name that the office gives a document by its number is not an address.
    if has_scheme || name.starts_with('/') || name.bytes().all(|byte| byte.is_ascii_digit()) {
        return name.to_owned();
    }
    external_document_name(&format!("{}/{name}", folder.trim_end_matches('/')))
}

#[cfg(test)]
mod tests {
    #[test]
    fn relative_documents_are_looked_for_in_the_folder() {
        let folder = "file:///home/someone/.cache/work/p2";
        for (name, found) in [
            (
                "other.xlsx",
                "file:///home/someone/.cache/work/p2/other.xlsx",
            ),
            (
                "sub/other.xlsx",
                "file:///home/someone/.cache/work/p2/sub/other.xlsx",
            ),
            (
                "../other.xlsx",
                "file:///home/someone/.cache/work/other.xlsx",
            ),
            (
                "my%20book.xlsx",
                "file:///home/someone/.cache/work/p2/my%20book.xlsx",
            ),
            ("file:///tmp/a.xlsx", "file:///tmp/a.xlsx"),
            ("1", "1"),
        ] {
            assert_eq!(external_document_in(name, folder), found, "{name}");
        }
    }

    #[test]
    fn dates_before_year_one_follow_the_observations() {
        let directory = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");
        let mut checked = 0;
        // XLSX: the date class of the office; 0 is a date that the office refuses.
        for file in [
            "xlsx_dates_before_year_one.tsv",
            "xlsx_jan1_years_before_one.tsv",
        ] {
            let text = std::fs::read_to_string(format!("{directory}/{file}")).expect("data");
            for line in text.lines() {
                let (date, serial) = line.split_once('\t').expect("a date and a serial");
                let serial: f64 = serial.parse().expect("a number");
                let found = iso_date(date, DateSystem::Date1900, DateRules::XLSX).unwrap_or(0.0);
                assert_eq!(found, serial, "{file} {date}");
                checked += 1;
            }
        }
        // ODS: the astronomical calendar, a year before 1 counted without a year 0.
        let text = std::fs::read_to_string(format!("{directory}/ods_dates_before_year_one.tsv"))
            .expect("data");
        for line in text.lines() {
            let (date, serial) = line.split_once('\t').expect("a date and a serial");
            let serial: f64 = serial.parse().expect("a number");
            let found = iso_date(date, DateSystem::Date1900, DateRules::ODS).unwrap_or(0.0);
            assert_eq!(found, serial, "ods {date}");
            checked += 1;
        }
        assert!(checked > 1_800, "{checked}");
    }

    #[test]
    fn document_names_follow_the_office() {
        // From `external_name_observations.tsv`: the target in the package and the name the office gives.
        for (target, name) in [
            ("file:///tmp/other.xlsx", "file:///tmp/other.xlsx"),
            ("/tmp/other.xlsx", "file:///tmp/other.xlsx"),
            (
                "https://example.com/book.xlsx",
                "https://example.com/book.xlsx",
            ),
            ("file:///tmp/my%20book.xlsx", "file:///tmp/my%20book.xlsx"),
            ("C:\\x\\a.xlsx", "file:///C:/x/a.xlsx"),
            ("C:/x/a.xlsx", "file:///C:/x/a.xlsx"),
            ("c:\\x\\a.xlsx", "file:///c:/x/a.xlsx"),
            ("C:\\my dir\\a.xlsx", "file:///C:/my%20dir/a.xlsx"),
            ("file:///C:/x/a.xlsx", "file:///C:/x/a.xlsx"),
            ("\\\\server\\share\\a.xlsx", "file://server/share/a.xlsx"),
            (
                "file:///tmp/other.xlsx#Sheet1",
                "file:///tmp/other.xlsx#Sheet1",
            ),
            ("file:///tmp/a b.xlsx", "file:///tmp/a%20b.xlsx"),
            ("file:///tmp/ä b.xlsx", "file:///tmp/%C3%A4%20b.xlsx"),
            ("file:///tmp/a#b.xlsx", "file:///tmp/a#b.xlsx"),
            ("file:///tmp/a%41.xlsx", "file:///tmp/a%41.xlsx"),
            ("file:///tmp/a.xlsx?x=1", "file:///tmp/a.xlsx%3Fx=1"),
            ("http://x/a b.xlsx", "http://x/a%20b.xlsx"),
            ("FILE:///tmp/a.xlsx", "file:///tmp/a.xlsx"),
            ("file:/tmp/a.xlsx", "file:///tmp/a.xlsx"),
            ("file:///tmp/a[1].xlsx", "file:///tmp/a%5B1%5D.xlsx"),
            ("file:///tmp/a'b.xlsx", "file:///tmp/a'b.xlsx"),
            ("file:///tmp/a+b.xlsx", "file:///tmp/a+b.xlsx"),
            ("file:///tmp/a&b.xlsx", "file:///tmp/a&b.xlsx"),
            ("file:///tmp/x/../a.xlsx", "file:///tmp/a.xlsx"),
            ("file:///tmp/./a.xlsx", "file:///tmp/a.xlsx"),
            ("other.xlsx", "other.xlsx"),
            ("./other.xlsx", "other.xlsx"),
            ("sub/other.xlsx", "sub/other.xlsx"),
            ("sub\\other.xlsx", "sub/other.xlsx"),
            ("my book.xlsx", "my%20book.xlsx"),
            ("é.xlsx", "%C3%A9.xlsx"),
        ] {
            assert_eq!(external_document_name(target), name, "{target}");
        }
    }

    use super::*;

    #[test]
    fn dates_become_serial_numbers() {
        let serial = |text| iso_date(text, DateSystem::Date1900, DateRules::XLSX).map(f64::to_bits);
        for (text, expected) in [
            ("2020-01-02", "43832.0"),
            ("2020-01-02T10:30:00", "43832.4375"),
            ("2020-01-02T10:30:00.5", "43832.4375"),
            ("2020-01-02T10:30:00Z", "43832.4375"),
            ("2020-01-02T10:30:00.999", "43832.4375"),
            ("2020-01-02T23:59:59.999", "43832.99998842593"),
            ("2020-01-02T10:30:00+01:00", "43832.395833333336"),
            ("2020-01-02T10:30:00-05:00", "43832.645833333336"),
            ("2020-01-02T00:00:00+01:00", "43831.958333333336"),
            ("2020-01-02+01:00", "43831.958333333336"),
            ("2020-01-02Z", "43832.0"),
            ("2020-01-02z", "43832.0"),
            ("2020-01-02t10:30:00", "43832.4375"),
            ("  2020-01-02", "43832.0"),
            ("2020-01-02 ", "43832.0"),
            ("12020-01-02", "3696257.0"),
            ("2020-01-02T24:00:00", "43833.0"),
            ("1900-01-01", "2.0"),
            ("1900-03-01", "61.0"),
            ("1899-12-31", "1.0"),
            ("0001-01-01", "-693593.0"),
            ("9999-12-31", "2958465.0"),
        ] {
            let expected: f64 = expected.parse().unwrap_or(f64::NAN);
            assert_eq!(serial(text), Some(expected.to_bits()), "{text:?}");
        }
    }

    #[test]
    fn non_iso_text_has_no_serial() {
        for text in [
            "10:30:00",
            "2020-1-2",
            "20200102",
            "abc",
            "2020-02-30",
            "2020-01-02T10:30",
            "+2020-01-02",
            "2020-01-02T10:60:00",
            "2020-01-02T10:30:60",
            "2019-02-29",
            "1900-02-29",
            "2020-13-01",
            "2020-00-10",
            " ",
            "",
        ] {
            assert_eq!(
                iso_date(text, DateSystem::Date1900, DateRules::XLSX),
                None,
                "{text:?}"
            );
        }
    }

    #[test]
    fn ods_dates_fractions_no_year_zero() {
        let serial = |text| iso_date(text, DateSystem::Date1900, DateRules::ODS);
        assert_eq!(
            serial("2020-01-02T12:00:00.5"),
            Some(43_832.500_005_787_035)
        );
        assert_eq!(serial("0001-01-01"), Some(-693_593.0));
        assert_eq!(serial("-0001-01-01"), Some(-693_959.0));
        assert_eq!(serial("-0002-01-01"), Some(-694_324.0));
        let literal = |text| iso_date(text, DateSystem::Date1900, DateRules::XLSX);
        assert_eq!(literal("-0001-01-01"), Some(-694_324.0));
    }

    #[test]
    fn system_1904_epoch() {
        let serial = |text| iso_date(text, DateSystem::Date1904, DateRules::XLSX);
        assert_eq!(serial("1904-01-01"), Some(0.0));
        assert_eq!(serial("2020-01-02"), Some(42_370.0));
        assert_eq!(serial("1900-01-01"), Some(-1_460.0));
    }

    #[test]
    fn fifteen_digits_drop_trailing_zeros() {
        let digits = |negative: bool, digits: &str, exponent| {
            Some(FifteenDigits {
                negative,
                digits: digits.to_owned(),
                exponent,
            })
        };
        assert_eq!(fifteen_digits(0.1 + 0.2), digits(false, "3", -1));
        assert_eq!(fifteen_digits(-1234.5), digits(true, "12345", 3));
        assert_eq!(
            fifteen_digits(3_395.843_825_702_095),
            digits(false, "33958438257021", 3)
        );
        assert_eq!(
            fifteen_digits(9.999_999_999_999_999_5),
            digits(false, "1", 1)
        );
        assert_eq!(fifteen_digits(0.0), None);
        assert_eq!(fifteen_digits(f64::NAN), None);
    }
}

#[cfg(test)]
mod sheet_name_tests {
    use super::{SheetNaming, sheet_name};

    fn given(names: &[&str], naming: SheetNaming) -> Vec<String> {
        let mut all: Vec<String> = Vec::new();
        for name in names {
            let known: Vec<&str> = all.iter().map(String::as_str).collect();
            let next = sheet_name(&known, name, naming);
            all.push(next);
        }
        all
    }

    #[test]
    fn names_follow_observations() {
        use SheetNaming::{Ods, Xlsx};
        // `sheet_names_observations.tsv`, as the oracle gave them.
        assert_eq!(given(&["A", "A"], Xlsx), ["A", "A_2"]);
        assert_eq!(given(&["a", "A"], Xlsx), ["a", "A_2"]);
        assert_eq!(given(&["a/b"], Xlsx), ["Sheet2"]);
        assert_eq!(given(&["'x"], Xlsx), ["Sheet2"]);
        assert_eq!(given(&["x'", "S1"], Xlsx), ["Sheet2", "S1"]);
        assert_eq!(given(&["S1", "a/b"], Xlsx), ["S1", "Sheet2"]);
        assert_eq!(given(&["a/b", "a/b"], Xlsx), ["Sheet2", "Sheet3"]);
        assert_eq!(
            given(&["S1", "a/b", "c:d"], Xlsx),
            ["S1", "Sheet2", "Sheet3"]
        );
        assert_eq!(given(&["", "S2", ""], Xlsx), ["Sheet", "S2", "Sheet_2"]);
        assert_eq!(given(&["Sheet2", "a/b"], Xlsx), ["Sheet2", "Sheet3"]);
        assert_eq!(
            given(&["A", "A", "A_2", "a"], Xlsx),
            ["A", "A_2", "A_2_2", "a_3"]
        );
        assert_eq!(given(&["History", "x"], Xlsx), ["History", "x"]);
        assert_eq!(given(&["a/b"], Ods), ["Sheet1"]);
        assert_eq!(given(&["a/b", "a/b"], Ods), ["Sheet1", "Sheet2"]);
        assert_eq!(given(&["", "S2", ""], Ods), ["Sheet1", "S2", "Sheet3"]);
        assert_eq!(given(&["x'", "S1"], Ods), ["Sheet1", "S1"]);
        assert_eq!(given(&["Sheet2", "a/b"], Ods), ["Sheet2", "Sheet3"]);
        assert_eq!(
            given(&["A", "A", "A_2", "a"], Ods),
            ["A", "A_2", "A_2_2", "a_3"]
        );
    }
}
