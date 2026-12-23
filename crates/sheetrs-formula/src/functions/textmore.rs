//! The text functions of the catalog that split, convert and encode a text.

use std::fmt::Write as _;

use fancy_regex::Regex;
use sheetrs_core::{ErrorKind, Value};

use super::{Args, Operand, Run, count_arg, error, invalid, overflows, string, text};
use crate::eval::grid_of;

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these text functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "NUMBERVALUE" => (1, 3, number_value),
        "TEXTBEFORE" => (1, 6, |a| split_text(a, true)),
        "TEXTAFTER" => (1, 6, |a| split_text(a, false)),
        "ENCODEURL" => (1, 1, encode_url),
        "BAHTTEXT" => (1, 1, baht_text),
        "REGEX" => (2, 4, regex),
        "WEBSERVICE" => (1, 1, web_service),
        _ => return None,
    })
}

/// The text of the optional argument `at`, or `None` when the call has no such argument.
fn optional_text(args: &mut Args<'_, '_>, at: usize) -> Result<Option<String>, ErrorKind> {
    if at < args.len() {
        text(args, at).map(Some)
    } else {
        Ok(None)
    }
}

fn number_value(args: &mut Args<'_, '_>) -> Operand {
    let read = |args: &mut Args<'_, '_>| {
        let source = match args.scalar(0) {
            Value::Number(n) => return Ok(n),
            Value::Bool(flag) => return Ok(f64::from(u8::from(flag))),
            Value::Error(kind) => return Err(kind),
            other => crate::eval::text_of(&other),
        };
        let decimal = optional_text(args, 1)?;
        let group = optional_text(args, 2)?;
        let decimal = match decimal {
            None => None,
            Some(separator) => {
                let mut chars = separator.chars();
                match (chars.next(), chars.next()) {
                    (Some(c), None) => Some(c),
                    _ => return Err(ErrorKind::Other(super::INVALID_ARGUMENT.into())),
                }
            }
        };
        let group = group.unwrap_or_default();
        if decimal.is_some_and(|c| group.contains(c)) {
            return Err(ErrorKind::Other(super::INVALID_ARGUMENT.into()));
        }
        parse_number(&source, decimal, &group).ok_or(ErrorKind::Value)
    };
    match read(args) {
        Ok(value) => super::finite(value),
        Err(kind) => error(kind),
    }
}

/// The number that `source` writes with the separators given; spaces and group separators are
/// dropped wherever they are, and each trailing `%` divides by 100.
fn parse_number(source: &str, decimal: Option<char>, group: &str) -> Option<f64> {
    let kept: String = source
        .chars()
        .filter(|c| !c.is_whitespace() && !group.contains(*c))
        .collect();
    let digits = kept.trim_end_matches('%');
    let percents = kept.len() - digits.len();
    if kept.is_empty() {
        return None;
    }
    let value = if digits.is_empty() {
        0.0
    } else {
        let plain: String = digits
            .chars()
            .map(|c| if Some(c) == decimal { '.' } else { c })
            .collect();
        // Only the forms `[sign]digits[.digits][e[sign]digits]` are numbers; the decimal
        // separator is taken out of the other characters before the check.
        let mut chars = plain.chars().peekable();
        if matches!(chars.peek(), Some('+' | '-')) {
            chars.next();
        }
        let rest: String = chars.collect();
        let (mantissa, exponent) = match rest.find(['e', 'E']) {
            Some(at) => (&rest[..at], Some(&rest[at + 1..])),
            None => (&rest[..], None),
        };
        let digits_only = |part: &str| !part.is_empty() && part.chars().all(|c| c.is_ascii_digit());
        let (whole, fraction) = mantissa.split_once('.').unwrap_or((mantissa, ""));
        let mantissa_ok = (digits_only(whole) || whole.is_empty())
            && (digits_only(fraction) || fraction.is_empty())
            && !(whole.is_empty() && fraction.is_empty());
        let exponent_ok = exponent.is_none_or(|e| {
            let e = e.strip_prefix(['+', '-']).unwrap_or(e);
            digits_only(e)
        });
        if !mantissa_ok || !exponent_ok || (digits.contains('.') && decimal != Some('.')) {
            return None;
        }
        plain.parse::<f64>().ok()?
    };
    Some((0..percents).fold(value, |v, _| v / 100.0))
}

/// The delimiters of `TEXTBEFORE` and `TEXTAFTER`, as texts.
fn delimiters(args: &mut Args<'_, '_>) -> Result<Vec<Vec<char>>, ErrorKind> {
    if args.len() < 2 || args.missing[1] {
        return Ok(vec![Vec::new()]);
    }
    let operand = args.operand(1);
    let values = match grid_of(args.site, &operand) {
        Some(grid) => grid.values,
        None => vec![args.site.scalar(operand)],
    };
    values
        .iter()
        .map(|value| match value {
            Value::Error(kind) => Err(kind.clone()),
            other => Ok(crate::eval::text_of(other).chars().collect()),
        })
        .collect()
}

/// Where the delimiters are in `source`, from the start and without overlapping.
fn delimiter_matches(
    source: &[char],
    found: &[Vec<char>],
    insensitive: bool,
) -> Vec<(usize, usize)> {
    let fold = |c: char| {
        if insensitive {
            c.to_lowercase().next().unwrap_or(c)
        } else {
            c
        }
    };
    let mut matches = Vec::new();
    let mut at = 0;
    while at < source.len() {
        let hit = found.iter().find(|delimiter| {
            at + delimiter.len() <= source.len()
                && delimiter
                    .iter()
                    .zip(&source[at..])
                    .all(|(d, s)| fold(*d) == fold(*s))
        });
        match hit {
            Some(delimiter) => {
                matches.push((at, delimiter.len()));
                at += delimiter.len();
            }
            None => at += 1,
        }
    }
    matches
}

fn split_text(args: &mut Args<'_, '_>, before: bool) -> Operand {
    let prepared = |args: &mut Args<'_, '_>| {
        let source = text(args, 0)?;
        let found = delimiters(args)?;
        let instance = count_arg_or(args, 2, 1.0)?.trunc();
        let mode = count_arg_or(args, 3, 0.0)?;
        let end = count_arg_or(args, 4, 0.0)?;
        Ok::<_, ErrorKind>((source, found, instance, mode != 0.0, end != 0.0))
    };
    let (source, found, instance, insensitive, match_end) = match prepared(args) {
        Ok(parts) => parts,
        Err(kind) => return error(kind),
    };
    if args.len() > 5
        && !args.missing[5]
        && let Operand::Scalar(Value::Error(kind)) = args.operand(5)
    {
        return error(kind);
    }
    let not_found = |args: &mut Args<'_, '_>| {
        if args.len() > 5 && !args.missing[5] {
            args.operand(5)
        } else {
            error(ErrorKind::Na)
        }
    };
    if instance == 0.0 || found.iter().any(Vec::is_empty) {
        return error(ErrorKind::Na);
    }
    let chars: Vec<char> = source.chars().collect();
    let matches = delimiter_matches(&chars, &found, insensitive);
    let count = matches.len();
    let wanted = crate::numbers::whole(instance.abs())
        .and_then(|n| usize::try_from(n).ok())
        .unwrap_or(usize::MAX);
    let picked = if wanted <= count {
        let index = if instance > 0.0 {
            wanted - 1
        } else {
            count - wanted
        };
        Some(matches[index])
    } else if match_end && wanted == count + 1 {
        Some(if instance > 0.0 {
            (chars.len(), 0)
        } else {
            (0, 0)
        })
    } else {
        None
    };
    match picked {
        Some((start, length)) => {
            let part = if before {
                &chars[..start]
            } else {
                &chars[start + length..]
            };
            string(part.iter().collect())
        }
        None => not_found(args),
    }
}

/// An optional number, with `default` for one that is absent or left out.
fn count_arg_or(args: &mut Args<'_, '_>, at: usize, default: f64) -> Result<f64, ErrorKind> {
    if at < args.len() && args.missing[at] {
        Ok(default)
    } else {
        count_arg(args, at, default)
    }
}

fn encode_url(args: &mut Args<'_, '_>) -> Operand {
    match text(args, 0) {
        Ok(source) if source.is_empty() => error(ErrorKind::Value),
        Ok(source) => {
            let mut out = String::with_capacity(source.len());
            for byte in source.bytes() {
                if byte.is_ascii_alphanumeric() || byte == b'-' || byte == b'_' {
                    out.push(char::from(byte));
                } else {
                    let _ = write!(out, "%{byte:02X}");
                }
            }
            string(out)
        }
        Err(kind) => error(kind),
    }
}

const THAI_DIGITS: [&str; 10] = [
    "ศูนย์",
    "หนึ่ง",
    "สอง",
    "สาม",
    "สี่",
    "ห้า",
    "หก",
    "เจ็ด",
    "แปด",
    "เก้า",
];
const THAI_PLACES: [&str; 6] = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];

/// The words of a whole number of less than a million.
fn thai_group(n: u32) -> String {
    let digits: Vec<usize> = (0..6)
        .rev()
        .map(|place| usize::try_from(n / 10_u32.pow(place) % 10).unwrap_or(0))
        .collect();
    let mut out = String::new();
    for (index, &digit) in digits.iter().enumerate() {
        let place = 5 - index;
        if digit == 0 {
            continue;
        }
        match place {
            1 if digit == 1 => out.push_str("สิบ"),
            1 if digit == 2 => out.push_str("ยี่สิบ"),
            0 if digit == 1 && digits[4] != 0 => out.push_str("เอ็ด"),
            _ => {
                out.push_str(THAI_DIGITS[digit]);
                out.push_str(THAI_PLACES[place]);
            }
        }
    }
    out
}

/// The words of a whole number, in groups of a million.
fn thai_words(n: u128) -> String {
    if n < 1_000_000 {
        thai_group(u32::try_from(n).unwrap_or(0))
    } else {
        let rest = u32::try_from(n % 1_000_000).unwrap_or(0);
        let mut out = thai_words(n / 1_000_000);
        out.push_str("ล้าน");
        if rest > 0 {
            out.push_str(&thai_group(rest));
        }
        out
    }
}

fn baht_text(args: &mut Args<'_, '_>) -> Operand {
    let value = match args.number(0) {
        Ok(value) => value,
        Err(kind) => return error(kind),
    };
    let satang_total = (value.abs() * 100.0).round();
    if !(0.0..1e30).contains(&satang_total) {
        return invalid();
    }
    let total = crate::numbers::whole(satang_total)
        .and_then(|n| u128::try_from(n).ok())
        .unwrap_or(0);
    let (baht, satang) = (total / 100, u32::try_from(total % 100).unwrap_or(0));
    let mut out = String::new();
    if value < 0.0 && total > 0 {
        out.push_str("ลบ");
    }
    if baht > 0 || satang == 0 {
        out.push_str(&if baht == 0 {
            THAI_DIGITS[0].to_owned()
        } else {
            thai_words(baht)
        });
        out.push_str("บาท");
    }
    if satang == 0 {
        out.push_str("ถ้วน");
    } else {
        out.push_str(&thai_group(satang));
        out.push_str("สตางค์");
    }
    string(out)
}

/// The replacement of a match: `$0` to `$9` are the groups and `\` quotes the next character.
fn expand(template: &str, captures: &fancy_regex::Captures<'_, str>) -> Option<String> {
    let mut out = String::new();
    let mut chars = template.chars();
    while let Some(c) = chars.next() {
        // A text that is already too long is an error, whatever the rest of the template adds.
        if overflows(&out) {
            break;
        }
        match c {
            '$' => {
                let digit = chars.next()?.to_digit(10)?;
                let group = usize::try_from(digit).ok()?;
                out.push_str(captures.get(group).map_or("", |m| m.as_str()));
            }
            '\\' => out.push(chars.next()?),
            other => out.push(other),
        }
    }
    Some(out)
}

fn regex(args: &mut Args<'_, '_>) -> Operand {
    let prepared = |args: &mut Args<'_, '_>| {
        let source = text(args, 0)?;
        let pattern = text(args, 1)?;
        let replacement = if args.len() > 2 && !args.missing[2] {
            Some(text(args, 2)?)
        } else {
            None
        };
        let flags = if args.len() > 3 && !args.missing[3] {
            Some(args.scalar(3))
        } else {
            None
        };
        Ok::<_, ErrorKind>((source, pattern, replacement, flags))
    };
    let (source, pattern, replacement, flags) = match prepared(args) {
        Ok(parts) => parts,
        Err(kind) => return error(kind),
    };
    let Ok(expression) = Regex::new(&crate::matcher::engine_pattern(&pattern)) else {
        return invalid();
    };
    let (all, occurrence) = match flags {
        None => (false, 1.0),
        Some(Value::Text(flag)) if &*flag == "g" => (true, 1.0),
        Some(Value::Text(_) | Value::Error(_)) => return invalid(),
        Some(other) => match crate::eval::number_of(&other) {
            Ok(n) if n >= 0.0 => (false, n.trunc()),
            _ => return invalid(),
        },
    };
    let Some(template) = replacement else {
        let wanted = crate::numbers::whole(occurrence)
            .and_then(|n| usize::try_from(n).ok())
            .unwrap_or(0);
        // A search that takes too long is an error, not an absent match.
        for (number, found) in expression.find_iter(&source).enumerate() {
            let Ok(found) = found else {
                return invalid();
            };
            if number + 1 == wanted {
                return string(found.as_str().to_owned());
            }
        }
        return error(ErrorKind::Na);
    };
    let wanted = crate::numbers::whole(occurrence)
        .and_then(|n| usize::try_from(n).ok())
        .unwrap_or(0);
    let mut out = String::new();
    let mut last = 0;
    let mut position = 0;
    let mut index = 0;
    while position <= source.len() && !overflows(&out) {
        let captures = match expression.captures_from_pos(source.as_str(), position) {
            Ok(Some(captures)) => captures,
            Ok(None) => break,
            Err(_) => return invalid(),
        };
        let Some(whole) = captures.get(0) else {
            break;
        };
        index += 1;
        // After an empty match the search moves on by a character, so that it ends.
        position = if whole.start() == whole.end() {
            source[whole.end()..]
                .chars()
                .next()
                .map_or(source.len() + 1, |c| whole.end() + c.len_utf8())
        } else {
            whole.end()
        };
        if !all && index != wanted {
            continue;
        }
        let Some(replaced) = expand(&template, &captures) else {
            return invalid();
        };
        out.push_str(&source[last..whole.start()]);
        out.push_str(&replaced);
        last = whole.end();
        if !all {
            break;
        }
    }
    out.push_str(&source[last..]);
    string(out)
}

fn web_service(args: &mut Args<'_, '_>) -> Operand {
    match args.scalar(0) {
        Value::Text(address) if !address.is_empty() => error(ErrorKind::Other("Err:540".into())),
        Value::Error(kind) => error(kind),
        _ => error(ErrorKind::Value),
    }
}
