//! The text functions of the catalog.

use sheetrs_core::{ErrorKind, SearchMode, Value};

use super::{
    Args, Operand, Rounding, Run, boolean, count_arg, count_result, error, invalid, number,
    round_to, string, text, whole,
};
use crate::eval::same;
use crate::matcher::Matcher;

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these text functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "CLEAN" => (1, 1, |a| map(a, clean)),
        "TRIM" => (1, 1, |a| map(a, trim)),
        "PROPER" => (1, 1, |a| map(a, proper)),
        "ROT13" => (1, 1, |a| map(a, rot13)),
        "T" => (1, 1, t),
        "CODE" => (1, 1, code),
        "UNICODE" => (1, 1, unicode),
        "UNICHAR" => (1, 1, unichar),
        "EXACT" => (2, 2, exact),
        "MID" => (3, 3, mid),
        "REPT" => (2, 2, rept),
        "SEARCH" => (2, 3, search),
        "ROMAN" => (1, 2, roman),
        "ARABIC" => (1, 1, arabic),
        "BASE" => (2, 3, base),
        "DECIMAL" => (2, 2, decimal),
        "FIXED" => (1, 3, fixed),
        _ => return None,
    })
}

/// Whether the function called `name` reports a wrong number of arguments as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    name == "ROT13"
}

/// Whether the function of the catalog called `name` is calculated for each item of an array.
pub(super) fn maps(name: &str) -> bool {
    matches!(
        name,
        "CLEAN"
            | "TRIM"
            | "PROPER"
            | "ROT13"
            | "CODE"
            | "UNICODE"
            | "UNICHAR"
            | "EXACT"
            | "MID"
            | "REPT"
    )
}

fn map(args: &mut Args<'_, '_>, apply: fn(&str) -> String) -> Operand {
    match text(args, 0) {
        Ok(source) => string(apply(&source)),
        Err(kind) => error(kind),
    }
}

fn clean(source: &str) -> String {
    source.chars().filter(|c| !c.is_control()).collect()
}

fn trim(source: &str) -> String {
    source
        .split(' ')
        .filter(|word| !word.is_empty())
        .collect::<Vec<_>>()
        .join(" ")
}

fn proper(source: &str) -> String {
    let mut out = String::with_capacity(source.len());
    let mut in_word = false;
    for c in source.chars() {
        if c.is_alphabetic() {
            if in_word {
                out.extend(c.to_lowercase());
            } else if c == 'ß' {
                out.push('ẞ');
            } else {
                out.extend(c.to_uppercase());
            }
            in_word = true;
        } else {
            in_word = false;
            out.push(c);
        }
    }
    out
}

fn rot13(source: &str) -> String {
    source
        .chars()
        .map(|c| match c {
            'a'..='m' | 'A'..='M' => char::from(u8::try_from(c).unwrap_or(0) + 13),
            'n'..='z' | 'N'..='Z' => char::from(u8::try_from(c).unwrap_or(0) - 13),
            other => other,
        })
        .collect()
}

fn t(args: &mut Args<'_, '_>) -> Operand {
    match args.scalar(0) {
        Value::Text(source) => string(source.to_string()),
        Value::Error(ErrorKind::Na) => error(ErrorKind::Other("Err:517".into())),
        Value::Error(kind) => error(kind),
        _ => string(String::new()),
    }
}

fn code(args: &mut Args<'_, '_>) -> Operand {
    match text(args, 0) {
        Err(kind) => error(kind),
        Ok(source) => {
            let first = source.chars().next().filter(|c| u32::from(*c) < 0x1_0000);
            let byte = first.map_or(0, |c| {
                let mut buffer = [0_u8; 4];
                c.encode_utf8(&mut buffer).as_bytes()[0]
            });
            count_result(usize::from(byte))
        }
    }
}

fn unicode(args: &mut Args<'_, '_>) -> Operand {
    match text(args, 0) {
        Err(kind) => error(kind),
        Ok(source) => source.chars().next().map_or_else(
            || error(ErrorKind::Other("Err:504".into())),
            |c| count_result(usize::try_from(u32::from(c)).unwrap_or(0)),
        ),
    }
}

fn unichar(args: &mut Args<'_, '_>) -> Operand {
    match args.number(0) {
        Err(kind) => error(kind),
        Ok(value) => char::from_u32(u32::try_from(whole(value.trunc())).unwrap_or(u32::MAX))
            .filter(|_| value.trunc() >= 0.0)
            .map_or_else(invalid, |c| string(c.to_string())),
    }
}

fn exact(args: &mut Args<'_, '_>) -> Operand {
    match (text(args, 0), text(args, 1)) {
        (Ok(a), Ok(b)) => boolean(a == b),
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

fn mid(args: &mut Args<'_, '_>) -> Operand {
    let (source, start, count) = match (text(args, 0), args.number(1), args.number(2)) {
        (Err(kind), ..) => return error(kind),
        (_, _, Ok(count)) if count < 0.0 => return invalid(),
        (Ok(source), Ok(start), Ok(count)) => (source, start, count),
        (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
    };
    if start < 1.0 || count < 0.0 {
        return invalid();
    }
    string(
        source
            .chars()
            .skip(whole(start) - 1)
            .take(whole(count))
            .collect(),
    )
}

/// The longest text, in characters, that `REPT` builds before it fails with `#VALUE!` instead of
/// exhausting memory.
const MAX_REPEATED: usize = 100_000_000;

fn rept(args: &mut Args<'_, '_>) -> Operand {
    let (source, times) = match (text(args, 0), args.number(1)) {
        (Ok(source), Ok(times)) => (source, times),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    if times < 0.0 {
        return invalid();
    }
    let times = whole(times);
    if source.chars().count().saturating_mul(times) > MAX_REPEATED {
        return error(ErrorKind::Value);
    }
    string(source.repeat(times))
}

/// The position of the first match of `pattern`, which may hold `?`, `*` and `~` as wildcards,
/// without regard to case, from the character at `from`.
fn search(args: &mut Args<'_, '_>) -> Operand {
    let (pattern, source, start) = match (text(args, 0), text(args, 1), count_arg(args, 2, 1.0)) {
        (Ok(pattern), Ok(source), Ok(start)) => (pattern, source, start),
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
    };
    if start < 1.0 {
        return invalid();
    }
    let from = whole(start) - 1;
    if pattern.is_empty() {
        return error(ErrorKind::Value);
    }
    let settings = args.site.workbook.config();
    if settings.search != SearchMode::Wildcards {
        // A search matches part of the text, whatever the setting of the whole cell says.
        return Matcher::new(settings, &pattern, false)
            .find_from(&source, from)
            .map_or_else(|| error(ErrorKind::Value), |at| count_result(at + 1));
    }
    let chars: Vec<char> = source.chars().map(fold).collect();
    let tokens = wildcard(&pattern.chars().map(fold).collect::<String>());
    (from..chars.len())
        .find(|at| matches_at(&tokens, &chars[*at..]))
        .map_or_else(|| error(ErrorKind::Value), |at| count_result(at + 1))
}

/// The lower case of `c` when it is one character, so that the characters of the text and of the
/// pattern keep their positions.
pub(super) fn fold(c: char) -> char {
    let mut lower = c.to_lowercase();
    match (lower.next(), lower.next()) {
        (Some(single), None) => single,
        _ => c,
    }
}

#[derive(Clone, Copy)]
pub(super) enum Token {
    Any,
    Many,
    Literal(char),
}

pub(super) fn wildcard(pattern: &str) -> Vec<Token> {
    let mut tokens = Vec::new();
    let mut chars = pattern.chars();
    while let Some(c) = chars.next() {
        tokens.push(match c {
            '?' => Token::Any,
            '*' => Token::Many,
            '~' => chars.next().map_or(Token::Literal('~'), Token::Literal),
            other => Token::Literal(other),
        });
    }
    tokens
}

/// Whether `tokens` match a prefix of `rest`, backing up only to the last `*` so that the cost
/// stays proportional to the product of both lengths.
pub(super) fn matches_at(tokens: &[Token], rest: &[char]) -> bool {
    let (mut token, mut at) = (0, 0);
    let mut star: Option<(usize, usize)> = None;
    loop {
        match tokens.get(token) {
            None => return true,
            Some(Token::Many) => {
                token += 1;
                star = Some((token, at));
                continue;
            }
            Some(Token::Any) if at < rest.len() => {
                token += 1;
                at += 1;
                continue;
            }
            Some(Token::Literal(c)) if rest.get(at) == Some(c) => {
                token += 1;
                at += 1;
                continue;
            }
            Some(_) => {}
        }
        match star {
            Some((after_star, from)) if from < rest.len() => {
                star = Some((after_star, from + 1));
                token = after_star;
                at = from + 1;
            }
            _ => return false,
        }
    }
}

/// The Roman numeral of `value`, from 0 to 3999, in the form `mode`, from the classic one (0) to
/// the most concise (4).
fn roman_numeral(value: u32, mode: u32) -> String {
    const CHARS: [char; 7] = ['M', 'D', 'C', 'L', 'X', 'V', 'I'];
    const VALUES: [u32; 7] = [1000, 500, 100, 50, 10, 5, 1];
    let mut out = String::new();
    let mut rest = value;
    for place in 0..4 {
        let mut index = 2 * place;
        let digit = rest / VALUES[index];
        if digit % 5 == 4 {
            let larger = if digit == 4 { index - 1 } else { index - 2 };
            let mut steps = 0;
            while steps < mode && index < 6 {
                steps += 1;
                if rest + VALUES[index + 1] >= VALUES[larger] {
                    index += 1;
                } else {
                    steps = mode;
                }
            }
            out.push(CHARS[index]);
            out.push(CHARS[larger]);
            rest = rest + VALUES[index] - VALUES[larger];
        } else {
            let mut count = digit;
            if count > 4 {
                out.push(CHARS[index - 1]);
                count -= 5;
            }
            for _ in 0..count {
                out.push(CHARS[index]);
            }
            rest %= VALUES[index];
        }
    }
    out
}

fn roman(args: &mut Args<'_, '_>) -> Operand {
    let (value, mode) = match (args.number(0), count_arg(args, 1, 0.0)) {
        (Ok(value), Ok(mode)) => (value, mode),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let (value, mode) = (value.floor(), mode.trunc());
    if !(0.0..4000.0).contains(&value) || !(0.0..5.0).contains(&mode) {
        return invalid();
    }
    string(roman_numeral(
        u32::try_from(whole(value)).unwrap_or(0),
        u32::try_from(whole(mode)).unwrap_or(0),
    ))
}

fn arabic(args: &mut Args<'_, '_>) -> Operand {
    let source = match text(args, 0) {
        Ok(source) => source.to_ascii_uppercase(),
        Err(kind) => return error(kind),
    };
    let mut values = Vec::new();
    for c in source.chars() {
        values.push(match c {
            'I' => 1_u32,
            'V' => 5,
            'X' => 10,
            'L' => 50,
            'C' => 100,
            'D' => 500,
            'M' => 1000,
            _ => return invalid(),
        });
    }
    // Each group is a numeral or a subtractive pair; the groups may not grow, and what follows a
    // pair is smaller than the numeral that is subtracted.
    let (mut max_lead, mut max_large) = (u32::MAX, u32::MAX);
    let mut total = 0_u32;
    let mut at = 0;
    while at < values.len() {
        let lead = values[at];
        match values.get(at + 1) {
            Some(&large) if lead < large => {
                if !matches!(lead, 1 | 10 | 100) || lead > max_lead || large > max_large {
                    return invalid();
                }
                total += large - lead;
                (max_lead, max_large) = (lead - 1, lead);
                at += 2;
            }
            _ => {
                if lead > max_lead {
                    return invalid();
                }
                total += lead;
                (max_lead, max_large) = if matches!(lead, 5 | 50 | 500) {
                    (lead - 1, lead)
                } else {
                    (lead, lead)
                };
                at += 1;
            }
        }
    }
    if total >= 4000 {
        return invalid();
    }
    count_result(usize::try_from(total).unwrap_or(0))
}

fn base(args: &mut Args<'_, '_>) -> Operand {
    let (value, radix, width) = match (args.number(0), args.number(1), count_arg(args, 2, 0.0)) {
        (Ok(value), Ok(radix), Ok(width)) => (value, radix, width),
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
    };
    let (value, radix, width) = (value.floor(), radix.trunc(), width.trunc());
    if value < 0.0 || !(2.0..=36.0).contains(&radix) || width < 0.0 || width > 255.0 {
        return invalid();
    }
    let radix = u32::try_from(whole(radix)).unwrap_or(2);
    let mut digits = Vec::new();
    let mut rest = value;
    while rest >= 1.0 {
        let digit = rest % f64::from(radix);
        digits.push(
            char::from_digit(u32::try_from(whole(digit)).unwrap_or(0), radix)
                .unwrap_or('0')
                .to_ascii_uppercase(),
        );
        rest = (rest / f64::from(radix)).floor();
    }
    while digits.len() < whole(width) {
        digits.push('0');
    }
    if digits.is_empty() {
        digits.push('0');
    }
    string(digits.into_iter().rev().collect())
}

fn decimal(args: &mut Args<'_, '_>) -> Operand {
    let (source, radix) = match (text(args, 0), args.number(1)) {
        (Ok(source), Ok(radix)) => (source, radix),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let radix = radix.trunc();
    if !(2.0..=36.0).contains(&radix) {
        return invalid();
    }
    let radix = u32::try_from(whole(radix)).unwrap_or(2);
    let mut total = 0.0;
    for c in source.trim_start_matches(' ').chars() {
        match c.to_digit(radix) {
            Some(digit) => total = total * f64::from(radix) + f64::from(digit),
            None => return invalid(),
        }
    }
    if total.is_finite() {
        number(total)
    } else {
        error(ErrorKind::Num)
    }
}

fn fixed(args: &mut Args<'_, '_>) -> Operand {
    let decimals = match count_arg(args, 1, 2.0) {
        Ok(decimals) => decimals.floor(),
        Err(kind) => return error(kind),
    };
    let without_commas = if args.len() > 2 {
        match args.number(2) {
            Ok(flag) => !same(flag, 0.0),
            Err(kind) => return error(kind),
        }
    } else {
        false
    };
    if decimals > 15.0 {
        return invalid();
    }
    let value = match args.number(0) {
        Ok(value) => value,
        Err(kind) => return error(kind),
    };
    let rounded = round_to(value, decimals, Rounding::Nearest);
    let places = whole(decimals);
    let integer = if without_commas { "0" } else { "#,##0" };
    let pattern = if places > 0 {
        format!("{integer}.{}", "0".repeat(places))
    } else {
        integer.to_owned()
    };
    string(crate::format::number_with(&pattern, rounded))
}
