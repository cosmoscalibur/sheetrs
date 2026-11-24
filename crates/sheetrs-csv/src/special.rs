//! The fields that the text filter reads as numbers when its detection of special numbers is on,
//! for the language English (United States): booleans, percentages, amounts with a group
//! separator, the currency `$`, negative numbers in parentheses, times and dates.
//!
//! A date without a year takes the year of the moment of the import, which the caller gives; with
//! no year given such a date stays text.

use sheetrs_core::Locale;

use crate::date;

/// What the import knows of the language of the filter and of the moment of the import.
pub(crate) struct Context<'a> {
    pub locale: &'a Locale,
    pub current_year: Option<i64>,
}

impl Context<'_> {
    /// Whether `character` separates groups of digits: the group separator of the language, and a
    /// space where that is a no-break space.
    fn is_group(&self, character: char) -> bool {
        let group = self.locale.group();
        character == group || (matches!(group, '\u{a0}' | '\u{202f}') && character == ' ')
    }

    fn english(&self) -> bool {
        self.locale.tag().starts_with("en")
    }
}

/// The characters skipped around a field.
fn is_padding(character: char) -> bool {
    character == ' ' || character == '\u{a0}'
}

/// The value of a field that the detection of special numbers makes a number, if it is one.
pub(crate) fn special_number(text: &str, context: &Context<'_>) -> Option<f64> {
    let token = text.trim_matches(is_padding);
    let (yes, no) = boolean_words(context);
    if token.to_lowercase() == yes {
        return Some(1.0);
    }
    if token.to_lowercase() == no {
        return Some(0.0);
    }
    amount(token, context)
        .or_else(|| time_of_day(token, context))
        .or_else(|| date_and_time(token, context))
}

/// The words of the language for true and false, in lower case: the ones the filter reads as
/// booleans (`probes of f4`): English words are read in English and Japanese only.
fn boolean_words(context: &Context<'_>) -> (&'static str, &'static str) {
    let tag = context.locale.tag();
    let language = tag.get(..2).unwrap_or_default();
    match language {
        "de" => ("wahr", "falsch"),
        "fr" => ("vrai", "faux"),
        "es" => ("verdadero", "falso"),
        "pt" => ("verdadeiro", "falso"),
        _ => ("true", "false"),
    }
}

/// Digits with the group separator of the language, its decimal separator and, when `exponent`
/// allows it, an exponent. A group separator has to be followed by exactly three digits.
pub(crate) fn grouped(text: &str, exponent: bool, context: &Context<'_>) -> Option<f64> {
    let (mantissa, tail) = match text.find(['e', 'E']) {
        Some(at) if exponent => text.split_at(at),
        _ => (text, ""),
    };
    let decimal = context.locale.decimal();
    let (integer, fraction) = match mantissa.split_once(decimal) {
        Some((integer, fraction)) => (integer, Some(fraction)),
        None => (mantissa, None),
    };
    let digits = |group: &str| group.bytes().all(|byte| byte.is_ascii_digit());
    let mut groups = integer.split(|character| context.is_group(character));
    let first = groups.next()?;
    if !digits(first) || fraction.is_some_and(|fraction| !digits(fraction)) {
        return None;
    }
    let rest: Vec<&str> = groups.collect();
    if rest.iter().any(|group| group.len() != 3 || !digits(group)) {
        return None;
    }
    if first.is_empty() && (!rest.is_empty() || fraction.is_none_or(str::is_empty)) {
        return None;
    }
    if !tail.is_empty() {
        let exponent = tail.get(1..)?;
        let unsigned = exponent.strip_prefix(['+', '-']).unwrap_or(exponent);
        if unsigned.is_empty() || !digits(unsigned) {
            return None;
        }
    }
    let mut plain: String = integer
        .chars()
        .filter(|character| !context.is_group(*character))
        .collect();
    if let Some(fraction) = fraction {
        plain.push('.');
        plain.push_str(fraction);
    }
    plain.push_str(tail);
    let value: f64 = plain.parse().ok()?;
    // A number that overflows, or underflows to zero, is text.
    let mantissa_is_zero = plain
        .bytes()
        .take_while(|byte| !matches!(byte, b'e' | b'E'))
        .all(|byte| !byte.is_ascii_digit() || byte == b'0');
    (value.is_finite() && (value != 0.0 || mantissa_is_zero)).then_some(value)
}

/// The number that a field is when it is plain: a sign, digits with their groups, a decimal
/// separator and an exponent, between spaces and no-break spaces.
pub(crate) fn plain_number(text: &str, context: &Context<'_>) -> Option<f64> {
    let token = text.trim_matches(is_padding);
    let (negative, unsigned) = match token.strip_prefix(['+', '-']) {
        Some(rest) => (token.starts_with('-'), rest),
        None => (false, token),
    };
    let value = grouped(unsigned, true, context)?;
    Some(if negative { -value } else { value })
}

/// A number that carries a sign, the currency `$`, parentheses or a percent sign, or has a group
/// separator.
fn amount(token: &str, context: &Context<'_>) -> Option<f64> {
    let (token, percent) = match token.strip_suffix('%') {
        Some(rest) => (rest.trim_end_matches(is_padding), true),
        None => (token, false),
    };
    let (token, negative) = match token
        .strip_prefix('(')
        .and_then(|rest| rest.strip_suffix(')'))
    {
        Some(inner) => (inner.trim_matches(is_padding), true),
        None => (token, false),
    };
    let (token, sign) = match token.strip_prefix(['+', '-']) {
        Some(rest) => (rest, Some(token.starts_with('-'))),
        None => (token, None),
    };
    // The currency that the filter reads is the one of the language (the Spanish languages read
    // the dollar, as the oracle does).
    let tag = context.locale.tag();
    let symbol = if tag.starts_with("es") {
        "$"
    } else {
        context.locale.currency_symbol()
    };
    let (body, currency) = if let Some(rest) = token.strip_prefix(symbol) {
        (rest.trim_start_matches(is_padding), true)
    } else if let Some(rest) = token.strip_suffix(symbol) {
        (rest.trim_end_matches(is_padding), true)
    } else {
        (token, false)
    };
    // A sign after the currency, which a sign before it excludes.
    let (body, after) = match body.strip_prefix(['+', '-']) {
        Some(rest) if currency && sign.is_none() => (rest, Some(body.starts_with('-'))),
        _ => (body, None),
    };
    let sign = sign.or(after);
    if negative && (sign.is_some() || percent && currency) {
        return None;
    }
    // Without a mark of its own the number is a plain one, which the reader checks first.
    if !(percent || negative || currency || body.chars().any(|c| context.is_group(c))) {
        return None;
    }
    let value = grouped(body, !(percent || currency), context)?;
    let value = if sign == Some(true) || negative {
        -value
    } else {
        value
    };
    Some(if percent { value / 100.0 } else { value })
}

/// A time of day, with the hours that can pass 24, as a fraction of the day.
fn time_of_day(token: &str, context: &Context<'_>) -> Option<f64> {
    let (negative, unsigned) = match token.strip_prefix(['+', '-']) {
        Some(rest) => (token.starts_with('-'), rest),
        None => (false, token),
    };
    let upper = unsigned.to_uppercase();
    let (am, pm) = (
        context.locale.am().to_uppercase(),
        context.locale.pm().to_uppercase(),
    );
    let letters = am.is_ascii() && pm.is_ascii();
    let (clock, meridiem) = match upper
        .strip_suffix(am.as_str())
        .filter(|_| letters)
        .map(|rest| (rest, false))
        .or_else(|| {
            upper
                .strip_suffix(pm.as_str())
                .filter(|_| letters)
                .map(|rest| (rest, true))
        }) {
        Some((rest, pm)) => (rest.trim_end_matches(' '), Some(pm)),
        None => (upper.as_str(), None),
    };
    if meridiem.is_none() && !clock.contains(':') {
        return None;
    }
    let mut parts = clock.splitn(3, ':');
    let number = |text: &str, limit: usize| {
        (!text.is_empty() && text.len() <= limit && text.bytes().all(|byte| byte.is_ascii_digit()))
            .then(|| text.parse::<i64>().ok())
            .flatten()
    };
    let hours: i64 = {
        let text = parts.next()?;
        (!text.is_empty() && text.bytes().all(|byte| byte.is_ascii_digit()))
            .then(|| text.parse().ok())
            .flatten()?
    };
    let minutes = parts.next().map_or(Some(0), |text| number(text, 2))?;
    let (seconds, fraction) = match parts.next() {
        None => (0, 0.0),
        Some(text) => {
            let (whole, fraction) = text
                .split_once(context.locale.decimal())
                .unwrap_or((text, ""));
            let kept = fraction.get(..fraction.len().min(9)).unwrap_or_default();
            if !kept.bytes().all(|byte| byte.is_ascii_digit()) {
                return None;
            }
            let fraction = if kept.is_empty() {
                0.0
            } else {
                format!("0.{kept}").parse::<f64>().ok()?
            };
            (number(whole, 2)?, fraction)
        }
    };
    if minutes > 59 || seconds > 59 {
        return None;
    }
    let hours = match meridiem {
        None => hours,
        Some(_) if hours > 12 => return None,
        Some(false) => hours % 12,
        Some(true) => hours % 12 + 12,
    };
    let day = f64::from(i32::try_from(hours * 3600 + minutes * 60 + seconds).ok()?) + fraction;
    let value = day / 86_400.0;
    Some(if negative { -value } else { value })
}

/// The year that `digits` stand for: one or two digits are a year of the window 1950 to 2049,
/// more are the year itself.
fn year_of(digits: &str) -> Option<i64> {
    if digits.is_empty() || digits.len() > 5 || !digits.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    let value: i64 = digits.parse().ok()?;
    if digits.len() <= 2 {
        Some(if value < 50 {
            2000 + value
        } else {
            1900 + value
        })
    } else {
        (value != 0 && value <= 32_767).then_some(value)
    }
}

fn small(digits: &str) -> Option<u32> {
    (!digits.is_empty() && digits.len() <= 2 && digits.bytes().all(|byte| byte.is_ascii_digit()))
        .then(|| digits.parse().ok())
        .flatten()
}

/// The serial of a date and the text that follows it.
fn date_part<'t>(text: &'t str, context: &Context<'_>) -> Option<(f64, &'t str)> {
    let serial = |year: i64, month: u32, day: u32| {
        date::serial(year, month, day)
            .and_then(|serial| i32::try_from(serial).ok())
            .map(f64::from)
    };
    // The patterns of the language, then the order year, month, day with `-`.
    // The patterns with a year first, so that `1/2/2020` is not `1/2` followed by `/2020`.
    let patterns = context.locale.date_patterns();
    for pattern in patterns
        .iter()
        .filter(|pattern| pattern.contains('Y'))
        .chain(patterns.iter().filter(|pattern| !pattern.contains('Y')))
    {
        if let Some(((year, month, day), tail)) = match_pattern(pattern, text, context) {
            return Some((serial(year, month, day)?, tail));
        }
    }
    let end = text
        .find(|c: char| !(c.is_ascii_digit() || c == '-'))
        .unwrap_or(text.len());
    let (head, tail) = text.split_at(end);
    let dashes: Vec<&str> = head.split('-').collect();
    if dashes.len() == 3 {
        let (month, day) = (small(dashes[1])?, small(dashes[2])?);
        return Some((serial(year_of(dashes[0])?, month, day)?, tail));
    }
    named_date(text, context)
}

/// The parts of a date that `text` starts with in the `pattern` of a language (`D.M.Y`), and what
/// follows. A pattern without a year gives the year of the moment of the import.
fn match_pattern<'t>(
    pattern: &str,
    text: &'t str,
    context: &Context<'_>,
) -> Option<((i64, u32, u32), &'t str)> {
    let (mut year, mut month, mut day) = (None, None, None);
    let mut rest = text;
    for character in pattern.chars() {
        match character {
            'D' | 'M' | 'Y' => {
                let limit = if character == 'Y' { 5 } else { 2 };
                let count = rest
                    .bytes()
                    .take_while(u8::is_ascii_digit)
                    .count()
                    .min(limit);
                if count == 0 {
                    return None;
                }
                let (digits, after) = rest.split_at(count);
                rest = after;
                match character {
                    'D' => day = Some(small(digits)?),
                    'M' => month = Some(small(digits)?),
                    _ => year = Some(year_of(digits)?),
                }
            }
            literal => rest = rest.strip_prefix(literal)?,
        }
    }
    // A number that goes on past the date is not a date.
    if rest.starts_with(|c: char| c.is_ascii_digit()) {
        return None;
    }
    let year = match year {
        Some(year) => year,
        None => context.current_year?,
    };
    Some(((year, month?, day?), rest))
}

/// The separators that a date that names its month accepts between its parts, which depend on the
/// language: after the first part, after the second one, and whether the day can go first.
struct NamedForms {
    first: &'static [&'static str],
    second: &'static [&'static str],
    day_first: bool,
}

fn named_forms(context: &Context<'_>) -> NamedForms {
    let tag = context.locale.tag();
    if tag.starts_with("en_US") || tag.starts_with("en-US") {
        NamedForms {
            first: &[" ", "."],
            second: &[" ", ", ", "."],
            day_first: false,
        }
    } else if tag.starts_with("de") {
        NamedForms {
            first: &[" ", ". "],
            second: &[" "],
            day_first: true,
        }
    } else {
        NamedForms {
            first: &[" "],
            second: &[" "],
            day_first: true,
        }
    }
}

/// The words and numbers at the start of `text`, up to four, each with the separators that follow
/// it.
fn name_tokens(text: &str) -> Option<Vec<(&str, &str)>> {
    let mut tokens: Vec<(&str, &str)> = Vec::new();
    let mut at = 0;
    while at < text.len() && tokens.len() < 4 {
        let start = at;
        let alpha = text[at..].chars().next()?.is_alphabetic();
        for (offset, character) in text[at..].char_indices() {
            let same = if alpha {
                character.is_alphabetic()
            } else {
                character.is_ascii_digit()
            };
            if !same {
                break;
            }
            at = start + offset + character.len_utf8();
        }
        if at == start {
            return None;
        }
        let token = &text[start..at];
        let sep_start = at;
        while at < text.len() && matches!(text.as_bytes()[at], b' ' | b',' | b'.' | b'-') {
            at += 1;
        }
        tokens.push((token, &text[sep_start..at]));
    }
    Some(tokens)
}

/// A date that names its month, with the text that follows it.
fn named_date<'t>(text: &'t str, context: &Context<'_>) -> Option<(f64, &'t str)> {
    let current_year = context.current_year;
    let forms = named_forms(context);
    let month_of = |name: &str| {
        context
            .locale
            .month_of_name(name)
            .and_then(|m| u32::try_from(m).ok())
    };
    let tokens = name_tokens(text)?;
    let weekday = |word: &str| {
        context.english()
            && [
                "monday",
                "tuesday",
                "wednesday",
                "thursday",
                "friday",
                "saturday",
                "sunday",
            ]
            .iter()
            .any(|day| {
                *day == word.to_lowercase()
                    || (word.len() == 3 && day.starts_with(&word.to_lowercase()))
            })
    };
    let mut parts = tokens.as_slice();
    if parts.len() == 4 && weekday(parts[0].0) && month_of(parts[0].0).is_none() {
        parts = &parts[1..];
    }
    let serial = |year: i64, month: u32, day: u32| {
        date::serial(year, month, day)
            .and_then(|serial| i32::try_from(serial).ok())
            .map(f64::from)
    };
    let rest_of = |last: usize| -> &str {
        // What follows the last token that the date used.
        let used: usize = tokens[..=last]
            .iter()
            .map(|(token, sep)| token.len() + sep.len())
            .sum();
        let used = used - tokens[last].1.len();
        &text[used..]
    };
    let index = tokens.len() - parts.len();
    match parts {
        // Month, day, year.
        [(first, s1), (second, s2), (third, _), ..]
            if month_of(first).is_some()
                && forms.first.contains(s1)
                && forms.second.contains(s2) =>
        {
            let value = serial(year_of(third)?, month_of(first)?, small(second)?)?;
            Some((value, rest_of(index + 2)))
        }
        // Day, month, year, where the language puts the day first.
        [(first, s1), (second, s2), (third, _), ..]
            if forms.day_first
                && month_of(second).is_some()
                && forms.first.contains(s1)
                && forms.second.contains(s2)
                && small(first).is_some() =>
        {
            let value = serial(year_of(third)?, month_of(second)?, small(first)?)?;
            Some((value, rest_of(index + 2)))
        }
        // Day, month, year or year, month, day with `-`.
        [(first, "-"), (second, "-"), (third, _), ..] if month_of(second).is_some() => {
            let value = if first.len() >= 3 {
                serial(year_of(first)?, month_of(second)?, small(third)?)?
            } else {
                serial(year_of(third)?, month_of(second)?, small(first)?)?
            };
            Some((value, rest_of(index + 2)))
        }
        [(first, separator), (second, _), ..]
            if month_of(first).is_some() && matches!(*separator, " " | "-") =>
        {
            let number: i64 = second.parse().ok()?;
            let value = if second.len() == 4 || (second.len() == 2 && number > 31) {
                // A month and a year.
                serial(year_of(second)?, month_of(first)?, 1)?
            } else {
                // A month and a day of the year of the moment of the import.
                serial(current_year?, month_of(first)?, small(second)?)?
            };
            Some((value, rest_of(index + 1)))
        }
        _ => None,
    }
}

/// A date, or a date followed by a time of day.
fn date_and_time(token: &str, context: &Context<'_>) -> Option<f64> {
    let (value, rest) = date_part(token, context)?;
    if rest.is_empty() {
        return Some(value);
    }
    let time = rest.strip_prefix(' ').or_else(|| rest.strip_prefix('T'))?;
    let fraction = time_of_day(time.trim_start_matches(' '), context)?;
    Some(value + fraction)
}
