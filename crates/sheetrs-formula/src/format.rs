//! Numbers written with a number format, as `TEXT` and `DOLLAR` write them.

use sheetrs_io::fifteen_digits;

/// What a place of a digit without a digit writes: a space as wide as a digit.
const FIGURE_SPACE: char = '\u{2007}';

/// A piece of a section of a format.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Token {
    /// A place for a digit: `0`, `#` or `?`.
    Digit(char),
    /// The decimal point.
    Point,
    /// A comma between the places of the digits, which groups them by thousands.
    Group,
    /// A comma after the last place of the digits, which divides by a thousand.
    Scale,
    Percent,
    Literal(String),
    /// The letter of an exponent, and whether its sign is always written.
    Exponent(bool),
    /// A place for a text.
    Text,
}

/// One of the parts of a format, which are separated by `;`.
#[derive(Debug, Clone, Default)]
struct Section {
    tokens: Vec<Token>,
    general: bool,
}

/// Splits a format into its sections, leaving alone the `;` that are quoted, escaped or in
/// brackets.
fn split_sections(format: &str) -> Vec<String> {
    let mut sections = Vec::new();
    let mut current = String::new();
    let mut quoted = false;
    let mut bracketed = false;
    let mut escaped = false;
    for character in format.chars() {
        if escaped {
            escaped = false;
        } else if quoted {
            quoted = character != '"';
        } else if bracketed {
            bracketed = character != ']';
        } else {
            match character {
                '\\' | '_' | '*' => escaped = true,
                '"' => quoted = true,
                '[' => bracketed = true,
                ';' => {
                    sections.push(std::mem::take(&mut current));
                    continue;
                }
                _ => {}
            }
        }
        current.push(character);
    }
    sections.push(current);
    sections
}

fn parse_section(text: &str) -> Section {
    if text.eq_ignore_ascii_case("general") {
        return Section {
            tokens: Vec::new(),
            general: true,
        };
    }
    let characters: Vec<char> = text.chars().collect();
    let mut tokens = Vec::new();
    let mut at = 0;
    let mut seen_point = false;
    while at < characters.len() {
        let character = characters[at];
        at += 1;
        match character {
            '"' => {
                let start = at;
                while at < characters.len() && characters[at] != '"' {
                    at += 1;
                }
                tokens.push(Token::Literal(characters[start..at].iter().collect()));
                at += 1;
            }
            '\\' => {
                if let Some(next) = characters.get(at) {
                    tokens.push(Token::Literal(next.to_string()));
                    at += 1;
                }
            }
            '_' => {
                at += 1;
                tokens.push(Token::Literal(" ".to_owned()));
            }
            '*' => at += 1,
            '[' => {
                let start = at;
                while at < characters.len() && characters[at] != ']' {
                    at += 1;
                }
                let inside: String = characters[start..at].iter().collect();
                at += 1;
                if let Some(currency) = inside.strip_prefix('$') {
                    let symbol = currency.split('-').next().unwrap_or_default();
                    tokens.push(Token::Literal(symbol.to_owned()));
                }
            }
            '0' | '#' | '?' => tokens.push(Token::Digit(character)),
            '.' if !seen_point => {
                seen_point = true;
                tokens.push(Token::Point);
            }
            ',' => {
                let before = matches!(tokens.last(), Some(Token::Digit(_) | Token::Scale));
                let after = characters[at..]
                    .iter()
                    .find(|next| **next != ',')
                    .is_some_and(|next| matches!(next, '0' | '#' | '?'));
                tokens.push(if before && after && !seen_point {
                    Token::Group
                } else if before {
                    Token::Scale
                } else {
                    Token::Literal(",".to_owned())
                });
            }
            '%' => tokens.push(Token::Percent),
            'E' | 'e' if matches!(characters.get(at), Some('+' | '-')) => {
                tokens.push(Token::Exponent(characters[at] == '+'));
                at += 1;
            }
            '@' => tokens.push(Token::Text),
            other => tokens.push(Token::Literal(other.to_string())),
        }
    }
    Section {
        tokens,
        general: false,
    }
}

/// The digits of a number, as the whole part and the fraction, from its 15 digits.
fn decimal_parts(value: f64, shift: i32) -> (Vec<u8>, Vec<u8>) {
    let Some(found) = fifteen_digits(value) else {
        return (Vec::new(), Vec::new());
    };
    let digits: Vec<u8> = found.digits.bytes().map(|digit| digit - b'0').collect();
    let before_point = i64::from(found.exponent) + 1 + i64::from(shift);
    let length = i64::try_from(digits.len()).unwrap_or(0);
    if before_point <= 0 {
        let zeros = usize::try_from(-before_point).unwrap_or(0);
        let mut fraction = vec![0; zeros];
        fraction.extend(digits);
        (Vec::new(), fraction)
    } else if before_point >= length {
        let zeros = usize::try_from(before_point - length).unwrap_or(0);
        let mut whole = digits;
        whole.extend(vec![0; zeros]);
        (whole, Vec::new())
    } else {
        let split = usize::try_from(before_point).unwrap_or(0);
        (digits[..split].to_vec(), digits[split..].to_vec())
    }
}

/// Rounds the fraction to `places` digits, half up, carrying into the whole part.
fn round_parts(mut whole: Vec<u8>, mut fraction: Vec<u8>, places: usize) -> (Vec<u8>, Vec<u8>) {
    let up = fraction.get(places).is_some_and(|digit| *digit >= 5);
    fraction.resize(places, 0);
    if up {
        let mut all: Vec<u8> = whole.iter().chain(fraction.iter()).copied().collect();
        let mut at = all.len();
        loop {
            if at == 0 {
                all.insert(0, 1);
                break;
            }
            at -= 1;
            if all[at] == 9 {
                all[at] = 0;
            } else {
                all[at] += 1;
                break;
            }
        }
        let split = all.len() - places;
        fraction = all.split_off(split);
        whole = all;
    }
    while whole.first() == Some(&0) {
        whole.remove(0);
    }
    (whole, fraction)
}

fn digit_text(digits: &[u8]) -> String {
    digits
        .iter()
        .map(|digit| char::from(b'0' + digit))
        .collect()
}

/// The digits of a number once they are rounded to the places of a section.
struct Parts {
    whole: Vec<u8>,
    fraction: Vec<u8>,
    /// The text of the exponent, for a section that has one.
    exponent: String,
}

fn exponent_parts(
    magnitude: f64,
    shift: i32,
    whole_count: usize,
    fraction_count: usize,
    plus: bool,
    exponent_places: usize,
) -> Parts {
    let (digits, exponent) = match fifteen_digits(magnitude) {
        Some(found) => (
            found
                .digits
                .bytes()
                .map(|digit| digit - b'0')
                .collect::<Vec<u8>>(),
            found.exponent + shift,
        ),
        None => (vec![0], 0),
    };
    let whole_count = whole_count.max(1);
    let wanted = whole_count + fraction_count;
    let mut shifted = digits;
    let mut written = exponent - i32::try_from(whole_count - 1).unwrap_or(0);
    let up = shifted.get(wanted).is_some_and(|digit| *digit >= 5);
    shifted.resize(wanted, 0);
    if up {
        let mut at = shifted.len();
        loop {
            if at == 0 {
                shifted.insert(0, 1);
                shifted.pop();
                written += 1;
                break;
            }
            at -= 1;
            if shifted[at] == 9 {
                shifted[at] = 0;
            } else {
                shifted[at] += 1;
                break;
            }
        }
    }
    let written = if shifted.iter().all(|digit| *digit == 0) {
        0
    } else {
        written
    };
    let sign = if written < 0 {
        "-"
    } else if plus {
        "+"
    } else {
        ""
    };
    Parts {
        fraction: shifted.split_off(whole_count),
        whole: shifted,
        exponent: format!(
            "{sign}{:0>width$}",
            written.unsigned_abs(),
            width = exponent_places.max(1)
        ),
    }
}

/// The whole part with its thousands separators, padded for the places that have no digit.
fn whole_text(whole: &[u8], kinds: &[char], grouped: bool) -> String {
    let digits = digit_text(whole);
    let mut out = String::new();
    let padding = kinds.len().saturating_sub(digits.len());
    for kind in &kinds[..padding] {
        match kind {
            '0' => out.push('0'),
            '?' => out.push(FIGURE_SPACE),
            _ => {}
        }
    }
    for (at, digit) in digits.chars().enumerate() {
        out.push(digit);
        let after = digits.len() - at - 1;
        if grouped && after > 0 && after.is_multiple_of(3) {
            out.push(crate::locale_scope::with(sheetrs_core::Locale::group));
        }
    }
    out
}

/// The number written with the section, without its sign, and whether it is zero.
fn render_number(section: &Section, magnitude: f64) -> (String, bool) {
    let tokens = &section.tokens;
    let count = |wanted: &Token| tokens.iter().filter(|token| *token == wanted).count();
    let shift = 2 * i32::try_from(count(&Token::Percent)).unwrap_or(0)
        - 3 * i32::try_from(count(&Token::Scale)).unwrap_or(0);
    let exponent_at = tokens
        .iter()
        .position(|token| matches!(token, Token::Exponent(_)));
    let point_at = tokens.iter().position(|token| *token == Token::Point);
    let end = exponent_at.unwrap_or(tokens.len());
    let places = |from: usize, to: usize| -> Vec<(usize, char)> {
        (from..to)
            .filter_map(|at| match tokens[at] {
                Token::Digit(kind) => Some((at, kind)),
                _ => None,
            })
            .collect()
    };
    let whole_places = places(0, point_at.unwrap_or(end));
    let fraction_places = point_at.map_or(Vec::new(), |at| places(at, end));
    let parts = if let Some(at) = exponent_at {
        let plus = matches!(tokens[at], Token::Exponent(true));
        exponent_parts(
            magnitude,
            shift,
            whole_places.len(),
            fraction_places.len(),
            plus,
            places(at, tokens.len()).len(),
        )
    } else {
        let (whole, fraction) = decimal_parts(magnitude, shift);
        let (whole, fraction) = round_parts(whole, fraction, fraction_places.len());
        Parts {
            whole,
            fraction,
            exponent: String::new(),
        }
    };
    let is_zero = parts
        .whole
        .iter()
        .chain(parts.fraction.iter())
        .all(|digit| *digit == 0);
    let kinds: Vec<char> = whole_places.iter().map(|(_, kind)| *kind).collect();
    let grouped = tokens.contains(&Token::Group);
    let last_significant = parts.fraction.iter().rposition(|digit| *digit != 0);
    // An optional place writes its zero when a place that is not optional follows it.
    let last_fixed = fraction_places
        .iter()
        .rposition(|(_, kind)| matches!(kind, '0' | '?'));
    let mut out = String::new();
    let mut whole_written = false;
    for (at, token) in tokens.iter().enumerate() {
        match token {
            Token::Digit(_) if exponent_at.is_some_and(|exponent| at > exponent) => {}
            Token::Digit(_) if whole_places.iter().any(|(place, _)| *place == at) => {
                if !whole_written {
                    whole_written = true;
                    out.push_str(&whole_text(&parts.whole, &kinds, grouped));
                }
            }
            Token::Digit(kind) => {
                let place = fraction_places
                    .iter()
                    .position(|(found, _)| *found == at)
                    .unwrap_or(0);
                let digit = char::from(b'0' + parts.fraction.get(place).copied().unwrap_or(0));
                let significant = last_significant.is_some_and(|last| place <= last);
                match kind {
                    '0' => out.push(digit),
                    '?' => out.push(if significant { digit } else { FIGURE_SPACE }),
                    _ => {
                        if significant || last_fixed.is_some_and(|last| place <= last) {
                            out.push(digit);
                        }
                    }
                }
            }
            Token::Point => {
                if whole_places.is_empty() && !whole_written && !parts.whole.is_empty() {
                    whole_written = true;
                    out.push_str(&whole_text(&parts.whole, &kinds, grouped));
                }
                if last_fixed.is_some() || last_significant.is_some() {
                    out.push(crate::locale_scope::with(sheetrs_core::Locale::decimal));
                }
            }
            Token::Percent => out.push('%'),
            Token::Literal(text) => out.push_str(text),
            Token::Exponent(_) => {
                out.push('E');
                out.push_str(&parts.exponent);
            }
            Token::Group | Token::Scale | Token::Text => {}
        }
    }
    (out, is_zero)
}

/// A number written as it is when nothing says otherwise.
pub(crate) fn general(value: f64) -> String {
    let Some(found) = fifteen_digits(value) else {
        return "0".to_owned();
    };
    let sign = if found.negative { "-" } else { "" };
    let (digits, exponent) = (found.digits, found.exponent);
    if (-14..=15).contains(&exponent) {
        let point = usize::try_from(exponent + 1).unwrap_or(0);
        if exponent < 0 {
            let zeros = "0".repeat(usize::try_from(-exponent - 1).unwrap_or(0));
            format!("{sign}0.{zeros}{digits}")
        } else if point >= digits.len() {
            format!("{sign}{digits}{}", "0".repeat(point - digits.len()))
        } else {
            format!("{sign}{}.{}", &digits[..point], &digits[point..])
        }
    } else {
        let padded = format!("{digits:0<15}");
        format!(
            "{sign}{}.{}E{}{:02}",
            &padded[..1],
            &padded[1..],
            if exponent < 0 { '-' } else { '+' },
            exponent.unsigned_abs()
        )
    }
}

/// The text of the section that a value is written with.
fn chosen_text(sections: &[String], negative: bool, zero: bool) -> &str {
    match (sections.len(), negative, zero) {
        (1, ..) => &sections[0],
        (_, true, _) => &sections[1],
        (n, _, true) if n >= 3 => &sections[2],
        _ => &sections[0],
    }
}

/// A number written with a format; the letters of dates and times write the date.
pub(crate) fn number_with(format: &str, value: f64) -> String {
    let sections_text = split_sections(format);
    let sections: Vec<Section> = sections_text
        .iter()
        .map(|section| parse_section(section))
        .collect();
    let negative = value < 0.0;
    let (section, own_sign) = match (sections.len(), negative, value == 0.0) {
        (1, ..) => (&sections[0], false),
        (_, true, _) => (&sections[1], true),
        (n, _, true) if n >= 3 => (&sections[2], false),
        _ => (&sections[0], false),
    };
    if section.general {
        return crate::locale_scope::localized(general(value));
    }
    let chosen = chosen_text(&sections_text, negative, value == 0.0);
    if crate::datefmt::is_date_format(chosen) {
        return crate::locale_scope::with(|locale| crate::datefmt::write(chosen, value, locale));
    }
    if section.tokens.contains(&Token::Text)
        && !section.tokens.iter().any(|t| matches!(t, Token::Digit(_)))
    {
        let mut out = String::new();
        for token in &section.tokens {
            match token {
                Token::Text => out.push_str(&crate::locale_scope::localized(general(value))),
                Token::Literal(text) => out.push_str(text),
                _ => {}
            }
        }
        return out;
    }
    let (body, zero) = render_number(section, value.abs());
    let sign = if negative && !own_sign && !zero {
        "-"
    } else {
        ""
    };
    format!("{sign}{body}")
}

/// A text written with a format: the text section when there is one, and the text otherwise.
pub(crate) fn text_with(format: &str, text: &str) -> String {
    let sections = split_sections(format);
    let candidate = match sections.len() {
        4 => &sections[3],
        1 => &sections[0],
        _ => return text.to_owned(),
    };
    let section = parse_section(candidate);
    if !section.tokens.contains(&Token::Text) {
        return text.to_owned();
    }
    section
        .tokens
        .iter()
        .map(|token| match token {
            Token::Text => text.to_owned(),
            Token::Literal(literal) => literal.clone(),
            _ => String::new(),
        })
        .collect()
}
