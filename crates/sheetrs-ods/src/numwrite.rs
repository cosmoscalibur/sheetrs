//! The number styles of an ODS written from the number format codes of a workbook, which are the
//! codes that `LibreOffice` shows.

use std::fmt::Write as _;

use sheetrs_core::Locale;

use crate::numstyle::color_of_mark;

/// What a section of a code holds, apart from its marks.
#[derive(Debug, Clone, PartialEq)]
enum Item {
    Digits(Digits),
    Text(String),
    Blank(char),
    Fill(char),
    Percent,
    TextContent,
    Boolean,
    Currency {
        symbol: String,
        lcid: Option<String>,
    },
    Fraction {
        integer: Option<usize>,
        numerator: usize,
        denominator: Denominator,
    },
    Year(bool),
    Month {
        long: bool,
        textual: bool,
    },
    Day(bool),
    DayOfWeek(bool),
    Era(bool),
    Quarter(bool),
    Week,
    Hours {
        long: bool,
        elapsed: bool,
    },
    Minutes {
        long: bool,
        elapsed: bool,
    },
    Seconds {
        long: bool,
        elapsed: bool,
        decimals: usize,
    },
    AmPm,
}

#[derive(Debug, Clone, PartialEq)]
enum Denominator {
    Places(usize),
    Fixed(String),
}

/// A run of digit placeholders.
#[derive(Debug, Clone, PartialEq, Default)]
struct Digits {
    /// Whether the run is `General`.
    general: bool,
    integer: String,
    /// The text after the point, `None` when there is no point.
    decimals: Option<String>,
    /// The exponent, as whether the sign is always shown and how many digits it has.
    exponent: Option<(bool, usize)>,
    scale: u32,
    embedded: Vec<(i32, String)>,
}

#[derive(Debug, Default)]
struct Section {
    condition: Option<String>,
    color: Option<String>,
    calendar: Option<String>,
    locale: Option<String>,
    /// Whether the section has the year of an era (`E`, `R`).
    of_era: bool,
    natural: bool,
    items: Vec<Item>,
}

fn split_sections(code: &str) -> Vec<String> {
    let mut sections = vec![String::new()];
    let mut quoted = false;
    let mut escaped = false;
    let mut bracket = false;
    for character in code.chars() {
        let current = sections.last_mut().expect("a section");
        if escaped {
            escaped = false;
        } else if character == '\\' && !quoted {
            escaped = true;
        } else if character == '"' && !bracket {
            quoted = !quoted;
        } else if character == '[' && !quoted {
            bracket = true;
        } else if character == ']' && !quoted {
            bracket = false;
        } else if character == ';' && !quoted && !bracket {
            sections.push(String::new());
            continue;
        }
        current.push(character);
    }
    sections
}

fn is_placeholder(character: char) -> bool {
    matches!(character, '0' | '#' | '?')
}

/// The fraction that starts at `at`, with the index after it.
fn fraction(chars: &[char], at: usize) -> Option<(Item, usize)> {
    let mut index = at;
    let mut integer = None;
    let start = index;
    while chars.get(index).copied().is_some_and(is_placeholder) {
        index += 1;
    }
    let integer_places = index - start;
    let integer_zeros = chars[start..index].iter().filter(|c| **c == '0').count();
    let separated = if chars.get(index) == Some(&' ') {
        Some(index + 1)
    } else if chars[index..].starts_with(&['"', ' ', '"']) {
        Some(index + 3)
    } else {
        None
    };
    if integer_places > 0
        && let Some(next) = separated
    {
        integer = Some(integer_zeros);
        index = next;
    } else if integer_places > 0 {
        // The placeholders before the slash are the numerator.
        index = start;
    }
    let numerator_start = index;
    while chars.get(index).copied().is_some_and(is_placeholder) {
        index += 1;
    }
    let numerator = index - numerator_start;
    if numerator == 0 || chars.get(index) != Some(&'/') {
        return None;
    }
    index += 1;
    let denominator_start = index;
    while chars
        .get(index)
        .is_some_and(|c| c.is_ascii_digit() || *c == '?' || *c == '#')
    {
        index += 1;
    }
    let text: String = chars[denominator_start..index].iter().collect();
    if text.is_empty() {
        return None;
    }
    let denominator = if text.chars().all(|c| c.is_ascii_digit()) && !text.starts_with('0') {
        Denominator::Fixed(text)
    } else {
        Denominator::Places(text.len())
    };
    Some((
        Item::Fraction {
            integer,
            numerator,
            denominator,
        },
        index,
    ))
}

fn digit_run(chars: &[char], at: usize) -> Option<(Digits, usize)> {
    let mut index = at;
    while chars
        .get(index)
        .is_some_and(|c| is_placeholder(*c) || *c == ',' || *c == '.')
    {
        index += 1;
    }
    let run: String = chars[at..index].iter().collect();
    if !run.chars().any(is_placeholder) {
        return None;
    }
    let mut digits = Digits::default();
    let (integer, decimals) = match run.split_once('.') {
        Some((integer, decimals)) => (integer.to_owned(), Some(decimals.to_owned())),
        None => (run.clone(), None),
    };
    // Commas after the last placeholder scale; the others group.
    let (body, tail) = if let Some(decimals) = decimals.as_deref() {
        let kept = decimals.trim_end_matches(',');
        digits.scale = u32::try_from(decimals.len() - kept.len()).unwrap_or(0);
        (integer, Some(kept.to_owned()))
    } else {
        let kept = integer.trim_end_matches(',');
        digits.scale = u32::try_from(integer.len() - kept.len()).unwrap_or(0);
        (kept.to_owned(), None)
    };
    digits.integer = body;
    digits.decimals = tail;
    if chars.get(index) == Some(&'E')
        && let Some(sign) = chars.get(index + 1).filter(|c| **c == '+' || **c == '-')
    {
        let mut end = index + 2;
        while chars.get(end).is_some_and(|c| *c == '0' || *c == '#') {
            end += 1;
        }
        digits.exponent = Some((*sign == '+', end - index - 2));
        index = end;
    }
    Some((digits, index))
}

fn letters(chars: &[char], at: usize) -> usize {
    chars[at..].iter().take_while(|c| **c == chars[at]).count()
}

/// The text between the quotes that start at `at`, with the index after the closing one.
fn quoted_text(chars: &[char], at: usize) -> (String, usize) {
    let mut end = at + 1;
    let mut content = String::new();
    while end < chars.len() && chars[end] != '"' {
        if chars[end] == '\\' && chars.get(end + 1) == Some(&'"') {
            content.push('"');
            end += 2;
        } else {
            content.push(chars[end]);
            end += 1;
        }
    }
    (content, end + 1)
}

/// The items of a section of a code; `locale` is that of the workbook, for a section that names
/// none of its own.
fn lex(text: &str, locale: &Locale) -> Section {
    let chars: Vec<char> = text.chars().collect();
    let mut section = Section::default();
    let mut index = 0;
    while index < chars.len() {
        let character = chars[index];
        match character {
            '[' => {
                let end = chars[index..]
                    .iter()
                    .position(|c| *c == ']')
                    .map_or(chars.len(), |end| index + end);
                let inner: String = chars[index + 1..end.min(chars.len())].iter().collect();
                index = end + 1;
                bracket(&inner, &mut section);
            }
            '"' => {
                let (content, next) = quoted_text(&chars, index);
                section.items.push(Item::Text(content));
                index = next;
            }
            '\\' => {
                if let Some(next) = chars.get(index + 1) {
                    section.items.push(Item::Text(next.to_string()));
                }
                index += 2;
            }
            '_' => {
                if let Some(next) = chars.get(index + 1) {
                    section.items.push(Item::Blank(*next));
                }
                index += 2;
            }
            '*' => {
                if let Some(next) = chars.get(index + 1) {
                    section.items.push(Item::Fill(*next));
                }
                index += 2;
            }
            '%' => {
                section.items.push(Item::Percent);
                index += 1;
            }
            '@' => {
                section.items.push(Item::TextContent);
                index += 1;
            }
            '$' => {
                section.items.push(Item::Currency {
                    symbol: String::new(),
                    lcid: None,
                });
                index += 1;
            }
            _ if is_placeholder(character) || character == ',' || character == '.' => {
                if let Some((item, next)) = fraction(&chars, index) {
                    section.items.push(item);
                    index = next;
                } else if let Some((digits, next)) = digit_run(&chars, index) {
                    section.items.push(Item::Digits(digits));
                    index = next;
                } else {
                    section.items.push(Item::Text(character.to_string()));
                    index += 1;
                }
            }
            _ => index = word(&chars, index, &mut section, locale),
        }
    }
    resolve_minutes(&mut section.items);
    embed(&mut section.items);
    merge_text(&mut section.items);
    section
}

/// Adds to `section` the items of the letters of a code at `at`, and gives where they end (see
/// [`lex`] for `locale`).
fn word(chars: &[char], at: usize, section: &mut Section, locale: &Locale) -> usize {
    let rest: String = chars[at..].iter().collect();
    if rest.starts_with("General") {
        section.items.push(Item::Digits(Digits {
            general: true,
            integer: "0".to_owned(),
            ..Digits::default()
        }));
        at + "General".len()
    } else if rest.starts_with("BOOLEAN") {
        section.items.push(Item::Boolean);
        at + "BOOLEAN".len()
    } else if rest.starts_with("AM/PM") {
        section.items.push(Item::AmPm);
        at + "AM/PM".len()
    } else if rest.starts_with("A/P") {
        // ODS has one element for both: it reads back as `AM/PM`, as in the office.
        section.items.push(Item::AmPm);
        at + "A/P".len()
    } else if rest.starts_with("NNNN") {
        // The long day of the week, and what the locale writes after it.
        let after = locale_of(section, locale).day_of_week_separator();
        section.items.push(Item::DayOfWeek(true));
        section.items.push(Item::Text(after.to_owned()));
        at + "NNNN".len()
    } else if rest.starts_with("RR") && !has_digits(chars) {
        section.items.push(Item::Era(true));
        section.items.push(Item::Year(false));
        section.of_era = true;
        at + letters(chars, at)
    } else if let Some((item, next)) = date_item(chars, at) {
        section.of_era |= matches!(chars[at], 'E' | 'R') && !has_digits(chars);
        section.items.push(item);
        next
    } else {
        section.items.push(Item::Text(chars[at].to_string()));
        at + 1
    }
}

/// The locale that the mark of the section names, or `workbook`.
fn locale_of(section: &Section, workbook: &Locale) -> Locale {
    section
        .locale
        .as_deref()
        .and_then(|lcid| Locale::from_lcid(u32::from_str_radix(lcid, 16).ok()?))
        .unwrap_or_else(|| workbook.clone())
}

/// Whether a section has a place for a digit, next to which the letters of an era are texts.
fn has_digits(chars: &[char]) -> bool {
    let (mut bracketed, mut quoted) = (false, false);
    chars.iter().any(|c| {
        match c {
            '[' => bracketed = true,
            ']' => bracketed = false,
            '"' => quoted = !quoted,
            _ => return !bracketed && !quoted && matches!(c, '0' | '#' | '?'),
        }
        false
    })
}

fn date_item(chars: &[char], at: usize) -> Option<(Item, usize)> {
    let count = letters(chars, at);
    let long = count >= 2;
    let item = match chars[at] {
        'Y' => Item::Year(count >= 3),
        // The year of an era, which has the element of a year in the calendar of the section.
        'E' if !has_digits(chars) => Item::Year(long),
        'R' if count == 1 && !has_digits(chars) => Item::Year(true),
        'M' => match count {
            1 | 2 => Item::Month {
                long: count == 2,
                textual: false,
            },
            // ODS has no first letter of a month (`MMMMM`): the office writes its short name.
            3 | 5 => Item::Month {
                long: false,
                textual: true,
            },
            _ => Item::Month {
                long: true,
                textual: true,
            },
        },
        'D' => match count {
            1 | 2 => Item::Day(count == 2),
            _ => Item::DayOfWeek(count >= 4),
        },
        'N' => Item::DayOfWeek(count >= 3),
        'G' => Item::Era(count >= 3),
        'Q' => Item::Quarter(long),
        'W' => Item::Week,
        'H' => Item::Hours {
            long,
            elapsed: false,
        },
        'S' => {
            let mut next = at + count;
            let mut decimals = 0;
            if chars.get(next) == Some(&'.') {
                let zeros = chars[next + 1..].iter().take_while(|c| **c == '0').count();
                if zeros > 0 {
                    decimals = zeros;
                    next += 1 + zeros;
                }
            }
            return Some((
                Item::Seconds {
                    long,
                    elapsed: false,
                    decimals,
                },
                next,
            ));
        }
        _ => return None,
    };
    Some((item, at + count))
}

fn bracket(inner: &str, section: &mut Section) {
    let upper = inner.to_ascii_uppercase();
    if color_of_mark(&upper).is_some() {
        section.color = Some(upper);
    } else if let Some(rest) = inner.strip_prefix('$') {
        match rest.rsplit_once('-') {
            Some(("", lcid)) => section.locale = Some(lcid.to_owned()),
            Some((symbol, lcid)) => section.items.push(Item::Currency {
                symbol: symbol.to_owned(),
                lcid: Some(lcid.to_owned()),
            }),
            None => section.items.push(Item::Currency {
                symbol: rest.to_owned(),
                lcid: None,
            }),
        }
    } else if let Some(calendar) = inner.strip_prefix('~') {
        section.calendar = Some(calendar.to_owned());
    } else if inner.starts_with(['>', '<', '=']) {
        section.condition = Some(inner.to_owned());
    } else if inner.starts_with("NatNum") {
        section.natural = true;
    } else {
        match upper.as_str() {
            "H" | "HH" => section.items.push(Item::Hours {
                long: upper == "HH",
                elapsed: true,
            }),
            "M" | "MM" => section.items.push(Item::Minutes {
                long: upper == "MM",
                elapsed: true,
            }),
            "S" | "SS" => section.items.push(Item::Seconds {
                long: upper == "SS",
                elapsed: true,
                decimals: 0,
            }),
            _ => {}
        }
    }
}

/// The `M` that follows an hour or precedes a second is a minute, not a month.
fn resolve_minutes(items: &mut [Item]) {
    for index in 0..items.len() {
        let Item::Month {
            long,
            textual: false,
        } = items[index]
        else {
            continue;
        };
        let after_hours = items[..index]
            .iter()
            .rev()
            .find(|item| !matches!(item, Item::Text(_) | Item::Blank(_)))
            .is_some_and(|item| matches!(item, Item::Hours { .. }));
        let before_seconds = items[index + 1..]
            .iter()
            .find(|item| !matches!(item, Item::Text(_) | Item::Blank(_)))
            .is_some_and(|item| matches!(item, Item::Seconds { .. }));
        if after_hours || before_seconds {
            items[index] = Item::Minutes {
                long,
                elapsed: false,
            };
        }
    }
}

/// Text between two runs of digits that have no point is embedded in the number.
fn embed(items: &mut Vec<Item>) {
    let mut index = 0;
    while index + 2 < items.len() {
        let joined = match (&items[index], &items[index + 1], &items[index + 2]) {
            (Item::Digits(first), Item::Text(text), Item::Digits(second))
                if first.decimals.is_none()
                    && first.exponent.is_none()
                    && second.exponent.is_none()
                    && !text.is_empty() =>
            {
                let places = i32::try_from(
                    second
                        .integer
                        .chars()
                        .filter(|c| is_placeholder(*c))
                        .count(),
                )
                .unwrap_or(0);
                let mut merged = first.clone();
                merged.integer.push_str(&second.integer);
                merged.decimals.clone_from(&second.decimals);
                merged.scale = second.scale;
                let mut shifted: Vec<(i32, String)> = first
                    .embedded
                    .iter()
                    .map(|(position, text)| (position + places, text.clone()))
                    .collect();
                shifted.push((places, text.clone()));
                shifted.extend(second.embedded.iter().cloned());
                merged.embedded = shifted;
                Some(merged)
            }
            (Item::Digits(first), Item::Text(text), Item::Digits(second))
                if first.decimals.as_deref() == Some("")
                    && first.exponent.is_none()
                    && second.decimals.is_none()
                    && second.exponent.is_none()
                    && !text.is_empty() =>
            {
                let mut merged = first.clone();
                merged.decimals = Some(second.integer.clone());
                merged.scale = second.scale;
                merged.embedded.push((-1, text.clone()));
                Some(merged)
            }
            _ => None,
        };
        if let Some(merged) = joined {
            items.splice(index..index + 3, [Item::Digits(merged)]);
        } else {
            index += 1;
        }
    }
}

fn merge_text(items: &mut Vec<Item>) {
    let mut merged: Vec<Item> = Vec::new();
    for item in items.drain(..) {
        match (merged.last_mut(), item) {
            (Some(Item::Text(last)), Item::Text(next)) => last.push_str(&next),
            (_, item) => merged.push(item),
        }
    }
    *items = merged;
}

fn escape(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

fn digits_element(digits: &Digits, scientific: bool) -> String {
    let integer: &str = &digits.integer;
    let zeros = integer.chars().filter(|c| *c == '0').count();
    let blank = integer.chars().filter(|c| *c == '?').count();
    let minimum = if zeros == 0 && blank == 0 {
        0
    } else if zeros == 0 {
        1
    } else {
        zeros + blank
    };
    let mut out = String::from(if scientific {
        "<number:scientific-number"
    } else {
        "<number:number"
    });
    if digits.general {
        out.push_str(r#" number:min-integer-digits="1"/>"#);
        return out;
    }
    if let Some(decimals) = &digits.decimals {
        let required = decimals.chars().filter(|c| *c == '0').count();
        let _ = write!(
            out,
            r#" number:decimal-places="{}" number:min-decimal-places="{required}""#,
            decimals.chars().count()
        );
        if decimals.contains('?') {
            out.push_str(r#" number:decimal-replacement=" ""#);
        } else if decimals.contains('#') {
            out.push_str(r#" number:decimal-replacement="""#);
        }
    } else {
        out.push_str(r#" number:decimal-places="0" number:min-decimal-places="0""#);
    }
    let _ = write!(out, r#" number:min-integer-digits="{minimum}""#);
    if blank > 0 {
        let _ = write!(out, r#" loext:max-blank-integer-digits="{blank}""#);
    }
    if integer.contains(',') {
        out.push_str(r#" number:grouping="true""#);
    }
    if digits.scale > 0 {
        let _ = write!(
            out,
            r#" number:display-factor="{}""#,
            1000_u64.pow(digits.scale)
        );
    }
    if let Some((forced, count)) = digits.exponent {
        let interval = integer
            .chars()
            .filter(|c| is_placeholder(*c))
            .count()
            .max(1);
        let _ = write!(
            out,
            r#" number:min-exponent-digits="{count}" number:exponent-interval="{interval}""#
        );
        if forced {
            out.push_str(r#" number:forced-exponent-sign="true""#);
        }
    }
    if digits.embedded.is_empty() {
        out.push_str("/>");
    } else {
        out.push('>');
        for (position, text) in &digits.embedded {
            let _ = write!(
                out,
                r#"<number:embedded-text number:position="{position}">{}</number:embedded-text>"#,
                escape(text)
            );
        }
        out.push_str(if scientific {
            "</number:scientific-number>"
        } else {
            "</number:number>"
        });
    }
    out
}

fn language_of(lcid: &str) -> Option<(&'static str, Option<&'static str>)> {
    let id = u32::from_str_radix(lcid, 16).ok()?;
    match Locale::from_lcid(id) {
        Some(locale) => Some((locale.language(), Some(locale.country()))),
        None => Locale::language_of_lcid(id),
    }
}

/// What a section formats, from its items.
fn kind_of(section: &Section) -> &'static str {
    let mut date = false;
    let mut time = false;
    let mut percent = false;
    let mut currency = false;
    let mut text = false;
    let mut boolean = false;
    for item in &section.items {
        match item {
            Item::Year(_)
            | Item::Month { .. }
            | Item::Day(_)
            | Item::DayOfWeek(_)
            | Item::Era(_)
            | Item::Quarter(_)
            | Item::Week => date = true,
            Item::Hours { .. } | Item::Minutes { .. } | Item::Seconds { .. } | Item::AmPm => {
                time = true;
            }
            Item::Percent => percent = true,
            Item::Currency { .. } => currency = true,
            Item::TextContent => text = true,
            Item::Boolean => boolean = true,
            _ => {}
        }
    }
    let numeric = section
        .items
        .iter()
        .any(|item| matches!(item, Item::Digits(_) | Item::Fraction { .. }));
    if boolean {
        "boolean-style"
    } else if date {
        "date-style"
    } else if time {
        "time-style"
    } else if currency {
        "currency-style"
    } else if percent {
        "percentage-style"
    } else if text && !numeric {
        "text-style"
    } else {
        "number-style"
    }
}

/// Writes the element of an item that is not a date or a time, and says whether it is one.
fn other_xml(out: &mut String, item: &Item) -> bool {
    match item {
        Item::Digits(digits) => out.push_str(&digits_element(digits, digits.exponent.is_some())),
        Item::Text(text) => {
            let _ = write!(out, "<number:text>{}</number:text>", escape(text));
        }
        Item::Blank(character) => {
            let _ = write!(
                out,
                r#"<number:text loext:blank-width-char="{}"> </number:text>"#,
                escape(&character.to_string())
            );
        }
        Item::Fill(character) => {
            let _ = write!(
                out,
                "<number:fill-character>{}</number:fill-character>",
                escape(&character.to_string())
            );
        }
        Item::Percent => out.push_str("<number:text>%</number:text>"),
        Item::TextContent => out.push_str("<number:text-content/>"),
        Item::Boolean => out.push_str("<number:boolean/>"),
        Item::Currency { symbol, lcid } => {
            out.push_str("<number:currency-symbol");
            if let Some((language, country)) = lcid.as_deref().and_then(language_of) {
                let _ = write!(out, r#" number:language="{language}""#);
                if let Some(country) = country {
                    let _ = write!(out, r#" number:country="{country}""#);
                }
            }
            if symbol.is_empty() {
                out.push_str("/>");
            } else {
                let _ = write!(out, ">{}</number:currency-symbol>", escape(symbol));
            }
        }
        Item::Fraction {
            integer,
            numerator,
            denominator,
        } => {
            out.push_str("<number:fraction");
            if let Some(integer) = integer {
                let _ = write!(out, r#" number:min-integer-digits="{integer}""#);
            }
            let _ = write!(
                out,
                r#" number:min-numerator-digits="{numerator}" loext:max-numerator-digits="{numerator}""#
            );
            match denominator {
                Denominator::Places(places) => {
                    let _ = write!(
                        out,
                        r#" number:min-denominator-digits="{places}" number:max-denominator-value="{}""#,
                        10_u64.pow(u32::try_from(*places).unwrap_or(1)) - 1
                    );
                }
                Denominator::Fixed(value) => {
                    let _ = write!(out, r#" number:denominator-value="{value}""#);
                }
            }
            out.push_str("/>");
        }
        _ => return false,
    }
    true
}

/// Writes the element of a date or a time item.
fn date_xml(out: &mut String, item: &Item, calendar: &str, section: &Section) {
    match item {
        Item::Year(long) => {
            let _ = write!(
                out,
                "<number:year{}{calendar}/>",
                if *long { r#" number:style="long""# } else { "" }
            );
        }
        Item::Month { long, textual } => {
            let _ = write!(
                out,
                "<number:month{}{}{calendar}/>",
                if *long { r#" number:style="long""# } else { "" },
                if *textual {
                    r#" number:textual="true""#
                } else {
                    ""
                }
            );
        }
        Item::Day(long) => {
            let _ = write!(
                out,
                "<number:day{}{calendar}/>",
                if *long { r#" number:style="long""# } else { "" }
            );
        }
        Item::DayOfWeek(long) => {
            let _ = write!(
                out,
                "<number:day-of-week{}{calendar}/>",
                if *long { r#" number:style="long""# } else { "" }
            );
        }
        Item::Era(long) => {
            let _ = write!(
                out,
                "<number:era{}{calendar}/>",
                if *long { r#" number:style="long""# } else { "" }
            );
        }
        Item::Quarter(long) => {
            let _ = write!(
                out,
                "<number:quarter{}/>",
                if *long { r#" number:style="long""# } else { "" }
            );
        }
        Item::Week => out.push_str("<number:week-of-year/>"),
        Item::Hours { long, .. } => {
            // The long time of the system has the hours with two digits.
            let long = *long || section.locale.as_deref() == Some("F400");
            let _ = write!(
                out,
                "<number:hours{}/>",
                if long { r#" number:style="long""# } else { "" }
            );
        }
        Item::Minutes { long, .. } => {
            let _ = write!(
                out,
                "<number:minutes{}/>",
                if *long { r#" number:style="long""# } else { "" }
            );
        }
        Item::Seconds { long, decimals, .. } => {
            let _ = write!(
                out,
                "<number:seconds{}{}/>",
                if *long { r#" number:style="long""# } else { "" },
                if *decimals > 0 {
                    format!(r#" number:decimal-places="{decimals}""#)
                } else {
                    String::new()
                }
            );
        }
        Item::AmPm => out.push_str("<number:am-pm/>"),
        _ => {}
    }
}

/// The attributes that open a style named `name`, and the elements of its section.
fn style_element(
    name: &str,
    section: &Section,
    volatile: bool,
    maps: &[(String, String)],
) -> String {
    let kind = kind_of(section);
    let mut out = format!(r#"<number:{kind} style:name="{name}""#);
    if volatile {
        out.push_str(r#" style:volatile="true""#);
    }
    let (language, country) = section
        .locale
        .as_deref()
        .and_then(language_of)
        .unwrap_or(("en", Some("US")));
    let _ = write!(out, r#" number:language="{language}""#);
    if let Some(country) = country {
        let _ = write!(out, r#" number:country="{country}""#);
    }
    if matches!(section.locale.as_deref(), Some("F800" | "F400")) {
        out.push_str(r#" number:automatic-order="true" number:format-source="language""#);
    }
    if section.natural {
        out.push_str(
            r#" number:transliteration-format="1" number:transliteration-language="en" number:transliteration-country="US" number:transliteration-style="short""#,
        );
    }
    if kind == "time-style"
        && section.items.iter().any(|item| {
            matches!(
                item,
                Item::Hours { elapsed: true, .. }
                    | Item::Minutes { elapsed: true, .. }
                    | Item::Seconds { elapsed: true, .. }
            )
        })
    {
        out.push_str(r#" number:truncate-on-overflow="false""#);
    }
    out.push('>');
    if let Some(hex) = section.color.as_deref().and_then(color_of_mark) {
        let _ = write!(out, r#"<style:text-properties fo:color="{hex}"/>"#);
    }
    let calendar = section
        .calendar
        .as_ref()
        .map(|calendar| format!(r#" number:calendar="{calendar}""#))
        .unwrap_or_default();
    for item in &section.items {
        if !other_xml(&mut out, item) {
            date_xml(&mut out, item, &calendar, section);
        }
    }
    for (condition, apply) in maps {
        let _ = write!(
            out,
            r#"<style:map style:condition="{}" style:apply-style-name="{apply}"/>"#,
            escape(condition)
        );
    }
    let _ = write!(out, "</number:{kind}>");
    out
}

/// The condition of a bracket mark as ODS writes it: `[>100]` is `value()>100`.
fn condition_text(mark: &str) -> String {
    format!("value(){mark}")
}

/// The elements of the number styles that make the format `code`, the first named `name`, or
/// `None` for `General`, which has none. `locale` is that of the workbook.
pub(crate) fn render(name: &str, code: &str, locale: &Locale) -> Option<String> {
    if code == "General" {
        return None;
    }
    let sections: Vec<Section> = split_sections(code)
        .iter()
        .map(|text| {
            let mut section = lex(text, locale);
            // The year of an era is that of the second calendar of the locale: the Jewish one
            // in `en_US`, and none in the other locales of English and Spanish.
            let of = locale_of(&section, locale);
            if section.of_era
                && section.calendar.is_none()
                && (of.language(), of.country()) == ("en", "US")
            {
                section.calendar = Some("jewish".to_owned());
            }
            section
        })
        .collect();
    let count = sections.len();
    let mut out = String::new();
    let mut maps = Vec::new();
    for (index, section) in sections.iter().enumerate().take(count - 1) {
        let part = format!("{name}P{index}");
        let condition = match (&section.condition, count, index) {
            (Some(mark), _, _) => condition_text(mark),
            (None, 2, 0) => "value()>=0".to_owned(),
            (None, _, 0) => "value()>0".to_owned(),
            (None, _, 1) => "value()<0".to_owned(),
            (None, _, _) => "value()=0".to_owned(),
        };
        out.push_str(&style_element(&part, section, true, &[]));
        maps.push((condition, part));
    }
    let last = sections.last()?;
    // The sections are written before the style that maps them.
    let main = style_element(name, last, false, &maps);
    out.push_str(&main);
    Some(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_first_letter_of_a_month_and_the_short_am_pm_are_written_as_the_office_does() {
        let month = render("N1", "MMMMM", &Locale::en_us()).expect("a style");
        assert!(
            month.contains(r#"<number:month number:textual="true"/>"#),
            "{month}"
        );
        let time = render("N2", "H:MM A/P", &Locale::en_us()).expect("a style");
        assert!(
            time.contains("<number:am-pm/>") && !time.contains("A/P"),
            "{time}"
        );
    }

    #[test]
    fn the_long_day_with_its_separator_is_written_with_that_of_the_locale() {
        let colombian = Locale::from_tag("es-CO").expect("a locale");
        let own = render("N1", "NNNND", &colombian).expect("a style");
        let named = render("N2", "[$-C0A]NNNND", &colombian).expect("a style");
        assert!(own.contains("<number:text> </number:text>"), "{own}");
        assert!(named.contains("<number:text>, </number:text>"), "{named}");
    }

    #[test]
    fn the_year_of_an_era_is_in_the_jewish_calendar_only_in_english_of_the_united_states() {
        let american = Locale::en_us();
        let spanish = Locale::from_tag("es-ES").expect("a locale");
        let jewish = r#"<number:year number:calendar="jewish"/>"#;
        let plain = "<number:year/>";
        for (code, locale, year) in [
            ("E", &american, jewish),
            ("E", &spanish, plain),
            ("[$-409]E", &spanish, jewish),
            ("[$-C0A]E", &american, plain),
        ] {
            let style = render("N1", code, locale).expect("a style");
            assert!(style.contains(year), "{code}: {style}");
        }
    }

    #[test]
    fn the_letters_of_an_era_next_to_a_digit_are_texts() {
        let style = render("N1", "#,##0 EUR", &Locale::en_us()).expect("a style");
        assert!(!style.contains("number:year"), "{style}");
    }
}
