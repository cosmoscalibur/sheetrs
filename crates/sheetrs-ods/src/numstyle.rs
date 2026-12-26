//! The number formats and cell styles of an ODS, and the number format code that `LibreOffice`
//! shows for each cell style.

use std::collections::HashMap;
use std::fmt::Write as _;
use std::io::BufRead;

use quick_xml::escape::resolve_xml_entity;
use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, XmlVersion};
use sheetrs_core::{CellProtection, ConditionalStyle, Locale, Rgb};

/// How deep the chain of parent styles of a cell style is followed.
const MAX_PARENTS: usize = 32;
/// How many sections a number format has at most; a style that maps more is cut there.
const MAX_SECTIONS: usize = 4;

/// What a number style formats.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
enum Kind {
    #[default]
    Number,
    Currency,
    Percentage,
    Date,
    Time,
    Boolean,
    Text,
}

/// A part of a number style.
#[derive(Debug, Clone, PartialEq)]
enum Part {
    Number(Digits),
    Scientific {
        digits: Digits,
        exponent_digits: u32,
        forced_sign: bool,
        interval: u32,
    },
    Fraction {
        integer: Option<u32>,
        numerator: u32,
        denominator: u32,
        fixed: Option<u32>,
    },
    Text {
        content: String,
        blank: Option<String>,
    },
    Fill(String),
    TextContent,
    Currency {
        symbol: String,
        language: Option<String>,
        country: Option<String>,
    },
    Day(bool),
    DayOfWeek(bool),
    Month {
        long: bool,
        textual: bool,
    },
    Year(bool),
    Era(bool),
    Quarter(bool),
    Week,
    Hours(bool),
    Minutes(bool),
    Seconds {
        long: bool,
        decimals: u32,
    },
    AmPm,
    Boolean,
}

/// The digits of a number part.
#[derive(Debug, Clone, PartialEq)]
struct Digits {
    /// The places after the point, when the style says: `None` is `General`.
    decimals: Option<u32>,
    min_decimals: u32,
    min_integer: u32,
    grouping: bool,
    /// How many thousands the number is divided by (a power of 1000).
    factor: u32,
    /// How many of the places of the integer part that show are blank when the digit is zero.
    blank_integer: u32,
    /// The text that stands for the places after the point that have no digit.
    replacement: Option<String>,
    /// The texts inside the digits, each with the position it is at.
    embedded: Vec<(i32, String)>,
}

/// A number style: its parts, the sections it maps to, and what applies to all of them.
#[derive(Debug, Clone, Default)]
struct DataStyle {
    kind: Kind,
    language: Option<String>,
    country: Option<String>,
    parts: Vec<Part>,
    /// The condition and the style of each section before this style's own, which is the last.
    maps: Vec<(String, String)>,
    color: Option<String>,
    /// Whether hours, minutes and seconds count past their usual end (`[H]`).
    elapsed: bool,
    /// The calendar that the dates of the style are in, when it is not the Gregorian one.
    calendar: Option<String>,
    /// The `number:transliteration-format` of the style.
    transliteration: Option<String>,
    /// Whether the style is the format of the system (`number:format-source="language"`) with its
    /// elements in the order of the locale (`number:automatic-order`).
    system: bool,
}

/// A cell style: the number style it names, the style it extends and the `style:cell-protect` of
/// its cell properties.
#[derive(Debug, Clone, Default)]
struct CellStyle {
    data: Option<String>,
    parent: Option<String>,
    protect: Option<String>,
    /// The color of the text that its text properties say.
    font_color: Option<Paint>,
    /// The background that its cell properties say.
    background: Option<Paint>,
}

/// A color that a style says: none (the automatic color of a text, a transparent background) or
/// one.
#[derive(Debug, Clone, Copy)]
enum Paint {
    Nothing,
    Color(Rgb),
}

impl Paint {
    fn color(self) -> Option<Rgb> {
        match self {
            Self::Nothing => None,
            Self::Color(color) => Some(color),
        }
    }
}

/// Reads into `style` its `style:cell-protect` and `fo:background-color` (`transparent` or a
/// color) of the `style:table-cell-properties` `tag`, or the `fo:color` of its
/// `style:text-properties`, where `style:use-window-font-color` `true` is the automatic color.
/// A color that is not `#` and six digits says nothing.
fn read_cell_properties(style: &mut CellStyle, local: &str, tag: &BytesStart<'_>) {
    if local == "table-cell-properties" {
        style.protect = attribute(tag, "cell-protect");
        if let Some(background) = attribute(tag, "background-color") {
            if background.trim() == "transparent" {
                style.background = Some(Paint::Nothing);
            } else if let Some(color) = parse_color(&background) {
                style.background = Some(Paint::Color(color));
            }
        }
    } else if attribute(tag, "use-window-font-color").as_deref() == Some("true") {
        style.font_color = Some(Paint::Nothing);
    } else if let Some(color) = attribute(tag, "color").as_deref().and_then(parse_color) {
        style.font_color = Some(Paint::Color(color));
    }
}

/// The name of the cell style that every cell style extends in the end.
pub(crate) const DEFAULT_STYLE: &str = "Default";

/// The color of a `fo:color` or `fo:background-color`: `#` and six hexadecimal digits.
fn parse_color(text: &str) -> Option<Rgb> {
    let digits = text.trim().strip_prefix('#')?;
    if digits.len() != 6 {
        return None;
    }
    u32::from_str_radix(digits, 16).ok().map(Rgb)
}

/// The protection that a `style:cell-protect` gives: a list of `protected`, `formula-hidden` and
/// `hidden-and-protected`, or `none`.
fn parse_cell_protect(protect: &str) -> CellProtection {
    let words = || protect.split_ascii_whitespace();
    CellProtection {
        locked: words().any(|word| matches!(word, "protected" | "hidden-and-protected")),
        formula_hidden: words()
            .any(|word| matches!(word, "formula-hidden" | "hidden-and-protected")),
    }
}

/// The number styles and cell styles of a document.
#[derive(Debug, Default)]
pub(crate) struct NumberStyles {
    data: HashMap<String, DataStyle>,
    cells: HashMap<String, CellStyle>,
    /// The name of each cell style that has a display name, by that name.
    displayed: HashMap<String, String>,
    /// The cell style whose element is open, which the cell properties that follow belong to.
    open_cell: Option<String>,
}

fn attribute(tag: &BytesStart<'_>, name: &str) -> Option<String> {
    tag.attributes()
        .with_checks(false)
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == name)
        .and_then(|attribute| {
            attribute
                .normalized_value(XmlVersion::Implicit1_0)
                .ok()
                .map(std::borrow::Cow::into_owned)
        })
}

/// Where the text being read goes: a part, and in a number the text embedded in it.
type Target = (usize, Option<usize>);

/// Adds `value` to the text of the part that the text being read belongs to.
fn append(current: &mut Option<(String, DataStyle)>, at: Option<Target>, value: &str) {
    let Some(((index, inner), (_, style))) = at.zip(current.as_mut()) else {
        return;
    };
    let Some(part) = style.parts.get_mut(index) else {
        return;
    };
    match (part, inner) {
        (Part::Number(digits) | Part::Scientific { digits, .. }, Some(embedded)) => {
            if let Some((_, text)) = digits.embedded.get_mut(embedded) {
                text.push_str(value);
            }
        }
        (Part::Text { content, .. }, None) => content.push_str(value),
        (Part::Fill(text), None) => text.push_str(value),
        (Part::Currency { symbol, .. }, None) => symbol.push_str(value),
        _ => {}
    }
}

fn number(tag: &BytesStart<'_>, name: &str) -> Option<u32> {
    attribute(tag, name).and_then(|text| text.trim().parse().ok())
}

fn flag(tag: &BytesStart<'_>, name: &str) -> bool {
    attribute(tag, name).as_deref() == Some("true")
}

fn long(tag: &BytesStart<'_>) -> bool {
    attribute(tag, "style").as_deref() == Some("long")
}

fn digits(tag: &BytesStart<'_>) -> Digits {
    let factor = number(tag, "display-factor").unwrap_or(1);
    Digits {
        decimals: number(tag, "decimal-places"),
        min_decimals: number(tag, "min-decimal-places").unwrap_or_else(|| {
            // A style that gives the places and not how many are required requires all of them.
            number(tag, "decimal-places").unwrap_or(0)
        }),
        min_integer: number(tag, "min-integer-digits").unwrap_or(1),
        grouping: flag(tag, "grouping"),
        factor,
        blank_integer: number(tag, "max-blank-integer-digits").unwrap_or(0),
        replacement: attribute(tag, "decimal-replacement"),
        embedded: Vec::new(),
    }
}

/// The part that the element `name` with the attributes of `tag` is, when it is one.
fn part_of(name: &str, tag: &BytesStart<'_>) -> Option<Part> {
    Some(match name {
        "number" => Part::Number(digits(tag)),
        "scientific-number" => Part::Scientific {
            digits: digits(tag),
            exponent_digits: number(tag, "min-exponent-digits").unwrap_or(1),
            forced_sign: flag(tag, "forced-exponent-sign"),
            interval: number(tag, "exponent-interval").unwrap_or(1),
        },
        "fraction" => Part::Fraction {
            integer: number(tag, "min-integer-digits"),
            numerator: number(tag, "min-numerator-digits").unwrap_or(1),
            denominator: number(tag, "min-denominator-digits").unwrap_or(1),
            fixed: number(tag, "denominator-value"),
        },
        "fill-character" => Part::Fill(String::new()),
        "text-content" => Part::TextContent,
        "currency-symbol" => Part::Currency {
            symbol: String::new(),
            language: attribute(tag, "language"),
            country: attribute(tag, "country"),
        },
        "day" => Part::Day(long(tag)),
        "day-of-week" => Part::DayOfWeek(long(tag)),
        "month" => Part::Month {
            long: long(tag),
            textual: flag(tag, "textual"),
        },
        "year" => Part::Year(long(tag)),
        "era" => Part::Era(long(tag)),
        "quarter" => Part::Quarter(long(tag)),
        "week-of-year" => Part::Week,
        "hours" => Part::Hours(long(tag)),
        "minutes" => Part::Minutes(long(tag)),
        "seconds" => Part::Seconds {
            long: long(tag),
            decimals: number(tag, "decimal-places").unwrap_or(0),
        },
        "am-pm" => Part::AmPm,
        "boolean" => Part::Boolean,
        _ => return None,
    })
}

fn kind_of(name: &str) -> Option<Kind> {
    Some(match name {
        "number-style" => Kind::Number,
        "currency-style" => Kind::Currency,
        "percentage-style" => Kind::Percentage,
        "date-style" => Kind::Date,
        "time-style" => Kind::Time,
        "boolean-style" => Kind::Boolean,
        "text-style" => Kind::Text,
        _ => return None,
    })
}

/// The color names of `LibreOffice` formats, by the color they stand for.
const NAMED_COLORS: [(&str, &str); 9] = [
    ("#000000", "BLACK"),
    ("#0000ff", "BLUE"),
    ("#00ffff", "CYAN"),
    ("#00ff00", "GREEN"),
    ("#808080", "GREY"),
    ("#ff00ff", "MAGENTA"),
    ("#ff0000", "RED"),
    ("#ffffff", "WHITE"),
    ("#ffff00", "YELLOW"),
];

/// The colors of `[COLOR1]` to `[COLOR56]` in `LibreOffice`.
const PALETTE: [&str; 56] = [
    "#000000", "#111111", "#1c1c1c", "#333333", "#666666", "#808080", "#999999", "#b2b2b2",
    "#cccccc", "#dddddd", "#eeeeee", "#ffffff", "#ffff00", "#ffbf00", "#ff8000", "#ff4000",
    "#ff0000", "#bf0041", "#800080", "#55308d", "#2a6099", "#158466", "#00a933", "#81d41a",
    "#ffffd7", "#fff5ce", "#ffdbb6", "#ffd8ce", "#ffd7d7", "#f7d1d5", "#e0c2cd", "#dedce6",
    "#dee6ef", "#dee7e5", "#dde8cb", "#f6f9d4", "#ffffa6", "#ffe994", "#ffb66c", "#ffaa95",
    "#ffa6a6", "#ec9ba4", "#bf819e", "#b7b3ca", "#b4c7dc", "#b3cac7", "#afd095", "#e8f2a1",
    "#ffff6d", "#ffde59", "#ff972f", "#ff7b59", "#ff6d6d", "#e16173", "#a1467e", "#8e86ae",
];

/// The color that the mark `name` of a format, in upper case, stands for.
pub(crate) fn color_of_mark(name: &str) -> Option<&'static str> {
    if let Some(number) = name.strip_prefix("COLOR") {
        let number: usize = number.parse().ok()?;
        return PALETTE.get(number.checked_sub(1)?).copied();
    }
    let found = NAMED_COLORS.iter().find(|(_, known)| *known == name)?;
    Some(found.0)
}

/// The mark that `LibreOffice` gives the color `hex`: its name, or else its first number in the
/// palette.
fn mark_of_color(hex: &str) -> Option<String> {
    let named = NAMED_COLORS
        .iter()
        .find(|(known, _)| known.eq_ignore_ascii_case(hex));
    if let Some((_, name)) = named {
        return Some((*name).to_owned());
    }
    let place = PALETTE
        .iter()
        .position(|known| known.eq_ignore_ascii_case(hex))?;
    Some(format!("COLOR{}", place + 1))
}

/// The Windows language identifier of the locale, or of the language when `country` is `None`, in hexadecimal as
/// `[$-409]` has it.
fn language_id(language: &str, country: Option<&str>) -> Option<String> {
    Locale::lcid_of(language, country).map(|id| format!("{id:X}"))
}

/// What `text` stands for in a format code: the text itself when it is made of characters that
/// need no quotes, else between quotes.
fn literal(text: &str, kind: Kind) -> String {
    let bare = |c: char| match kind {
        Kind::Currency | Kind::Date => {
            matches!(c, '-' | '+' | '/' | ':' | ' ' | '(' | ')' | '%' | ',' | '.')
        }
        _ => matches!(c, '-' | '+' | '/' | ':' | ' ' | '(' | ')' | '%'),
    };
    if !text.is_empty() && text.chars().all(bare) {
        return text.to_owned();
    }
    quoted(text)
}

fn quoted(text: &str) -> String {
    let mut out = String::from("\"");
    for character in text.chars() {
        if character == '"' {
            out.push_str("\\\"");
        } else {
            out.push(character);
        }
    }
    out.push('"');
    out
}

/// The text of the part `Text`, with the blank that `blank` marks written as `_` and the
/// character, and the rest between quotes.
fn text_code(content: &str, blank: Option<&str>, kind: Kind) -> String {
    let Some(blank) = blank else {
        return literal(content, kind);
    };
    let mut characters = blank.chars();
    let Some(shown) = characters.next() else {
        return literal(content, kind);
    };
    let at: usize = characters.as_str().parse().unwrap_or(0);
    let before: String = content.chars().take(at).collect();
    let after: String = content.chars().skip(at + 1).collect();
    let mut out = String::new();
    if !before.is_empty() {
        out.push_str(&quoted(&before));
    }
    out.push('_');
    out.push(shown);
    if !after.is_empty() {
        out.push_str(&quoted(&after));
    }
    out
}

/// The places of the integer part of `digits`, with the commas of the groups and the texts
/// embedded in them.
fn integer_digits(digits: &Digits, scientific: bool) -> String {
    let minimum = digits.min_integer as usize;
    let grouping = digits.grouping && !scientific;
    let blank = digits.blank_integer as usize;
    let zeros = minimum.saturating_sub(blank);
    let shown = zeros + blank;
    let width = if grouping { shown.max(4) } else { shown.max(1) };
    let mut out = String::new();
    for place in (0..width).rev() {
        out.push(if place < zeros {
            '0'
        } else if place < shown {
            '?'
        } else {
            '#'
        });
        for (position, text) in &digits.embedded {
            if usize::try_from(*position).is_ok_and(|position| position == place && place > 0) {
                out.push_str(&quoted(text));
            }
        }
        if grouping && place > 0 && place % 3 == 0 {
            out.push(',');
        }
    }
    out
}

fn decimal_digits(digits: &Digits) -> String {
    let places = digits.decimals.unwrap_or(0) as usize;
    if places == 0 {
        return String::new();
    }
    let required = (digits.min_decimals as usize).min(places);
    let optional = if digits.replacement.as_deref() == Some(" ") {
        '?'
    } else {
        '#'
    };
    let mut out = String::from(".");
    for index in 0..places {
        for (position, text) in &digits.embedded {
            let at = -i64::from(*position) - 1;
            if *position < 0 && at == i64::try_from(index).unwrap_or(-1) {
                out.push_str(&quoted(text));
            }
        }
        out.push(if index < required { '0' } else { optional });
    }
    out
}

fn scaling(factor: u32) -> String {
    let mut commas = String::new();
    let mut rest = factor;
    while rest >= 1000 {
        commas.push(',');
        rest /= 1000;
    }
    commas
}

fn number_code(digits: &Digits) -> String {
    if digits.decimals.is_none() {
        return "General".to_owned();
    }
    format!(
        "{}{}{}",
        integer_digits(digits, false),
        decimal_digits(digits),
        scaling(digits.factor)
    )
}

fn scientific_code(
    digits: &Digits,
    exponent_digits: u32,
    forced_sign: bool,
    interval: u32,
) -> String {
    let minimum = digits.min_integer as usize;
    let places = (interval as usize).max(minimum);
    let integer = if places > minimum && interval > 1 {
        format!("{}{}", "#".repeat(places - minimum), "0".repeat(minimum))
    } else {
        integer_digits(digits, true)
    };
    format!(
        "{integer}{}E{}{}",
        decimal_digits(digits),
        if forced_sign { '+' } else { '-' },
        "0".repeat(exponent_digits as usize)
    )
}

fn fraction_code(
    integer: Option<u32>,
    numerator: u32,
    denominator: u32,
    fixed: Option<u32>,
) -> String {
    let mut out = String::new();
    match integer {
        Some(0) => out.push_str("#\" \""),
        Some(places) => {
            out.push_str(&"0".repeat(places as usize));
            out.push_str("\" \"");
        }
        None => {}
    }
    out.push_str(&"?".repeat(numerator as usize));
    out.push('/');
    match fixed {
        Some(value) => {
            let _ = write!(out, "{value}");
        }
        None => out.push_str(&"?".repeat(denominator as usize)),
    }
    out
}

impl DataStyle {
    /// The locale of the style, `en_US` without one, when it is one of English or Spanish with a
    /// table.
    fn english_or_spanish(&self) -> Option<Locale> {
        let language = self.language.as_deref().unwrap_or("en");
        let country = self.country.as_deref().unwrap_or("US");
        let locale = Locale::from_tag(&format!("{language}-{country}")).ok()?;
        matches!(locale.language(), "en" | "es").then_some(locale)
    }

    /// Whether `next` is what `NNNN` has after the long day of the week in the locale of the style.
    fn is_weekday_separator(&self, next: Option<&Part>) -> bool {
        let Some(Part::Text {
            content,
            blank: None,
        }) = next
        else {
            return false;
        };
        self.english_or_spanish()
            .is_some_and(|locale| content == locale.day_of_week_separator())
    }

    /// The code of the long date of the system, which the office takes from the locale whatever
    /// the texts and the order of the elements: for a style of the system with the long day of
    /// the week, day, name of the month and year, in a locale of English or Spanish. A style
    /// without a locale is that of `en_US`.
    fn system_long_date(&self) -> Option<&'static str> {
        let mut elements = [0_u32; 4];
        for part in &self.parts {
            let place = match part {
                Part::DayOfWeek(true) => 0,
                Part::Day(true) => 1,
                Part::Month {
                    long: true,
                    textual: true,
                } => 2,
                Part::Year(true) => 3,
                Part::Text { .. } => continue,
                _ => return None,
            };
            elements[place] += 1;
        }
        if !self.system || elements != [1; 4] {
            return None;
        }
        let locale = self.english_or_spanish()?;
        Some(match (locale.language(), locale.country()) {
            ("en", "US" | "CA") => "NNNNMMMM D, YYYY",
            ("en", _) => "NNNND MMMM YYYY",
            _ => r#"NNNND "de" MMMM "de" YYYY"#,
        })
    }

    /// The code of the parts of the style, without its section marks.
    fn body(&self) -> String {
        if let Some(code) = self.system_long_date() {
            return code.to_owned();
        }
        let mut out = String::new();
        let mut elapsed_open = self.elapsed;
        let mut parts = self.parts.iter().peekable();
        while let Some(part) = parts.next() {
            let elapsed = |letters: &str, out: &mut String, open: &mut bool| {
                if *open {
                    *open = false;
                    let _ = write!(out, "[{letters}]");
                } else {
                    out.push_str(letters);
                }
            };
            match part {
                Part::Number(digits) => out.push_str(&number_code(digits)),
                Part::Scientific {
                    digits,
                    exponent_digits,
                    forced_sign,
                    interval,
                } => out.push_str(&scientific_code(
                    digits,
                    *exponent_digits,
                    *forced_sign,
                    *interval,
                )),
                Part::Fraction {
                    integer,
                    numerator,
                    denominator,
                    fixed,
                } => out.push_str(&fraction_code(*integer, *numerator, *denominator, *fixed)),
                Part::Text { content, blank } if content.is_empty() && blank.is_none() => {
                    out.push_str("\"\"");
                }
                Part::Text { content, blank } => {
                    out.push_str(&text_code(content, blank.as_deref(), self.kind));
                }
                Part::Fill(fill) => {
                    out.push('*');
                    out.push_str(fill);
                }
                Part::TextContent => out.push('@'),
                Part::Currency {
                    symbol,
                    language,
                    country,
                } => out.push_str(&self.currency_code(
                    symbol,
                    language.as_deref(),
                    country.as_deref(),
                )),
                Part::Day(long) => out.push_str(if *long { "DD" } else { "D" }),
                Part::DayOfWeek(true) if self.is_weekday_separator(parts.peek().copied()) => {
                    parts.next();
                    out.push_str("NNNN");
                    // The office parts the day of the week from a keyword that follows it.
                    if parts
                        .peek()
                        .is_some_and(|next| !matches!(next, Part::Text { .. }))
                    {
                        out.push_str("\"\"");
                    }
                }
                Part::DayOfWeek(long) => out.push_str(if *long { "NNN" } else { "NN" }),
                Part::Month { long, textual } => out.push_str(match (textual, long) {
                    (true, true) => "MMMM",
                    (true, false) => "MMM",
                    (false, true) => "MM",
                    (false, false) => "M",
                }),
                Part::Year(long) => out.push_str(if *long { "YYYY" } else { "YY" }),
                Part::Era(long) => out.push_str(if *long { "GGG" } else { "G" }),
                Part::Quarter(long) => out.push_str(if *long { "QQ" } else { "Q" }),
                Part::Week => out.push_str("WW"),
                Part::Hours(long) => {
                    elapsed(if *long { "HH" } else { "H" }, &mut out, &mut elapsed_open);
                }
                Part::Minutes(long) => {
                    elapsed(if *long { "MM" } else { "M" }, &mut out, &mut elapsed_open);
                }
                Part::Seconds { long, decimals } => {
                    elapsed(if *long { "SS" } else { "S" }, &mut out, &mut elapsed_open);
                    if *decimals > 0 {
                        out.push('.');
                        out.push_str(&"0".repeat(*decimals as usize));
                    }
                }
                Part::AmPm => out.push_str("AM/PM"),
                Part::Boolean => out.push_str("BOOLEAN"),
            }
        }
        out
    }

    fn currency_code(&self, symbol: &str, language: Option<&str>, country: Option<&str>) -> String {
        if symbol.is_empty() {
            return self
                .language
                .as_deref()
                .zip(self.country.as_deref())
                .and_then(|(language, country)| {
                    Locale::from_tag(&format!("{language}-{country}")).ok()
                })
                .map_or_else(
                    || "$".to_owned(),
                    |locale| locale.currency_symbol().to_owned(),
                );
        }
        match language.and_then(|language| language_id(language, country)) {
            Some(id) => format!("[${symbol}-{id}]"),
            None => format!("[${symbol}]"),
        }
    }

    /// The marks before the code of a section: the system format, the transliteration and the
    /// color.
    fn marks(&self) -> String {
        let mut out = String::new();
        if let (Some(language), Some(country)) = (&self.language, &self.country)
            && let Some(id) = language_id(language, Some(country))
            && (language.as_str(), country.as_str()) != ("en", "US")
        {
            let _ = write!(out, "[$-{id}]");
        }
        if let Some(calendar) = &self.calendar {
            let _ = write!(out, "[~{calendar}]");
        }
        if self.transliteration.is_some() {
            out.push_str("[NatNum0]");
        }
        if let Some(name) = self.color.as_deref().and_then(mark_of_color) {
            let _ = write!(out, "[{name}]");
        }
        out
    }
}

/// What the condition of a map says as a mark of a section: `value()>100` is `[>100]`.
fn condition_mark(condition: &str) -> Option<String> {
    let test = condition.trim().strip_prefix("value()")?;
    Some(format!("[{}]", test.trim()))
}

/// Whether a section that has `condition` and is the `index`-th of `count` is given that
/// condition by its place, so that the code does not write it.
fn is_positional(condition: &str, index: usize, count: usize) -> bool {
    let Some(test) = condition.trim().strip_prefix("value()") else {
        return false;
    };
    let test: String = test.split_whitespace().collect();
    match (count, index) {
        (2, 0) => test == ">=0",
        (4, 2) => test == "=0",
        _ => false,
    }
}

impl NumberStyles {
    /// Reads the number styles and the cell styles of `source`, the part `styles.xml` or the
    /// automatic styles at the start of `content.xml`, and stops at the body of the document.
    pub(crate) fn read<R: BufRead>(&mut self, source: R) {
        let mut reader = Reader::from_reader(source);
        let mut buffer = Vec::new();
        let mut current: Option<(String, DataStyle)> = None;
        let mut text: Option<Target> = None;
        loop {
            buffer.clear();
            let Ok(event) = reader.read_event_into(&mut buffer) else {
                return;
            };
            let (tag, empty) = match &event {
                Event::Start(tag) => (Some(tag), false),
                Event::Empty(tag) => (Some(tag), true),
                _ => (None, false),
            };
            if let Some(tag) = tag {
                let local = tag.local_name().as_ref().to_owned();
                if local == "body" {
                    return;
                }
                self.element(&local, tag, &mut current, &mut text, empty);
            }
            match event {
                Event::Text(content) => {
                    let value = content.xml10_content().into_owned();
                    append(&mut current, text, &value);
                }
                Event::GeneralRef(reference) => {
                    let value = match reference.resolve_char_ref() {
                        Ok(Some(character)) => Some(character.to_string()),
                        _ => resolve_xml_entity(&reference.xml10_content()).map(str::to_owned),
                    };
                    if let Some(value) = value {
                        append(&mut current, text, &value);
                    }
                }
                Event::End(end) => {
                    let local = end.local_name();
                    let local = local.as_ref();
                    if local == "style" {
                        self.open_cell = None;
                    }
                    if kind_of(local).is_some()
                        && let Some((name, style)) = current.take()
                    {
                        self.data.entry(name).or_insert(style);
                    }
                    if matches!(
                        local,
                        "text" | "fill-character" | "currency-symbol" | "embedded-text"
                    ) {
                        text = None;
                    }
                }
                Event::Eof => return,
                _ => {}
            }
        }
    }

    fn element(
        &mut self,
        local: &str,
        tag: &BytesStart<'_>,
        current: &mut Option<(String, DataStyle)>,
        text: &mut Option<Target>,
        empty: bool,
    ) {
        if let Some(kind) = kind_of(local) {
            let style = DataStyle {
                kind,
                language: attribute(tag, "language"),
                country: attribute(tag, "country"),
                elapsed: attribute(tag, "truncate-on-overflow").as_deref() == Some("false"),
                calendar: None,
                transliteration: attribute(tag, "transliteration-format"),
                system: attribute(tag, "format-source").as_deref() == Some("language")
                    && flag(tag, "automatic-order"),
                ..DataStyle::default()
            };
            let name = attribute(tag, "name").unwrap_or_default();
            if empty {
                self.data.entry(name).or_insert(style);
            } else {
                *current = Some((name, style));
            }
            return;
        }
        if local == "style"
            && attribute(tag, "family").as_deref() == Some("table-cell")
            && let Some(name) = attribute(tag, "name")
        {
            if let Some(shown) = attribute(tag, "display-name") {
                self.displayed.entry(shown).or_insert_with(|| name.clone());
            }
            if !self.cells.contains_key(&name) {
                self.cells.insert(
                    name.clone(),
                    CellStyle {
                        data: attribute(tag, "data-style-name"),
                        parent: attribute(tag, "parent-style-name"),
                        ..CellStyle::default()
                    },
                );
                self.open_cell = (!empty).then_some(name);
            }
            return;
        }
        if matches!(local, "table-cell-properties" | "text-properties")
            && let Some(style) = self
                .open_cell
                .as_ref()
                .and_then(|name| self.cells.get_mut(name))
        {
            read_cell_properties(style, local, tag);
            return;
        }
        let Some((_, style)) = current.as_mut() else {
            return;
        };
        match local {
            "map" => {
                if let (Some(condition), Some(apply)) = (
                    attribute(tag, "condition"),
                    attribute(tag, "apply-style-name"),
                ) && style.maps.len() < MAX_SECTIONS
                {
                    style.maps.push((condition, apply));
                }
            }
            "text-properties" => {
                style.color = attribute(tag, "color");
            }
            "text" => {
                style.parts.push(Part::Text {
                    content: String::new(),
                    blank: attribute(tag, "blank-width-char"),
                });
                *text = (!empty).then(|| (style.parts.len() - 1, None));
            }
            "embedded-text" => {
                let part = style.parts.len().checked_sub(1);
                if let Some(Part::Number(digits) | Part::Scientific { digits, .. }) =
                    style.parts.last_mut()
                {
                    let position = attribute(tag, "position")
                        .and_then(|text| text.trim().parse::<i32>().ok())
                        .unwrap_or(0);
                    digits.embedded.push((position, String::new()));
                    *text = part
                        .filter(|_| !empty)
                        .map(|part| (part, Some(digits.embedded.len() - 1)));
                }
            }
            _ => {
                if let Some(calendar) = attribute(tag, "calendar") {
                    style.calendar = Some(calendar).filter(|name| name != "gregorian");
                }
                if let Some(part) = part_of(local, tag) {
                    style.parts.push(part);
                    *text = (!empty && matches!(local, "fill-character" | "currency-symbol"))
                        .then(|| (style.parts.len() - 1, None));
                }
            }
        }
    }

    /// The code of the number style `name`, with its sections.
    fn code(&self, name: &str, depth: usize) -> Option<String> {
        let style = self.data.get(name)?;
        if depth > 1 {
            return Some(style.marks() + &style.body());
        }
        let count = style.maps.len() + 1;
        let mut sections = Vec::new();
        for (index, (condition, apply)) in style.maps.iter().enumerate() {
            let section = self.code(apply, depth + 1)?;
            let mark = if is_positional(condition, index, count) {
                String::new()
            } else {
                condition_mark(condition).unwrap_or_default()
            };
            sections.push(insert_mark(&section, &mark));
        }
        sections.push(style.marks() + &style.body());
        Some(sections.join(";"))
    }

    /// The code of the number format of the cell style `name` (see
    /// [`NumberStyles::inherited`]). `None` when no style on the way names one, which is
    /// `General`.
    pub(crate) fn format_of(&self, name: &str) -> Option<String> {
        self.inherited(Some(name), |style| style.data.as_deref())
            .and_then(|data| self.code(data, 0))
    }

    /// The protection of the cell style `name`: the one its cell properties say, else that of the
    /// style it extends, else that of the default style.
    pub(crate) fn protection_of(&self, name: &str) -> CellProtection {
        self.inherited(Some(name), |style| style.protect.as_deref())
            .map_or_else(CellProtection::default, parse_cell_protect)
    }

    /// The first value that `pick` finds in the cell style `name`, the styles it extends and
    /// last the style `Default`, which every style extends; `None` when none says it. `name`
    /// `None` is a cell without a style.
    fn inherited<'a, T>(
        &'a self,
        name: Option<&str>,
        pick: impl Fn(&'a CellStyle) -> Option<T>,
    ) -> Option<T> {
        let mut next = name;
        for _ in 0..MAX_PARENTS {
            let Some(style) = next.and_then(|name| self.cells.get(name)) else {
                break;
            };
            if let Some(found) = pick(style) {
                return Some(found);
            }
            if next == Some(DEFAULT_STYLE) {
                return None;
            }
            next = style.parent.as_deref();
        }
        self.cells.get(DEFAULT_STYLE).and_then(pick)
    }

    /// The color of the text of the cell style `name` (see [`NumberStyles::inherited`]); `None`
    /// for the automatic color.
    pub(crate) fn font_color_of(&self, name: Option<&str>) -> Option<Rgb> {
        self.inherited(name, |style| style.font_color)
            .and_then(Paint::color)
    }

    /// The background of the cell style `name` (see [`NumberStyles::inherited`]); `None` for a
    /// transparent one.
    pub(crate) fn background_of(&self, name: Option<&str>) -> Option<Rgb> {
        self.inherited(name, |style| style.background)
            .and_then(Paint::color)
    }

    /// What the cell style that a conditional format names, by its name or its display name,
    /// gives a cell: its number format, color of the text and background, its own or those of
    /// the styles it extends.
    pub(crate) fn conditional_style(&self, name: &str) -> ConditionalStyle {
        let found = self.displayed.get(name).map_or(name, String::as_str);
        ConditionalStyle {
            name: name.into(),
            number_format: self.format_of(found).map(Into::into),
            font_color: self.font_color_of(Some(found)),
            background: self.background_of(Some(found)),
        }
    }

    /// The names of the cell styles.
    pub(crate) fn cell_style_names(&self) -> impl Iterator<Item = &str> {
        self.cells.keys().map(String::as_str)
    }
}

/// `mark` placed in `section` after the marks of locale, transliteration and color it starts
/// with.
fn insert_mark(section: &str, mark: &str) -> String {
    if mark.is_empty() {
        return section.to_owned();
    }
    let mut at = 0;
    while section[at..].starts_with('[') {
        let Some(end) = section[at..].find(']') else {
            break;
        };
        at += end + 1;
    }
    format!("{}{mark}{}", &section[..at], &section[at..])
}

#[cfg(test)]
mod tests {
    use super::*;

    fn styles(xml: &str) -> NumberStyles {
        let mut found = NumberStyles::default();
        found.read(xml.as_bytes());
        found
    }

    const SHEET: &str = r##"<doc xmlns:style="s" xmlns:number="n" xmlns:fo="f" xmlns:loext="l">
        <number:number-style style:name="N1"><number:number number:decimal-places="2" number:min-decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>
        <number:number-style style:name="N2P0" style:volatile="true"><number:number number:decimal-places="0" number:min-integer-digits="1"/><number:text loext:blank-width-char=")"> </number:text></number:number-style>
        <number:number-style style:name="N2"><style:text-properties fo:color="#ff0000"/><number:text>(</number:text><number:number number:decimal-places="0" number:min-integer-digits="1"/><number:text>)</number:text><style:map style:condition="value()&gt;=0" style:apply-style-name="N2P0"/></number:number-style>
        <number:date-style style:name="N3"><number:day number:style="long"/><number:text>.</number:text><number:month number:style="long"/><number:text>.</number:text><number:year number:style="long"/></number:date-style>
        <style:style style:name="ce1" style:family="table-cell" style:data-style-name="N1"/>
        <style:style style:name="ce2" style:family="table-cell" style:data-style-name="N2"/>
        <style:style style:name="ce3" style:family="table-cell" style:parent-style-name="ce1"/>
        <style:style style:name="ce4" style:family="table-cell" style:data-style-name="N3"/>
        <style:style style:name="ce5" style:family="table-cell"/>
    </doc>"##;

    #[test]
    fn cell_styles_give_the_format_codes_of_their_number_styles() {
        let found = styles(SHEET);
        assert_eq!(found.format_of("ce1").as_deref(), Some("#,##0.00"));
        assert_eq!(found.format_of("ce2").as_deref(), Some("0_);[RED](0)"));
        assert_eq!(found.format_of("ce4").as_deref(), Some("DD.MM.YYYY"));
    }

    #[test]
    fn a_cell_style_takes_the_number_style_of_its_parent() {
        assert_eq!(styles(SHEET).format_of("ce3").as_deref(), Some("#,##0.00"));
    }

    #[test]
    fn a_cell_style_without_a_number_style_has_no_format_code() {
        assert_eq!(styles(SHEET).format_of("ce5"), None);
    }

    #[test]
    fn a_missing_cell_style_has_no_format_code() {
        assert_eq!(styles(SHEET).format_of("missing"), None);
    }

    #[test]
    fn a_language_of_a_data_style_is_marked_but_en_us() {
        let found = styles(
            r#"<doc xmlns:style="s" xmlns:number="n">
            <number:number-style style:name="Es"><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/><number:text>.</number:text></number:number-style>
            <number:date-style style:name="De" number:language="de" number:country="DE"><number:day number:style="long"/></number:date-style>
            <number:date-style style:name="Us" number:language="en" number:country="US"><number:day number:style="long"/></number:date-style>
            <number:date-style style:name="Co" number:language="es" number:country="CO"><number:day number:style="long"/></number:date-style>
            <style:style style:name="c1" style:family="table-cell" style:data-style-name="De"/>
            <style:style style:name="c2" style:family="table-cell" style:data-style-name="Us"/>
            <style:style style:name="c3" style:family="table-cell" style:data-style-name="Co"/>
        </doc>"#,
        );
        assert_eq!(found.format_of("c1").as_deref(), Some("[$-407]DD"));
        assert_eq!(found.format_of("c2").as_deref(), Some("DD"));
        assert_eq!(found.format_of("c3").as_deref(), Some("[$-240A]DD"));
    }

    /// The codes are those the office gives for the same styles.
    #[test]
    fn the_long_date_of_the_system_is_the_pattern_of_its_locale() {
        let style = |name: &str, locale: &str| {
            format!(
                r#"<number:date-style style:name="{name}" number:automatic-order="true" number:format-source="language"{locale}><number:day-of-week number:style="long"/><number:text>, </number:text><number:month number:style="long" number:textual="true"/><number:text> </number:text><number:day number:style="long"/><number:text>, </number:text><number:year number:style="long"/></number:date-style>"#
            )
        };
        let found = styles(
            &[
                r#"<doc xmlns:style="s" xmlns:number="n">"#.to_owned(),
                style("Plain", ""),
                style("Co", r#" number:language="es" number:country="CO""#),
                style("Gb", r#" number:language="en" number:country="GB""#),
                "</doc>".to_owned(),
            ]
            .concat(),
        );
        for (name, code) in [
            ("Plain", "NNNNMMMM D, YYYY"),
            ("Co", r#"[$-240A]NNNND "de" MMMM "de" YYYY"#),
            ("Gb", "[$-809]NNNND MMMM YYYY"),
        ] {
            assert_eq!(found.code(name, 0).as_deref(), Some(code), "{name}");
        }
    }

    /// The codes are those the office gives for the same styles.
    #[test]
    fn a_long_day_followed_by_the_separator_of_its_locale_is_nnnn() {
        let style = |name: &str, country: &str, after: &str| {
            format!(
                r#"<number:date-style style:name="{name}" number:language="es" number:country="{country}"><number:day-of-week number:style="long"/><number:text>{after}</number:text><number:day/></number:date-style>"#
            )
        };
        let found = styles(
            &[
                r#"<doc xmlns:style="s" xmlns:number="n">"#.to_owned(),
                style("Own", "CO", " "),
                style("Other", "CO", ", "),
                "</doc>".to_owned(),
            ]
            .concat(),
        );
        assert_eq!(found.code("Own", 0).as_deref(), Some(r#"[$-240A]NNNN""D"#));
        assert_eq!(found.code("Other", 0).as_deref(), Some("[$-240A]NNN, D"));
    }
}
