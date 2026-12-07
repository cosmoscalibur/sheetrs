//! What `CELL("format")`, `CELL("color")` and `CELL("parentheses")` say of a number format code,
//! as the office calculates them from the code of the cell.

use crate::format::split_sections;

/// The codes of the standard date and time formats of `en-US` that the office names with a
/// letter and a digit, and that name: the same code written in another way is `G`.
const DATE_NAMES: [(&str, &str); 18] = [
    ("M/D/YY", "D1"),
    ("MM/DD/YYYY", "D1"),
    ("MM/DD/YY", "D1"),
    ("MMM D, YY", "D1"),
    ("MMM D, YYYY", "D1"),
    ("MMMM D, YYYY", "D1"),
    ("D. MMM. YYYY", "D1"),
    ("D. MMMM YYYY", "D1"),
    ("MMM DD", "D2"),
    ("MM/YY", "D3"),
    ("MM/DD/YY HH:MM AM/PM", "D4"),
    ("MM/DD/YYYY HH:MM:SS", "D4"),
    ("MM/DD/YYYY HH:MM AM/PM", "D4"),
    ("MM-DD", "D5"),
    ("HH:MM:SS AM/PM", "D6"),
    ("HH:MM AM/PM", "D7"),
    ("HH:MM:SS", "D8"),
    ("HH:MM", "D9"),
];

/// What a section of a format writes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Kind {
    Empty,
    /// Only text between quotes or marks, with no place for a digit.
    Literal,
    Text,
    Date,
    Fraction,
    Percent,
    Scientific,
    Currency,
    Number,
}

/// What a section of a format has in it that tells what it writes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Mark {
    Percent,
    Exponent,
    CurrencySymbol,
    BareDollar,
    Fraction,
    Date,
    Text,
    General,
}

#[derive(Debug, Default)]
pub(crate) struct Section {
    /// The places for digits after the decimal point, up to the exponent.
    pub(crate) decimals: usize,
    places: usize,
    grouped: bool,
    color: bool,
    /// The commas after the last place for a digit, each of which divides the number by 1000.
    pub(crate) scale: usize,
    marks: Vec<Mark>,
}

impl Section {
    pub(crate) fn has(&self, mark: Mark) -> bool {
        self.marks.contains(&mark)
    }
}

/// Whether `name`, a bracket of a format, is the name of a color.
fn names_color(name: &str) -> bool {
    let lower = name.to_ascii_lowercase();
    matches!(
        lower.as_str(),
        "black" | "blue" | "cyan" | "green" | "magenta" | "red" | "white" | "yellow"
    ) || lower
        .strip_prefix("color")
        .is_some_and(|digits| !digits.is_empty() && digits.bytes().all(|b| b.is_ascii_digit()))
}

pub(crate) fn scan(text: &str) -> Section {
    let characters: Vec<char> = text.chars().collect();
    let mut found = Section::default();
    let mut commas = 0;
    let mut at = 0;
    let mut seen_point = false;
    let mut previous_place = false;
    let mut pending_group = false;
    while at < characters.len() {
        let character = characters[at];
        at += 1;
        let after_place = std::mem::take(&mut previous_place);
        let after_group = std::mem::take(&mut pending_group);
        // The commas that follow a place and that no place follows are the scale; those that a place follows
        // group its digits.
        if character == ',' && (after_place || commas > 0) {
            commas += 1;
        } else if matches!(character, '0' | '#' | '?') {
            commas = 0;
        } else if commas > 0 {
            found.scale += std::mem::take(&mut commas);
        }
        match character {
            '"' => {
                while at < characters.len() && characters[at] != '"' {
                    at += 1;
                }
                at += 1;
            }
            '\\' | '_' | '*' => at += 1,
            '[' => {
                let start = at;
                while at < characters.len() && characters[at] != ']' {
                    at += 1;
                }
                let inside: String = characters[start..at].iter().collect();
                at += 1;
                if let Some(currency) = inside.strip_prefix('$') {
                    if !currency.starts_with('-') {
                        found.marks.push(Mark::CurrencySymbol);
                    }
                } else if names_color(&inside) {
                    found.color = true;
                } else if inside
                    .chars()
                    .all(|c| matches!(c.to_ascii_lowercase(), 'h' | 'm' | 's'))
                {
                    found.marks.push(Mark::Date);
                }
            }
            '0' | '#' | '?' => {
                found.places += 1;
                found.grouped |= after_group;
                if seen_point && !found.has(Mark::Exponent) {
                    found.decimals += 1;
                }
                previous_place = true;
            }
            '.' if !seen_point && !found.has(Mark::Exponent) => seen_point = true,
            ',' if after_place => pending_group = true,
            '/' if after_place
                && characters
                    .get(at)
                    .is_some_and(|next| matches!(next, '0'..='9' | '#' | '?')) =>
            {
                found.marks.push(Mark::Fraction);
            }
            '%' => found.marks.push(Mark::Percent),
            'E' | 'e'
                if found.places > 0
                    && characters
                        .get(at)
                        .is_some_and(|next| matches!(next, '+' | '-' | '0'..='9')) =>
            {
                found.marks.push(Mark::Exponent);
                if matches!(characters[at], '+' | '-') {
                    at += 1;
                }
            }
            '@' => found.marks.push(Mark::Text),
            '$' => found.marks.push(Mark::BareDollar),
            'G' | 'g'
                if characters[at - 1..]
                    .iter()
                    .take(7)
                    .collect::<String>()
                    .eq_ignore_ascii_case("general") =>
            {
                found.marks.push(Mark::General);
                at += 6;
            }
            other if matches!(other.to_ascii_lowercase(), 'd' | 'm' | 'y' | 'h' | 's') => {
                found.marks.push(Mark::Date);
            }
            _ => {}
        }
    }
    found.scale += commas;
    found
}

pub(crate) fn kind_of(text: &str, section: &Section) -> Kind {
    if text.trim().is_empty() {
        Kind::Empty
    } else if section.has(Mark::Text) {
        Kind::Text
    } else if section.has(Mark::Date) {
        Kind::Date
    } else if section.has(Mark::Fraction) {
        Kind::Fraction
    } else if section.has(Mark::CurrencySymbol) {
        Kind::Currency
    } else if section.has(Mark::Percent) {
        Kind::Percent
    } else if section.has(Mark::Exponent) {
        Kind::Scientific
    } else if section.has(Mark::BareDollar) {
        Kind::Currency
    } else if section.has(Mark::General) || section.places > 0 {
        Kind::Number
    } else {
        Kind::Literal
    }
}

/// What the office calls the number format `code`, which is the value of `CELL("format")` for a
/// cell that has it.
#[derive(Debug, PartialEq, Eq)]
pub(crate) struct Description {
    pub format: String,
    /// `CELL("color")`: the second section writes in a color.
    pub negative_color: bool,
    /// `CELL("parentheses")`: the code has an opening parenthesis.
    pub parentheses: bool,
}

/// Whether the sections of a format agree on what they write, except for a text in the last one and for
/// the ones left empty; a format whose sections do not agree is not of any kind.
pub(crate) fn sections_agree(kinds: &[Kind]) -> bool {
    (1..kinds.len().min(3)).all(|at| match kinds[at] {
        Kind::Empty => true,
        Kind::Text => kinds[at + 1..kinds.len().min(3)]
            .iter()
            .all(|later| *later == Kind::Empty),
        other => other == kinds[0],
    })
}

/// The description of the format `code`, as written in the grammar of the office (`en-US`).
pub(crate) fn describe(code: &str) -> Description {
    let texts = split_sections(code);
    let sections: Vec<Section> = texts.iter().map(|text| scan(text)).collect();
    let kinds: Vec<Kind> = texts
        .iter()
        .zip(&sections)
        .map(|(text, section)| kind_of(text, section))
        .collect();
    let negative_color = sections.get(1).is_some_and(|section| section.color);
    let parentheses = code.contains('(');
    let first = kinds[0];
    let agrees = sections_agree(&kinds);
    let section = &sections[0];
    let name = match first {
        Kind::Date if texts.len() == 1 => {
            let upper = texts[0].to_ascii_uppercase();
            DATE_NAMES
                .iter()
                .find(|(known, _)| *known == upper)
                .map(|(_, name)| (*name).to_owned())
        }
        Kind::Number | Kind::Percent | Kind::Scientific | Kind::Currency if agrees => {
            let letter = match first {
                Kind::Percent => "P",
                Kind::Scientific => "S",
                Kind::Currency => "C",
                _ if section.grouped => ",",
                _ => "F",
            };
            Some(format!("{letter}{}", section.decimals))
        }
        _ => None,
    };
    let mut format = name.unwrap_or_else(|| "G".to_owned());
    if negative_color {
        format.push('-');
    }
    if parentheses {
        format.push_str("()");
    }
    Description {
        format,
        negative_color,
        parentheses,
    }
}
