//! Numbers written with a number format, as `TEXT` and `DOLLAR` write them.

use sheetrs_core::{Locale, ValueRef};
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
    /// The text written before and after `General`.
    around_general: (String, String),
    /// Whether the letter of the exponent is written in lower case, as the format has it.
    lower_exponent: bool,
}

/// Splits a format into its sections, leaving alone the `;` that are quoted, escaped or in
/// brackets.
pub(crate) fn split_sections(format: &str) -> Vec<String> {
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

/// The characters of a format that stand for the decimal point and for the separator of thousands.
#[derive(Debug, Clone, Copy)]
struct Marks {
    point: char,
    group: char,
    /// A second character that groups thousands.
    also: Option<char>,
}

impl Marks {
    const ENGLISH: Self = Self {
        point: '.',
        group: ',',
        also: None,
    };

    fn is_group(self, c: char) -> bool {
        c == self.group || self.also == Some(c)
    }
}

/// The codes that the oracle takes as written with the separators of English whatever the locale, because they are
/// the standard codes of the formats of numbers: they are not read with the separators of the locale.
const STANDARD_CODES: [&str; 10] = [
    "0", "0.00", "#,##0", "#,##0.00", "0%", "0.00%", "0.00E+00", "# ?/?", "# ??/??", "General",
];

/// The no-break space, which is how many locales write the separator of thousands.
const NO_BREAK_SPACE: char = '\u{a0}';

/// What a code of a format holds that decides how the oracle reads its separators in a locale whose characters are
/// not English's: the characters that are neither quoted nor between brackets, and the spaces and escapes that it
/// treats as characters that group thousands.
#[derive(Default)]
struct Spelling {
    /// A `,` that is not escaped, or the character that groups thousands written as it is.
    separator: bool,
    /// A space (or a no-break space) after a place for a digit, not before a currency in brackets.
    space: bool,
    /// A space that begins a section, before or after its conditions and colors, or an escaped space (after a
    /// place for a digit or at the start) or an escaped hyphen.
    marked: bool,
}

impl Spelling {
    fn of(format: &str, group: char) -> Self {
        let mut found = Self::default();
        for section in split_sections(format) {
            let (blank, body) = skip_opening(&section);
            found.marked |= blank;
            let characters: Vec<char> = body.chars().collect();
            let (mut quoted, mut after_digit, mut at) = (false, false, 0);
            while at < characters.len() {
                let c = characters[at];
                at += 1;
                if quoted {
                    quoted = c != '"';
                    continue;
                }
                match c {
                    '"' => quoted = true,
                    '\\' => {
                        let escaped = characters.get(at);
                        found.marked |= (escaped == Some(&' ') && (after_digit || at == 1))
                            || escaped == Some(&'-');
                        at += 1;
                        after_digit = false;
                    }
                    '_' | '*' => {
                        at += 1;
                        after_digit = false;
                    }
                    '[' => {
                        let end = characters[at..].iter().position(|next| *next == ']');
                        at = end.map_or(characters.len(), |end| at + end + 1);
                    }
                    '0' | '#' | '?' => after_digit = true,
                    ' ' | NO_BREAK_SPACE => {
                        // A space before a currency bracket is a space of the text, not a group.
                        let currency = characters[at..].starts_with(&['[', '$']);
                        found.space |= after_digit && !currency;
                        found.separator |= c == group;
                    }
                    other => {
                        found.separator |= other == ',' || other == group;
                        after_digit = false;
                    }
                }
            }
        }
        found
    }

    /// Whether the oracle takes a `.` as a character of the text where the decimal point is `,`: the code has a
    /// character that groups thousands, or one that it treats as such.
    fn point_is_text(&self) -> bool {
        self.separator || self.space || self.marked
    }
}

impl Marks {
    /// The characters that a format is read with in the locale of the calculation, as the oracle reads them
    /// (`l10n.md` has the cases). The standard codes are English. Where the decimal point is `,`, a `.` is the
    /// decimal point unless the code has a character that groups (see `Spelling`). In the other locales `.`
    /// and `,` are read as English does, `,` also grouping, until the code has a space or an escape that makes
    /// the characters of the locale the only separators.
    fn of(format: &str) -> Self {
        let (decimal, group) =
            crate::locale_scope::with(|locale| (locale.decimal(), locale.group()));
        if STANDARD_CODES.contains(&format) {
            return Self::ENGLISH;
        }
        let spelling = || Spelling::of(format, group);
        match (decimal, group) {
            ('.', ',') => Self::ENGLISH,
            (',', '.') => Self {
                point: ',',
                group: '.',
                also: None,
            },
            (',', NO_BREAK_SPACE) => {
                let marks = Self {
                    point: ',',
                    group: NO_BREAK_SPACE,
                    also: Some(' '),
                };
                if spelling().point_is_text() {
                    marks
                } else {
                    Self {
                        point: '.',
                        ..marks
                    }
                }
            }
            (',', other) => {
                let marks = Self {
                    point: ',',
                    group: other,
                    also: None,
                };
                if spelling().point_is_text() {
                    marks
                } else {
                    Self {
                        point: '.',
                        ..marks
                    }
                }
            }
            // The other locales read `.` and `,` as English does, with `,` also grouping, unless the code has an
            // escaped space or hyphen or a space that begins a section (or, where a no-break space groups, a
            // space after the places), and then only the characters of the locale are the separators.
            (decimal, other) => {
                let spelling = spelling();
                let spaces = other == NO_BREAK_SPACE;
                let own = spelling.marked || (spaces && spelling.space);
                match (own, spaces) {
                    (true, true) => Self {
                        point: decimal,
                        group: other,
                        also: Some(' '),
                    },
                    (true, false) => Self {
                        point: decimal,
                        group: other,
                        also: None,
                    },
                    (false, _) => Self {
                        point: '.',
                        group: ',',
                        also: (!spaces && other != ',').then_some(other),
                    },
                }
            }
        }
    }
}

/// The section that is `General`, alone or with the brackets before it and words around it.
fn general_section(text: &str) -> Option<Section> {
    let mut bare = text;
    while let Some(after) = bare.strip_prefix('[') {
        bare = after.split_once(']').map_or("", |(_, rest)| rest);
    }
    // `General` may have a space after the brackets that come before it.
    let bare = if bare.len() < text.len() {
        bare.trim()
    } else {
        bare
    };
    let at = bare.to_ascii_lowercase().find("general")?;
    let (before, after) = (&bare[..at], &bare[at + "general".len()..]);
    // The words around it are written as they are; a format with places for digits is not one of `General`.
    // The letters of dates and times around it make the format one the oracle refuses
    // (`format_refused`), and a point there is not written.
    let plain = |words: &str| {
        words.chars().all(|c| {
            !matches!(c, '0' | '#' | '?' | '@' | '"' | '\\' | '_' | '*')
                && !c.eq_ignore_ascii_case(&'d')
                && !c.eq_ignore_ascii_case(&'m')
                && !c.eq_ignore_ascii_case(&'y')
                && !c.eq_ignore_ascii_case(&'h')
                && !c.eq_ignore_ascii_case(&'s')
        })
    };
    // Spaces alone before it are not written.
    let before = if before.trim().is_empty() { "" } else { before };
    (plain(before) && plain(after)).then(|| Section {
        tokens: Vec::new(),
        general: true,
        lower_exponent: false,
        around_general: (before.replace('.', ""), after.replace('.', "")),
    })
}

/// The section without the spaces and the brackets (conditions and colors, not currencies) that open it, and
/// whether a space was among them.
fn skip_opening(text: &str) -> (bool, &str) {
    let mut rest = text;
    let mut blank = false;
    loop {
        let trimmed = rest.trim_start_matches(' ');
        blank |= trimmed.len() < rest.len();
        match trimmed.strip_prefix('[') {
            Some(after) if !after.starts_with('$') => {
                rest = after.split_once(']').map_or("", |(_, tail)| tail);
            }
            _ => return (blank, trimmed),
        }
    }
}

/// Whether a section has a place for a text outside its quotes.
fn has_text_place(characters: &[char]) -> bool {
    let mut quoted = false;
    characters.iter().any(|c| {
        quoted ^= *c == '"';
        *c == '@' && !quoted
    })
}

fn parse_section(text: &str, marks: Marks) -> Section {
    if let Some(section) = general_section(text) {
        return section;
    }
    // The spaces that begin a section are not written (`" 0"`, `"[<9] 0"`), whether they come before or after the
    // conditions and colors that open it; a space that is escaped or quoted is.
    let (blank_first, body) = skip_opening(text);
    let characters: Vec<char> = body.chars().collect();
    // In a section with a place for a text the separators of thousands are written as they are.
    let for_text = has_text_place(&characters);
    let mut tokens = Vec::new();
    let mut at = 0;
    let mut seen_point = false;
    let mut lower_exponent = false;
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
                    // A locale alone (`[$-407]`) after other characters is written as it is.
                    let text = if symbol.is_empty() && !tokens.is_empty() {
                        currency
                    } else {
                        symbol
                    };
                    tokens.push(Token::Literal(text.to_owned()));
                }
            }
            '0' | '#' | '?' => tokens.push(Token::Digit(character)),
            point if point == marks.point && !seen_point => {
                seen_point = true;
                tokens.push(Token::Point);
            }
            // A space before a currency is a space of the text, whether or not it groups.
            ' ' if characters[at..].starts_with(&['[', '$']) => {
                tokens.push(Token::Literal(" ".to_owned()));
            }
            separator if marks.is_group(separator) && for_text => {
                tokens.push(Token::Literal(separator.to_string()));
            }
            separator if marks.is_group(separator) => {
                let before = matches!(tokens.last(), Some(Token::Digit(_) | Token::Scale));
                // A literal between places does not end the digits: what follows a place is still grouped.
                let placed = tokens.iter().any(|token| matches!(token, Token::Digit(_)));
                let after = characters[at..]
                    .iter()
                    .find(|next| !marks.is_group(**next))
                    .is_some_and(|next| matches!(next, '0' | '#' | '?'));
                tokens.push(if placed && after {
                    Token::Group
                } else if !placed && after && !seen_point && separator == '.' && !blank_first {
                    // A `.` with no place before it that the locale groups thousands with is the decimal
                    // point, as it is where it does not.
                    seen_point = true;
                    Token::Point
                } else if before {
                    Token::Scale
                } else {
                    Token::Literal(separator.to_string())
                });
            }
            '%' => tokens.push(Token::Percent),
            'E' | 'e' if matches!(characters.get(at), Some('+' | '-')) => {
                lower_exponent = character == 'e';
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
        lower_exponent,
        around_general: Default::default(),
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

/// The digits of a number in scientific notation whose exponent is a multiple of the number of places before the
/// point (engineering notation when there are three, the usual one when there is one).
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
    let width = i32::try_from(whole_count.max(1)).unwrap_or(1);
    let mut exponent = exponent;
    let mut digits = digits;
    let (mut shifted, mut written) = loop {
        let written = exponent.div_euclid(width) * width;
        let before = usize::try_from(exponent - written + 1).unwrap_or(1);
        let wanted = before + fraction_count;
        let mut shifted = digits.clone();
        let up = shifted.get(wanted).is_some_and(|digit| *digit >= 5);
        shifted.resize(wanted, 0);
        let mut carried = false;
        if up {
            let mut at = shifted.len();
            loop {
                if at == 0 {
                    shifted.insert(0, 1);
                    carried = true;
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
        if carried {
            // A carry past the places before the point moves the exponent on; otherwise it is one more place.
            if before < usize::try_from(width).unwrap_or(1) {
                break (shifted, written);
            }
            // The number rounds up to the next power of ten.
            digits = vec![1];
            exponent += 1;
            continue;
        }
        break (shifted, written);
    };
    let before = shifted.len() - fraction_count;
    if shifted.iter().all(|digit| *digit == 0) {
        written = 0;
    }
    let sign = if written < 0 {
        "-"
    } else if plus {
        "+"
    } else {
        ""
    };
    Parts {
        fraction: shifted.split_off(before),
        whole: shifted,
        exponent: format!(
            "{sign}{:0>width$}",
            written.unsigned_abs(),
            width = exponent_places.max(1)
        ),
    }
}

/// Whether a separator of thousands goes after `written` digits from the right in the locale of the
/// calculation: after the first group and then after each of the next.
fn separator_after(written: usize) -> bool {
    let grouping = crate::locale_scope::with(sheetrs_core::Locale::grouping);
    let first = grouping.first().map_or(3, |size| usize::from(*size));
    let next = grouping
        .get(1)
        .map_or(first, |size| usize::from(*size))
        .max(1);
    written >= first && (written - first).is_multiple_of(next)
}

/// The whole part with its thousands separators, padded for the places that have no digit; the separators
/// go by the groups of the locale from the right, the places that have no digit included.
fn whole_text(whole: &[u8], kinds: &[char], grouped: bool) -> String {
    let digits = digit_text(whole);
    let mut places: Vec<char> = Vec::new();
    let padding = kinds.len().saturating_sub(digits.len());
    for kind in &kinds[..padding] {
        match kind {
            '0' => places.push('0'),
            '?' => places.push(FIGURE_SPACE),
            _ => {}
        }
    }
    places.extend(digits.chars());
    let mut out = String::new();
    for (at, place) in places.iter().enumerate() {
        out.push(*place);
        let after = places.len() - at - 1;
        if grouped && after > 0 && separator_after(after) {
            out.push(crate::locale_scope::with(sheetrs_core::Locale::group));
        }
    }
    out
}

/// The first and the last token of the places of the whole part when a literal stands among them
/// (`000-00`), where it stays among the digits.
fn interleaved_run(
    tokens: &[Token],
    whole_places: &[(usize, char)],
    exponent: bool,
) -> Option<(usize, usize)> {
    match (whole_places.first(), whole_places.last()) {
        (Some((first, _)), Some((last, _))) if !exponent => tokens[*first..=*last]
            .iter()
            .any(|token| matches!(token, Token::Literal(_) | Token::Percent))
            .then_some((*first, *last)),
        _ => None,
    }
}

/// The digits of a number rounded to `places` decimals, with no exponent.
fn plain_parts(magnitude: f64, shift: i32, places: usize) -> Parts {
    let (whole, fraction) = decimal_parts(magnitude, shift);
    let (whole, fraction) = round_parts(whole, fraction, places);
    Parts {
        whole,
        fraction,
        exponent: String::new(),
    }
}

/// The digits of a whole part written in the places of a run of tokens that has literals among
/// them: the digits fill the places from the right, and the first place takes the rest. When the
/// format groups thousands, a separator goes after every three digits from the right, the literals
/// not counting.
fn interleaved_text(run: &[Token], whole: &[u8], grouped: bool) -> String {
    let places = run
        .iter()
        .filter(|token| matches!(token, Token::Digit(_)))
        .count();
    let mut left = whole.len();
    let mut seen = 0;
    // From the right: each digit with whether it is one, and each literal.
    let mut reversed: Vec<(String, bool)> = Vec::new();
    for token in run.iter().rev() {
        match token {
            Token::Digit(kind) => {
                seen += 1;
                if left > 0 {
                    let taken = if seen == places { left } else { 1 };
                    for digit in whole[left - taken..left].iter().rev() {
                        reversed.push((digit.to_string(), true));
                    }
                    left -= taken;
                } else {
                    match kind {
                        '0' => reversed.push(("0".to_owned(), true)),
                        '?' => reversed.push((FIGURE_SPACE.to_string(), true)),
                        _ => {}
                    }
                }
            }
            Token::Literal(text) => reversed.push((text.clone(), false)),
            Token::Percent => reversed.push(("%".to_owned(), false)),
            _ => {}
        }
    }
    let separator = crate::locale_scope::with(sheetrs_core::Locale::group).to_string();
    let total = reversed.iter().filter(|(_, digit)| *digit).count();
    let mut out: Vec<String> = Vec::new();
    let mut written = 0;
    for (text, digit) in reversed {
        out.push(text);
        if digit {
            written += 1;
            if grouped && written < total && separator_after(written) {
                out.push(separator.clone());
            }
        }
    }
    out.reverse();
    out.concat()
}

/// The letter of an exponent: the oracle keeps the lower case of the format only when the exponent
/// has a single place for its digits.
fn exponent_letter(section: &Section, exponent: &[Token]) -> char {
    let places = exponent
        .iter()
        .filter(|token| matches!(token, Token::Digit(_)))
        .count();
    if section.lower_exponent && places == 1 {
        'e'
    } else {
        'E'
    }
}

/// What a place of the fraction writes: its digit, a space as wide as a digit, or nothing.
fn fraction_digit(kind: char, digit: char, significant: bool, fixed: bool) -> Option<char> {
    match kind {
        '0' => Some(digit),
        '?' => Some(if significant { digit } else { FIGURE_SPACE }),
        _ => (significant || fixed).then_some(digit),
    }
}

/// The number written with the section, without its sign, and whether it is zero.
fn render_number(section: &Section, magnitude: f64) -> (String, bool) {
    let tokens = &section.tokens;
    let count = |wanted: &Token| tokens.iter().filter(|token| *token == wanted).count();
    // Only the first percent sign scales; the others are written as they are.
    let shift = 2 * i32::from(count(&Token::Percent) > 0)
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
        plain_parts(magnitude, shift, fraction_places.len())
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
    let interleaved =
        interleaved_run(tokens, &whole_places, exponent_at.is_some()).map(|(first, last)| {
            (
                first,
                last,
                interleaved_text(&tokens[first..=last], &parts.whole, grouped),
            )
        });
    for (at, token) in tokens.iter().enumerate() {
        if let Some((first, last, text)) = &interleaved
            && (*first..=*last).contains(&at)
        {
            if at == *first {
                whole_written = true;
                out.push_str(text);
            }
            continue;
        }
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
                let fixed = last_fixed.is_some_and(|last| place <= last);
                out.extend(fraction_digit(*kind, digit, significant, fixed));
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
                out.push(exponent_letter(section, &tokens[at..]));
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
    if (-14..=15).contains(&exponent) && (value.abs() <= 1e15 || value.fract() == 0.0) {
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

/// A piece of a section of a format of fractions.
enum Piece {
    Place(char),
    Literal(String),
    Slash,
}

/// Whether a digit goes on the digits of a fixed denominator: the bar comes right before it, with a
/// digit that is not a zero, or other digits of the denominator do.
fn in_denominator_digits(pieces: &[Piece], digit: char) -> bool {
    match pieces {
        [.., Piece::Slash] => digit != '0',
        [.., Piece::Slash, Piece::Literal(text)] => text.chars().all(|c| c.is_ascii_digit()),
        [.., Piece::Literal(before), Piece::Literal(text)] => {
            before.chars().all(|c| c.is_ascii_digit()) && text.chars().all(|c| c.is_ascii_digit())
        }
        _ => false,
    }
}

/// The pieces of a section: places for digits, literal text and the bar of the fraction. The digits
/// that follow the bar are literal, as the fixed denominator.
fn pieces_of(section: &str) -> Vec<Piece> {
    let characters: Vec<char> = section.chars().collect();
    let mut pieces = Vec::new();
    let mut at = 0;
    while at < characters.len() {
        let character = characters[at];
        at += 1;
        match character {
            '"' => {
                let start = at;
                while at < characters.len() && characters[at] != '"' {
                    at += 1;
                }
                pieces.push(Piece::Literal(characters[start..at].iter().collect()));
                at += 1;
            }
            '\\' | '_' => {
                if let Some(next) = characters.get(at) {
                    let text = if character == '_' { ' ' } else { *next };
                    pieces.push(Piece::Literal(text.to_string()));
                    at += 1;
                }
            }
            '*' => at += 1,
            '[' => {
                while at < characters.len() && characters[at] != ']' {
                    at += 1;
                }
                at += 1;
            }
            // The digits of a fixed denominator (`/16`) are written as they are.
            '0'..='9' if in_denominator_digits(&pieces, character) => {
                pieces.push(Piece::Literal(character.to_string()));
            }
            '0' | '#' | '?' => pieces.push(Piece::Place(character)),
            '/' => pieces.push(Piece::Slash),
            other => pieces.push(Piece::Literal(other.to_string())),
        }
    }
    pieces
}

/// The parts of a section that writes a fraction: the places of the whole part, what is written
/// before and after the digits, the places of the numerator, the denominator (places or a fixed
/// number) and the text after it.
struct Fraction {
    prefix: String,
    whole: Vec<char>,
    grouped: bool,
    separator: String,
    numerator: Vec<char>,
    denominator: Result<Vec<char>, u32>,
    suffix: String,
}

fn fraction_of(section: &str) -> Option<Fraction> {
    let pieces = pieces_of(section);
    let slash = pieces
        .iter()
        .position(|piece| matches!(piece, Piece::Slash))?;
    let mut numerator_start = slash;
    while numerator_start > 0 && matches!(pieces[numerator_start - 1], Piece::Place(_)) {
        numerator_start -= 1;
    }
    if numerator_start == slash {
        return None;
    }
    let numerator = pieces[numerator_start..slash]
        .iter()
        .filter_map(|piece| match piece {
            Piece::Place(kind) => Some(*kind),
            _ => None,
        })
        .collect();
    let (mut prefix, mut separator, mut whole) = (String::new(), String::new(), Vec::new());
    let mut grouped = false;
    for piece in &pieces[..numerator_start] {
        match piece {
            Piece::Place(kind) => {
                // A thousands comma among the places of the whole part groups them; any other
                // literal there is not a format of fractions.
                match separator.as_str() {
                    "" => {}
                    "," if !whole.is_empty() => grouped = true,
                    _ if whole.is_empty() => prefix.push_str(&separator),
                    _ => return None,
                }
                separator.clear();
                whole.push(*kind);
            }
            Piece::Literal(text) => separator.push_str(text),
            Piece::Slash => return None,
        }
    }
    if whole.is_empty() {
        prefix = std::mem::take(&mut separator);
    }
    let mut at = slash + 1;
    let mut kinds = Vec::new();
    while let Some(Piece::Place(kind)) = pieces.get(at) {
        kinds.push(*kind);
        at += 1;
    }
    let mut fixed = String::new();
    while let Some(Piece::Literal(text)) = pieces.get(at) {
        if kinds.is_empty() && text.chars().all(|digit| digit.is_ascii_digit()) {
            fixed.push_str(text);
            at += 1;
        } else {
            break;
        }
    }
    let denominator = if kinds.is_empty() {
        Err(fixed.parse().ok().filter(|fixed| *fixed > 0)?)
    } else {
        Ok(kinds)
    };
    let suffix = pieces[at..]
        .iter()
        .map(|piece| match piece {
            Piece::Literal(text) => text.clone(),
            Piece::Place(kind) => kind.to_string(),
            Piece::Slash => "/".to_owned(),
        })
        .collect();
    Some(Fraction {
        prefix,
        whole,
        grouped,
        separator,
        numerator,
        denominator,
        suffix,
    })
}

/// The numerator and the denominator that are nearest to `x`: the denominator is the fixed one, or the
/// first of those up to `limit` whose numerator is nearest.
fn nearest_fraction(x: f64, fixed: Result<u32, u32>) -> (f64, u32) {
    // A half goes down: `0.0625` of eighths is `0`.
    let rounded = |value: f64| (value - 0.5).ceil().max(0.0);
    match fixed {
        Ok(denominator) => (rounded(x * f64::from(denominator)), denominator),
        Err(limit) => {
            let (mut best, mut distance) = ((rounded(x), 1), f64::INFINITY);
            for denominator in 1..=limit {
                let numerator = rounded(x * f64::from(denominator));
                let error = (x - numerator / f64::from(denominator)).abs();
                if error < distance - 1e-15 {
                    best = (numerator, denominator);
                    distance = error;
                }
                if distance < 1e-15 {
                    break;
                }
            }
            best
        }
    }
}

/// A number written with a format of fractions (`# ?/?`, `?/8`), or `None` when the section that the
/// number takes is not one.
pub(crate) fn fraction_text(format: &str, value: f64) -> Option<Result<String, ()>> {
    let texts = split_sections(format);
    let marks = Marks::of(format);
    let sections: Vec<Section> = texts
        .iter()
        .map(|text| parse_section(text, marks))
        .collect();
    let (index, own_sign) = pick_section(&texts, &sections, value);
    // A bar after a place is the one of a fraction; `A/P` and `d/m` are not.
    if !pieces_of(&texts[index])
        .windows(2)
        .any(|pair| matches!(pair, [Piece::Place(_), Piece::Slash]))
    {
        return None;
    }
    let Some(fraction) = fraction_of(&texts[index]) else {
        return Some(Err(()));
    };
    // The oracle holds up to eight places for a denominator, and writes `#FMT` for a number past
    // the whole numbers a double keeps.
    let places_of = |kinds: &Result<Vec<char>, u32>| kinds.as_ref().map_or(0, Vec::len);
    if fraction.numerator.len() > 8 || places_of(&fraction.denominator) > 8 {
        return Some(Err(()));
    }
    let x = value.abs();
    if x >= 9_007_199_254_740_992.0 {
        return Some(Ok("#FMT".to_owned()));
    }
    let limit = |kinds: &[char]| 10_u32.pow(u32::try_from(kinds.len()).unwrap_or(1)) - 1;
    let denominator = match &fraction.denominator {
        Ok(kinds) => Err(limit(kinds)),
        Err(fixed) => Ok(*fixed),
    };
    let mixed = !fraction.whole.is_empty();
    let (mut whole, numerator, denominator) = if mixed {
        let whole = x.floor();
        let (numerator, denominator) = nearest_fraction(x - whole, denominator);
        (whole, numerator, denominator)
    } else {
        let (numerator, denominator) = nearest_fraction(x, denominator);
        (0.0, numerator, denominator)
    };
    let mut numerator = crate::numbers::whole(numerator).unwrap_or(0);
    if mixed && numerator == i64::from(denominator) {
        whole += 1.0;
        numerator = 0;
    }
    let sign = if value < 0.0 && !own_sign && (numerator > 0 || whole > 0.0) {
        "-"
    } else {
        ""
    };
    let spaced = fraction
        .numerator
        .iter()
        .chain(fraction.denominator.as_ref().unwrap_or(&Vec::new()))
        .any(|kind| *kind == '?');
    let whole_text = if !mixed {
        String::new()
    } else if whole == 0.0 && numerator > 0 {
        whole_text(&[], &fraction.whole, fraction.grouped)
    } else {
        let digits = crate::numbers::whole(whole).unwrap_or(0).to_string();
        let digits: Vec<u8> = digits.bytes().map(|digit| digit - b'0').collect();
        whole_text(&digits, &fraction.whole, fraction.grouped)
    };
    let block = if numerator > 0 || !mixed {
        fraction_block(&fraction, numerator, denominator)
    } else if spaced {
        let blank = |kinds: &[char]| -> String {
            kinds
                .iter()
                .filter(|kind| **kind == '?')
                .map(|_| FIGURE_SPACE)
                .collect()
        };
        let denominator_blank = fraction
            .denominator
            .as_ref()
            .map_or(String::new(), |kinds| blank(kinds));
        format!("{} {denominator_blank}", blank(&fraction.numerator))
    } else {
        String::new()
    };
    let separator = if mixed && (spaced || (!whole_text.is_empty() && !block.is_empty())) {
        fraction.separator.as_str()
    } else {
        ""
    };
    Some(Ok(format!(
        "{sign}{}{whole_text}{separator}{block}{}",
        fraction.prefix, fraction.suffix
    )))
}

/// Whether the oracle refuses a format of `TEXT` for a number: a condition on the second section and
/// none on the first (`0;[>3]0.0`), a bracket other than a currency after any other character of a
/// section (`0 [Red]`), or an elapsed-time bracket in a section that also has places for digits
/// (`[h] 0`).
pub(crate) fn format_refused(format: &str) -> bool {
    let texts = split_sections(format);
    if texts.len() == 2 && condition_of(&texts[0]).is_none() && condition_of(&texts[1]).is_some() {
        return true;
    }
    // `General` with the letters of dates and times is a mix of the two.
    let mixes_general = |text: &str| {
        let mut lower = text.to_ascii_lowercase();
        // Brackets (`[Red]`) hold no letters of dates.
        while let (Some(open), Some(close)) = (lower.find('['), lower.find(']')) {
            lower.replace_range(open..=close.max(open), "");
        }
        lower.contains("general")
            && lower
                .replace("general", "")
                .chars()
                .any(|c| matches!(c, 'd' | 'm' | 'y' | 'h' | 's'))
    };
    texts.iter().any(|text| {
        if mixes_general(text) {
            return true;
        }
        let (mut content, mut quoted, mut escaped) = (false, false, false);
        let characters: Vec<char> = text.chars().collect();
        let mut at = 0;
        while at < characters.len() {
            let character = characters[at];
            at += 1;
            if escaped {
                escaped = false;
            } else if quoted {
                quoted = character != '"';
            } else if character == '[' {
                let end = characters[at..]
                    .iter()
                    .position(|c| *c == ']')
                    .map_or(characters.len(), |end| at + end);
                if content && characters.get(at) != Some(&'$') {
                    return true;
                }
                at = end + 1;
                continue;
            } else {
                match character {
                    '\\' | '_' | '*' => escaped = true,
                    '"' => quoted = true,
                    _ => {}
                }
                // The spaces that begin a section are not content.
                content |= character != ' ';
                continue;
            }
            content = true;
        }
        crate::datefmt::has_elapsed_bracket(text) && !crate::datefmt::is_date_format(text)
    })
}

/// The numerator and the denominator with the padding that the places of the format ask for.
fn fraction_block(fraction: &Fraction, numerator: i64, denominator: u32) -> String {
    let pad = |digits: String, kinds: &[char], left: bool| -> String {
        let mut padding = String::new();
        for kind in kinds.iter().skip(digits.len()) {
            match kind {
                '0' => padding.push('0'),
                '?' => padding.push(FIGURE_SPACE),
                _ => {}
            }
        }
        if left {
            format!("{padding}{digits}")
        } else {
            format!("{digits}{padding}")
        }
    };
    let numerator_text = pad(numerator.to_string(), &fraction.numerator, true);
    let denominator_text = match &fraction.denominator {
        Ok(kinds) => pad(denominator.to_string(), kinds, false),
        Err(_) => denominator.to_string(),
    };
    format!("{numerator_text}/{denominator_text}")
}

/// A number written with a format in the notation of the locale of the calculation; the letters of dates
/// and times write the date.
pub(crate) fn number_with(format: &str, value: f64) -> String {
    write_number(format, value, Marks::of(format))
}

/// The text that a cell whose number format is `format` shows for `value` in `locale`, as `TEXT`
/// writes it: a number through the sections of the format, a text through its text section. A
/// boolean is the word of the locale; an empty cell, an error, a number that is not finite and a format
/// that `TEXT` refuses give no text.
#[must_use]
pub fn shown_text(
    format: &str,
    value: &ValueRef<'_>,
    locale: &std::sync::Arc<Locale>,
) -> Option<String> {
    match value {
        ValueRef::Text(text) => Some(text_with(format, text)),
        ValueRef::Bool(flag) => Some(locale.boolean_word(*flag).to_owned()),
        ValueRef::Number(number) if number.is_finite() && !format_refused(format) => {
            let previous = crate::locale_scope::current();
            crate::locale_scope::use_locale(locale);
            let text = match fraction_text(format, *number) {
                _ if format == "BOOLEAN" => Some(locale.boolean_word(*number != 0.0).to_owned()),
                Some(written) => written.ok(),
                None => Some(number_with(format, *number)),
            };
            crate::locale_scope::use_locale(&previous);
            text
        }
        ValueRef::Number(_) | ValueRef::Empty | ValueRef::Error(_) => None,
    }
}

/// The text that a search of values compares with a cell: the one that its edit line shows, which is
/// not the one that its number format writes. A text is itself and a boolean is the word of the locale;
/// an empty cell, an error and a number that is not finite are no text. A number is written with 15 significant digits whatever
/// its format (the notation of `General`), except that in a boolean format it is the word, that a percentage is the number of hundredths with
/// `%`, and a date or a time is written in the form that the edit line gives it: the date of the
/// locale, or ISO 8601 when the format is that, and the time of the day when the number has one.
#[must_use]
pub fn edit_text(format: &str, value: &ValueRef<'_>, locale: &Locale) -> Option<String> {
    match value {
        ValueRef::Text(text) => Some((*text).to_owned()),
        ValueRef::Bool(flag) => Some(locale.boolean_word(*flag).to_owned()),
        ValueRef::Number(number) if number.is_finite() && is_boolean_code(format, locale) => {
            Some(locale.boolean_word(*number != 0.0).to_owned())
        }
        ValueRef::Number(number) if number.is_finite() => {
            Some(edit_number(format, *number, locale))
        }
        ValueRef::Number(_) | ValueRef::Empty | ValueRef::Error(_) => None,
    }
}

/// `general` as the edit line writes it: an exponent has three digits and the mantissa has no
/// trailing zeros (`1E-020`, `1.5E+016`).
fn edit_general(number: f64) -> String {
    let text = general(number);
    let Some((mantissa, exponent)) = text.split_once('E') else {
        return text;
    };
    let mantissa = if mantissa.contains('.') {
        mantissa.trim_end_matches('0').trim_end_matches('.')
    } else {
        mantissa
    };
    let (sign, digits) = exponent.split_at(1);
    format!("{mantissa}E{sign}{digits:0>3}")
}

/// The code of the format that shows a number as a boolean word of `locale`.
#[must_use]
pub fn boolean_code(locale: &Locale) -> String {
    let (truth, falsehood) = locale.boolean_words();
    format!("\"{truth}\";\"{truth}\";\"{falsehood}\"")
}

/// Whether `format` is the one of booleans, as ODS names it or XLSX writes it.
fn is_boolean_code(format: &str, locale: &Locale) -> bool {
    format == "BOOLEAN" || format == boolean_code(locale)
}

fn edit_number(format: &str, number: f64, locale: &Locale) -> String {
    let sections = split_sections(format);
    // The type of the format, which decides the text, is that of its first section.
    let chosen = sections.first().map_or("", String::as_str);
    if crate::datefmt::is_date_format(chosen) {
        // A serial whose year is out of reach is written as a number.
        let date = crate::datefmt::edit(format, chosen, number, locale);
        if date != "#FMT" {
            return date;
        }
    }
    // A percentage past the largest number is written as the number.
    let percent = !crate::datefmt::is_date_format(chosen)
        && (number * 100.0).is_finite()
        && parse_section(chosen, Marks::of(format))
            .tokens
            .contains(&Token::Percent);
    let text = if percent {
        format!("{}%", edit_general(number * 100.0))
    } else {
        edit_general(number)
    };
    match locale.decimal() {
        '.' => text,
        point => text.replace('.', &point.to_string()),
    }
}

/// Whether the format with the code `format` is one of dates or times, as its first section
/// tells.
#[must_use]
pub fn is_date_code(format: &str) -> bool {
    split_sections(format).first().is_some_and(|section| {
        !section.eq_ignore_ascii_case("general") && crate::datefmt::is_date_format(section)
    })
}

/// Whether the format with the code `format` is one of text, which the office tells by its one
/// section having the place of a text and none of a digit.
#[must_use]
pub fn is_text_code(format: &str) -> bool {
    let sections = split_sections(format);
    let [section] = sections.as_slice() else {
        return false;
    };
    let tokens = parse_section(section, Marks::of(format)).tokens;
    tokens.contains(&Token::Text) && !tokens.iter().any(|token| matches!(token, Token::Digit(_)))
}

/// A number written with a format that is in English notation (`.` for the decimal point and `,` for the
/// thousands), as `FIXED` and `DOLLAR` build theirs; the number is written with the separators of the locale.
pub(crate) fn number_with_english(format: &str, value: f64) -> String {
    write_number(format, value, Marks::ENGLISH)
}

fn write_number(format: &str, value: f64, marks: Marks) -> String {
    let sections_text = split_sections(format);
    let sections: Vec<Section> = sections_text
        .iter()
        .map(|section| parse_section(section, marks))
        .collect();
    let negative = value < 0.0;
    let (index, own_sign) = pick_section(&sections_text, &sections, value);
    let section = &sections[index];
    if section.general {
        let sign = if negative && !own_sign { "-" } else { "" };
        let (before, after) = &section.around_general;
        // A percent sign among the words multiplies by 100, as in the other formats.
        let scale = if before.contains('%') || after.contains('%') {
            100.0
        } else {
            1.0
        };
        let number = crate::locale_scope::localized(general(value.abs() * scale));
        return format!("{sign}{before}{number}{after}");
    }
    let chosen = sections_text[index].as_str();
    if crate::datefmt::is_date_format(chosen) {
        return crate::locale_scope::with(|locale| crate::datefmt::write(chosen, value, locale));
    }
    // A section that is only for a text gives a number as it is when it is the one section, the
    // first section's own words when a number is positive, and the section of the numbers when it
    // is the second one.
    if section.tokens.contains(&Token::Text)
        && !section.tokens.iter().any(|t| matches!(t, Token::Digit(_)))
    {
        if sections.len() == 1 {
            return crate::locale_scope::localized(general(value));
        }
        if index == 1 && negative {
            return write_number(&sections_text[0], value, marks);
        }
        return section
            .tokens
            .iter()
            .filter_map(|token| match token {
                Token::Literal(text) => Some(text.as_str()),
                _ => None,
            })
            .collect();
    }
    let (body, zero) = render_number(section, value.abs());
    let sign = if negative && !own_sign && !zero {
        "-"
    } else {
        ""
    };
    format!("{sign}{body}")
}

/// The comparison that opens a section of a format (`[>100]`) and the number it compares with.
fn condition_of(section: &str) -> Option<(&str, f64)> {
    let mut rest = section.trim_start_matches(' ');
    while let Some(after) = rest.strip_prefix('[') {
        let (inside, tail) = after.split_once(']')?;
        let at = inside.find(|c: char| c.is_ascii_digit() || c == '-' || c == '.');
        if let Some(at) = at.filter(|at| *at > 0)
            && let Ok(number) = inside[at..].parse::<f64>()
            && matches!(&inside[..at], "<" | ">" | "=" | "<=" | ">=" | "<>")
        {
            return Some((&inside[..at], number));
        }
        rest = tail.trim_start_matches(' ');
    }
    None
}

/// The section a number is written with, and whether the section is the one of the negative numbers,
/// which writes no sign of its own.
fn pick_section(texts: &[String], sections: &[Section], value: f64) -> (usize, bool) {
    if texts.first().and_then(|text| condition_of(text)).is_some() {
        for (index, text) in texts.iter().enumerate() {
            match condition_of(text) {
                Some((operator, limit)) => {
                    let met = match operator {
                        "<" => value < limit,
                        ">" => value > limit,
                        "=" => value.partial_cmp(&limit) == Some(std::cmp::Ordering::Equal),
                        "<=" => value <= limit,
                        ">=" => value >= limit,
                        _ => value.partial_cmp(&limit) != Some(std::cmp::Ordering::Equal),
                    };
                    if met {
                        let negative = matches!(operator, "<" | "<=") && limit <= 0.0;
                        return (index, index > 0 || negative);
                    }
                }
                // Without a condition the second of three sections is the one of the negative
                // numbers, and the last one is for the rest.
                None if index == 1 && texts.len() >= 3 => {
                    if value < 0.0 {
                        return (1, true);
                    }
                }
                None => return (index, index > 0),
            }
        }
        return (texts.len() - 1, true);
    }
    match (sections.len(), value < 0.0, value == 0.0) {
        (1, ..) => (0, false),
        (_, true, _) => (1, true),
        (n, _, true) if n >= 3 => (2, false),
        _ => (0, false),
    }
}

/// A text written with a format: the text section when there is one, and the text otherwise.
pub(crate) fn text_with(format: &str, text: &str) -> String {
    let sections = split_sections(format);
    let candidate = match sections.len() {
        4 => &sections[3],
        1 => &sections[0],
        _ => return text.to_owned(),
    };
    // A section of spaces only is no section: the text stays as it is.
    if !candidate.is_empty() && candidate.chars().all(|c| c == ' ') {
        return text.to_owned();
    }
    let marks = Marks::of(format);
    let section = parse_section(candidate, marks);
    // The fourth section writes only what it holds, and a format of one section leaves a text as it is when
    // it has no place for one.
    if sections.len() == 1 && !section.tokens.contains(&Token::Text) {
        return text.to_owned();
    }
    // The places for digits and the point are characters of the text; a separator of thousands is not.
    section
        .tokens
        .iter()
        .map(|token| match token {
            Token::Text => text.to_owned(),
            Token::Literal(literal) => literal.clone(),
            Token::Digit(place) => place.to_string(),
            Token::Point => marks.point.to_string(),
            Token::Percent => "%".to_owned(),
            Token::Group | Token::Scale | Token::Exponent(_) => String::new(),
        })
        .collect()
}

/// What a number format says about the places of the number that a cell shows, found once for each code of a
/// format and each pair of separators.
struct Shown {
    texts: Vec<String>,
    sections: Vec<Section>,
    /// What each section holds that tells the places it rounds to.
    found: Vec<crate::cell_format::Section>,
    kinds: Vec<crate::cell_format::Kind>,
}

/// The code of a format and the characters of the decimal point and of the thousands that it is read with.
type ShownKey = (String, char, char, Option<char>);

thread_local! {
    /// The formats read so far, which the locale of the calculation gives each its characters.
    static SHOWN: std::cell::RefCell<std::collections::HashMap<ShownKey, std::rc::Rc<Shown>>> =
        std::cell::RefCell::new(std::collections::HashMap::new());
}

/// What `format` says about the places, read in the locale of the calculation.
fn read_shown(format: &str) -> std::rc::Rc<Shown> {
    use crate::cell_format::{kind_of, scan};
    let marks = Marks::of(format);
    let key = (format.to_owned(), marks.point, marks.group, marks.also);
    SHOWN.with(|shown| {
        std::rc::Rc::clone(shown.borrow_mut().entry(key).or_insert_with(|| {
            let texts = split_sections(format);
            let sections = texts
                .iter()
                .map(|text| parse_section(text, marks))
                .collect();
            let found: Vec<_> = texts.iter().map(|text| scan(text)).collect();
            let kinds = texts
                .iter()
                .zip(&found)
                .map(|(text, found)| kind_of(text, found))
                .collect();
            std::rc::Rc::new(Shown {
                texts,
                sections,
                found,
                kinds,
            })
        }))
    })
}

/// The number that a cell shows when it holds `value` and its number format is `format`, which is what a
/// calculation with precision as shown reads: the places of the section that the number takes
/// (two more for a percent, those of the exponent for a scientific one, three fewer for each comma of
/// scale, 0 decimals for a text format), the fraction that a format of fractions writes. A number with no places
/// to round (`General`, a date, a time) is as it is.
#[must_use]
pub fn round_as_shown(format: &str, value: f64) -> f64 {
    use crate::cell_format::{Kind, Mark};
    if !value.is_finite() || format.is_empty() {
        return value;
    }
    let shown = read_shown(format);
    let (index, _) = pick_section(&shown.texts, &shown.sections, value);
    let found = &shown.found[index];
    let places = |places: f64| {
        let rounded =
            crate::functions::round_to(value, places, crate::functions::Rounding::Nearest);
        if crate::eval::approx_equal(value, rounded) {
            value
        } else {
            rounded
        }
    };
    let count = |count: usize| f64::from(u32::try_from(count).unwrap_or(0));
    let decimals = count(found.decimals);
    let kind = match shown.kinds[index] {
        // A format whose sections write different things is a number with the places of its section.
        Kind::Percent | Kind::Scientific | Kind::Fraction
            if !crate::cell_format::sections_agree(&shown.kinds) =>
        {
            Kind::Number
        }
        kind => kind,
    };
    match kind {
        Kind::Date | Kind::Empty | Kind::Literal => value,
        _ if found.has(Mark::General) => value,
        Kind::Text => places(0.0),
        Kind::Percent => places(decimals + 2.0),
        Kind::Scientific if value == 0.0 => places(0.0),
        Kind::Scientific => places(decimals - crate::fmath::log10(value.abs()).floor()),
        Kind::Fraction => fraction_value(format, value).unwrap_or(value),
        Kind::Number | Kind::Currency => places(decimals - 3.0 * count(found.scale)),
    }
}

/// The value of a number written with a format of fractions, or `None` when the text is not one.
fn fraction_value(format: &str, value: f64) -> Option<f64> {
    let Some(Ok(text)) = fraction_text(format, value) else {
        return None;
    };
    let text = text.trim();
    let negative = text.starts_with('-');
    let text = text.trim_start_matches('-').trim();
    let magnitude = match text.split_once('/') {
        None => text.parse::<f64>().ok()?,
        Some((left, right)) => {
            let denominator = right.trim().parse::<f64>().ok()?;
            let left = left.trim_end();
            let (whole, numerator) = match left.rsplit_once(char::is_whitespace) {
                Some((whole, numerator)) => (whole.trim().parse::<f64>().ok()?, numerator),
                None => (0.0, left),
            };
            whole + numerator.trim().parse::<f64>().ok()? / denominator
        }
    };
    Some(if negative { -magnitude } else { magnitude })
}
