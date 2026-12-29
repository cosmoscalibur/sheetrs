//! Number formats as `LibreOffice` keeps them: the code of a format of XLSX turned into the code
//! the office shows for the cell, the code that XLSX has for one of the office, and the category
//! of a code.

use std::borrow::Cow;

use sheetrs_core::Locale;

/// The code of XLSX that stands for the words of a boolean, which the office writes as
/// `BOOLEAN`.
const XLSX_BOOLEAN: &str = r#""TRUE";"TRUE";"FALSE""#;

/// The codes that the office gives the built-in formats 0 to 49 of XLSX (`number_format_observations.jsonl`).
const BUILT_IN: [&str; 50] = [
    "General",
    "0",
    "0.00",
    "#,##0",
    "#,##0.00",
    "$#,##0_);($#,##0)",
    "$#,##0_);[RED]($#,##0)",
    "$#,##0.00_);($#,##0.00)",
    "$#,##0.00_);[RED]($#,##0.00)",
    "0%",
    "0.00%",
    "0.00E+00",
    "# ?/?",
    "# ??/??",
    "M/D/YYYY",
    "D-MMM-YY",
    "D-MMM",
    "MMM-YY",
    "H:MM AM/PM",
    "H:MM:SS AM/PM",
    "H:MM",
    "H:MM:SS",
    "M/D/YYYY H:MM",
    "General",
    "General",
    "General",
    "General",
    "M/D/YYYY",
    "M/D/YYYY",
    "M/D/YYYY",
    "M/D/YYYY",
    "M/D/YYYY",
    "H:MM:SS",
    "H:MM:SS",
    "H:MM:SS",
    "H:MM:SS",
    "M/D/YYYY",
    "#,##0_);(#,##0)",
    "#,##0_);[RED](#,##0)",
    "#,##0.00_);(#,##0.00)",
    "#,##0.00_);[RED](#,##0.00)",
    "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
    "_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)",
    "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)",
    "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
    "MM:SS",
    "[H]:MM:SS",
    "MM:SS.0",
    "##0.0E+0",
    "@",
];

/// The code that the office has for the built-in format `id` of XLSX, if it is one.
#[must_use]
pub fn built_in_number_format(id: u32) -> Option<&'static str> {
    BUILT_IN.get(usize::try_from(id).ok()?).copied()
}

/// What a part of a format code is: text between quotes or after a backslash, a bracket, or other
/// characters.
enum Piece<'a> {
    Quoted(&'a str),
    Escaped(&'a str),
    Bracket(&'a str),
    Plain(&'a str),
}

fn flush<'a>(code: &'a str, found: &mut Vec<Piece<'a>>, from: usize, to: usize) {
    if to > from {
        found.push(Piece::Plain(&code[from..to]));
    }
}

fn pieces(code: &str) -> Vec<Piece<'_>> {
    let mut found = Vec::new();
    let mut at = 0;
    let mut plain_from = 0;
    let bytes = code.as_bytes();
    while at < bytes.len() {
        match bytes[at] {
            b'"' => {
                flush(code, &mut found, plain_from, at);
                let end = code[at + 1..]
                    .find('"')
                    .map_or(code.len(), |close| at + 2 + close);
                found.push(Piece::Quoted(&code[at..end]));
                at = end;
                plain_from = at;
            }
            b'\\' => {
                flush(code, &mut found, plain_from, at);
                let width = code[at + 1..].chars().next().map_or(0, char::len_utf8);
                let end = at + 1 + width;
                found.push(Piece::Escaped(&code[at..end]));
                at = end;
                plain_from = at;
            }
            b'[' => {
                flush(code, &mut found, plain_from, at);
                let end = code[at..]
                    .find(']')
                    .map_or(code.len(), |close| at + close + 1);
                found.push(Piece::Bracket(&code[at..end]));
                at = end;
                plain_from = at;
            }
            _ => at += 1,
        }
    }
    flush(code, &mut found, plain_from, code.len());
    found
}

/// The code that `LibreOffice` shows for the cell of a format that XLSX writes as `code`: the
/// letters of dates and times, the names of colors and the elapsed-time brackets in capitals, the
/// locale of a bracket `[$-409]` dropped (the ones of the long date and time are kept), and a
/// space or a hyphen after a backslash written as it is.
#[must_use]
pub fn office_number_format(code: &str) -> String {
    if code == XLSX_BOOLEAN {
        return "BOOLEAN".to_owned();
    }
    let mut out = String::with_capacity(code.len());
    for piece in pieces(code) {
        match piece {
            Piece::Quoted(text) => out.push_str(text),
            Piece::Escaped(text) => out.push_str(match text {
                "\\ " => " ",
                "\\-" => "-",
                other => other,
            }),
            Piece::Bracket(text) => {
                let inner = &text[1..text.len().saturating_sub(1)];
                if let Some(locale) = inner.strip_prefix("$-") {
                    if matches!(locale.to_ascii_uppercase().as_str(), "F800" | "F400") {
                        out.push_str(text);
                    }
                } else if inner.starts_with(['$', '<', '>', '=']) || inner.starts_with("DBNum") {
                    out.push_str(text);
                } else {
                    out.push_str(&text.to_ascii_uppercase());
                }
            }
            Piece::Plain(text) => match digit_runs(&plain_upper(text)) {
                Some(done) => out.push_str(&done),
                None => return "General".to_owned(),
            },
        }
    }
    // The point between the fields of a date or a time is written as it is.
    if out.contains("\\.") && number_format_kind(&out) == NumberFormatKind::Date {
        out = out.replace("\\.", ".");
    }
    out
}

/// `code` with its literals as `LibreOffice` writes them in XLSX: the ones that follow each other
/// (quoted text, a character after a backslash, a bare `$`, `-`, `+`, parenthesis or space) are one,
/// written `\x` when it is one character and `"..."` when it is more. The text that a value shows
/// is the same. A code of dates, times or fractions is returned as it is, and so are the exponent
/// of a scientific one and an empty `""`.
#[must_use]
pub fn merge_format_literals(code: &str) -> Cow<'_, str> {
    let kind = number_format_kind(&office_number_format(code));
    if code.contains("?/")
        || matches!(
            kind,
            NumberFormatKind::Date
                | NumberFormatKind::Time
                | NumberFormatKind::DateTime
                | NumberFormatKind::Fraction
        )
    {
        return Cow::Borrowed(code);
    }
    let mut out = String::with_capacity(code.len());
    // The text of the literals of the run, and where the run starts.
    let mut run = String::new();
    let mut start = None;
    let mut chars = code.char_indices().peekable();
    while let Some((at, character)) = chars.next() {
        let literal = match character {
            '"' => {
                run.extend(chars.by_ref().map(|(_, c)| c).take_while(|c| *c != '"'));
                true
            }
            '\\' => {
                run.extend(chars.next().map(|(_, c)| c));
                true
            }
            '$' | '-' | '+' | '(' | ')' => {
                run.push(character);
                true
            }
            // A space is part of the literal that comes before it or after it.
            ' ' if start.is_some()
                || code[at..]
                    .trim_start_matches(' ')
                    .starts_with(['"', '\\', '$', '-', '+', '(', ')']) =>
            {
                run.push(character);
                true
            }
            _ => false,
        };
        if literal {
            start.get_or_insert(at);
            continue;
        }
        if let Some(start) = start.take() {
            push_literal(&mut out, &run, &code[start..at]);
            run.clear();
        }
        match character {
            '[' => {
                out.push(character);
                for (_, inner) in chars.by_ref() {
                    out.push(inner);
                    if inner == ']' {
                        break;
                    }
                }
            }
            // The character after these two is theirs.
            '_' | '*' => {
                out.push(character);
                out.extend(chars.next().map(|(_, c)| c));
            }
            // The sign of an exponent is part of it.
            'E' | 'e' => {
                out.push(character);
                out.extend(
                    chars
                        .next_if(|(_, c)| matches!(c, '+' | '-'))
                        .map(|(_, c)| c),
                );
            }
            other => out.push(other),
        }
    }
    if let Some(start) = start {
        push_literal(&mut out, &run, &code[start..]);
    }
    if out == code {
        Cow::Borrowed(code)
    } else {
        Cow::Owned(out)
    }
}

/// Adds the literal `text`, which was written `source`, to `out`.
fn push_literal(out: &mut String, text: &str, source: &str) {
    let mut characters = text.chars();
    match (characters.next(), characters.next()) {
        // An empty literal shows a section as nothing.
        (None, _) => out.push_str(source),
        (Some(only), None) => {
            out.push('\\');
            out.push(only);
        }
        // A quote cannot be inside quotes.
        _ if text.contains('"') => out.push_str(source),
        _ => {
            out.push('"');
            out.push_str(text);
            out.push('"');
        }
    }
}

/// The code that XLSX has for `code`, whose days of the week (`NN`, `NNN`, `NNNN`) and
/// `BOOLEAN` are the office's own: `ddd`, `dddd` and `dddd` with what the locale writes after the
/// day, that of the section or `locale`; `BOOLEAN` is the words of `locale`.
#[must_use]
pub fn xlsx_number_format(code: &str, locale: &Locale) -> String {
    if code == "BOOLEAN" {
        let (truth, falsehood) = locale.boolean_words();
        return format!(r#""{truth}";"{truth}";"{falsehood}""#);
    }
    let mut out = String::with_capacity(code.len());
    let mut of_section = None;
    for piece in pieces(code) {
        match piece {
            Piece::Quoted(text) | Piece::Escaped(text) => out.push_str(text),
            Piece::Bracket(text) => {
                of_section = locale_of_bracket(text).or(of_section);
                out.push_str(text);
            }
            Piece::Plain(text) => {
                for (index, section) in text.split(';').enumerate() {
                    if index > 0 {
                        out.push(';');
                        of_section = None;
                    }
                    let after = of_section
                        .as_ref()
                        .map_or(locale.day_of_week_separator(), |named| {
                            named.day_of_week_separator()
                        });
                    push_days(&mut out, section, after);
                }
            }
        }
    }
    out
}

/// The locale that the mark `[$-409]` of a section names.
fn locale_of_bracket(bracket: &str) -> Option<Locale> {
    let id = bracket.strip_prefix("[$-")?.strip_suffix(']')?;
    Locale::from_lcid(u32::from_str_radix(id, 16).ok()?)
}

/// Adds `plain` to `out` with its runs of `N` as XLSX names the days; `after` is what follows
/// the day of `NNNN`.
fn push_days(out: &mut String, plain: &str, after: &str) {
    let mut rest = plain;
    while let Some(first) = rest.chars().next() {
        let run = rest.len() - rest.trim_start_matches(['n', 'N']).len();
        match run {
            0 => out.push(first),
            2 => out.push_str("ddd"),
            3 => out.push_str("dddd"),
            4 => {
                out.push_str("dddd\"");
                out.push_str(after);
                out.push('"');
            }
            _ => out.push_str(&rest[..run]),
        }
        rest = &rest[if run == 0 { first.len_utf8() } else { run }..];
    }
}

fn is_placeholder(character: char) -> bool {
    matches!(character, '#' | '0' | '?')
}

/// Whether the run of digit placeholders, commas and points `run` is one that the office makes
/// `General` of: a comma that stands twice between placeholders, or right before a point that has a
/// placeholder after it (through commas or through points).
fn is_general(run: &[char]) -> bool {
    for at in 0..run.len() {
        if !is_placeholder(run[at]) || run.get(at + 1) != Some(&',') {
            continue;
        }
        let mut next = at + 1;
        while run.get(next) == Some(&',') {
            next += 1;
        }
        if next - at > 2 && run.get(next).is_some_and(|c| is_placeholder(*c)) {
            return true;
        }
        if run.get(next) == Some(&'.') {
            let mut after = next + 1;
            match run.get(after) {
                Some(',') => {
                    while run.get(after) == Some(&',') {
                        after += 1;
                    }
                }
                Some('.') => {
                    while run.get(after) == Some(&'.') {
                        after += 1;
                    }
                }
                _ => {}
            }
            if run.get(after).is_some_and(|c| is_placeholder(*c)) {
                return true;
            }
        }
    }
    false
}

/// A comma between digit placeholders of the integer part is a separator of thousands, which the
/// office writes in its own form (a comma before every three placeholders from the right, none when
/// there are three or fewer); a comma that is between placeholders of the part after a point is
/// dropped. Commas before the first placeholder and after the last stay. `None` when the office
/// makes the code `General`.
fn thousands(run: &str) -> Option<String> {
    let characters: Vec<char> = run.chars().collect();
    if is_general(&characters) {
        return None;
    }
    let leading = characters.iter().take_while(|c| **c == ',').count();
    let rest = &characters[leading..];
    let point = rest.iter().position(|c| *c == '.');
    let (integer, after) = match point {
        Some(at) => (&rest[..at], &rest[at..]),
        None => (rest, &rest[rest.len()..]),
    };
    let trailing = integer.iter().rev().take_while(|c| **c == ',').count();
    let body = &integer[..integer.len() - trailing];
    let mut out: String = characters[..leading].iter().collect();
    if body.contains(&',') {
        let placeholders: Vec<char> = body.iter().copied().filter(|c| *c != ',').collect();
        for (index, character) in placeholders.iter().enumerate() {
            out.push(*character);
            let remaining = placeholders.len() - 1 - index;
            if remaining > 0 && remaining.is_multiple_of(3) {
                out.push(',');
            }
        }
    } else {
        out.extend(body);
    }
    out.extend(&integer[integer.len() - trailing..]);
    if let Some((point, fraction)) = after.split_first() {
        out.push(*point);
        let kept = fraction.iter().take_while(|c| **c == ',').count();
        out.extend(&fraction[..kept]);
        let tail = &fraction[kept..];
        for (index, character) in tail.iter().enumerate() {
            if *character == ',' {
                let before = index.checked_sub(1).map(|before| tail[before]);
                let next = tail[index..].iter().find(|c| **c != ',');
                let drops = next.is_some_and(|c| is_placeholder(*c))
                    && before.is_some_and(|c| {
                        is_placeholder(c)
                            || (c == '.' && index >= 2 && is_placeholder(tail[index - 2]))
                    });
                if drops {
                    continue;
                }
            }
            out.push(*character);
        }
    }
    Some(out)
}

/// `text` with each run of digit placeholders, commas and points normalized (see [`thousands`]).
fn digit_runs(text: &str) -> Option<String> {
    let mut out = String::with_capacity(text.len());
    let mut run = String::new();
    for character in text.chars() {
        if is_placeholder(character) || character == ',' || character == '.' {
            run.push(character);
        } else {
            out.push_str(&thousands(&run)?);
            run.clear();
            out.push(character);
        }
    }
    out.push_str(&thousands(&run)?);
    Some(out)
}

/// The letters of dates and times of a plain part in capitals; a `y` alone is not one.
fn plain_upper(text: &str) -> String {
    // The word `General` stays as it is.
    if let Some(at) = text.find("General") {
        return format!(
            "{}General{}",
            plain_upper(&text[..at]),
            plain_upper(&text[at + "General".len()..])
        );
    }
    let characters: Vec<char> = text.chars().collect();
    let mut out = String::with_capacity(text.len());
    let mut at = 0;
    while at < characters.len() {
        let character = characters[at];
        let run = characters[at..]
            .iter()
            .take_while(|other| **other == character)
            .count();
        let lower = character.to_ascii_lowercase();
        let converts = match lower {
            'd' | 'm' | 'h' | 's' | 'e' | 'g' => true,
            // Next to a digit the office does not read `r` as a year of an era.
            'r' => !text.contains(['0', '#', '?']),
            'y' => run >= 2,
            _ => false,
        };
        let rest: String = characters[at..]
            .iter()
            .collect::<String>()
            .to_ascii_uppercase();
        // Both halves of the word of am and pm go in capitals.
        if let Some(word) = ["AM/PM", "A/P"]
            .into_iter()
            .find(|word| rest.starts_with(word))
        {
            out.push_str(word);
            at += word.len();
            continue;
        }
        for _ in 0..run {
            if converts {
                out.push(character.to_ascii_uppercase());
            } else {
                out.push(character);
            }
        }
        at += run;
    }
    out
}

/// The kind of a number format, as the office tells them apart (the type of its format without
/// the bit that says it is the user's).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NumberFormatKind {
    /// No kind: the parts of the code differ or hold no digit.
    Undefined,
    /// A date.
    Date,
    /// A time.
    Time,
    /// A date and a time.
    DateTime,
    /// A currency.
    Currency,
    /// A number, `General` included.
    Number,
    /// Scientific notation.
    Scientific,
    /// A fraction.
    Fraction,
    /// A percentage.
    Percent,
    /// Text.
    Text,
    /// The words of a boolean (`BOOLEAN`).
    Boolean,
}

impl NumberFormatKind {
    /// The number that `com.sun.star.util.NumberFormat` gives the kind.
    #[must_use]
    pub fn code(self) -> u16 {
        match self {
            Self::Undefined => 0,
            Self::Date => 2,
            Self::Time => 4,
            Self::DateTime => 6,
            Self::Currency => 8,
            Self::Number => 16,
            Self::Scientific => 32,
            Self::Fraction => 64,
            Self::Percent => 128,
            Self::Text => 256,
            Self::Boolean => 1024,
        }
    }
}

fn section_kind(section: &str) -> Option<NumberFormatKind> {
    use NumberFormatKind as K;
    let mut digits = false;
    let mut era = false;
    let mut date = false;
    let mut time = false;
    let mut percent = false;
    let mut scientific = false;
    let mut fraction = false;
    let mut currency = false;
    let mut text = false;
    let mut slash = false;
    let mut literal = false;
    let mut elapsed = false;
    for piece in pieces(section) {
        match piece {
            Piece::Quoted(_) | Piece::Escaped(_) => literal = true,
            Piece::Bracket(text_in) => {
                let inner = &text_in[1..text_in.len().saturating_sub(1)];
                if let Some(rest) = inner.strip_prefix('$')
                    && !rest.starts_with('-')
                {
                    currency = true;
                }
                if matches!(
                    inner.to_ascii_lowercase().as_str(),
                    "h" | "hh" | "m" | "mm" | "s" | "ss"
                ) {
                    elapsed = true;
                }
            }
            Piece::Plain(plain) => {
                // `General` is a number.
                let general = plain.contains("General");
                if general {
                    digits = true;
                }
                let plain = &plain.replace("General", "");
                let mut previous = ' ';
                for character in plain.chars() {
                    match character {
                        '0' | '#' | '?' => digits = true,
                        '%' => percent = true,
                        '@' => text = true,
                        '$' => currency = true,
                        '/' => slash = true,
                        'D' | 'Y' | 'E' | 'G' | 'N' | 'Q' | 'W' if previous != 'A' => {
                            date = true;
                        }
                        'M' => date = true,
                        'R' => era = true,
                        'H' | 'S' => time = true,
                        _ => {}
                    }
                    if (character == '+' || character == '-') && previous == 'E' {
                        scientific = true;
                        date = false;
                    }
                    previous = character;
                }
                time |= plain.contains("AM/PM") || plain.contains("A/P");
            }
        }
    }
    time |= elapsed;
    // Next to a digit the office does not read `R` as a year of an era.
    date |= era && !digits;
    // `M` next to a time part is the minutes.
    if text && !digits && !date && !time {
        return Some(K::Text);
    }
    if date || time {
        // A time with no day or year in it is a time, whatever else it holds.
        let both = date && time && has_day_or_year(section);
        return Some(if both {
            K::DateTime
        } else if date && !time {
            K::Date
        } else {
            K::Time
        });
    }
    if scientific {
        return Some(K::Scientific);
    }
    if slash && digits && !percent {
        fraction = true;
    }
    if fraction {
        return Some(K::Fraction);
    }
    if percent {
        return Some(K::Percent);
    }
    if currency {
        return Some(K::Currency);
    }
    if digits {
        return Some(K::Number);
    }
    if literal || text {
        return None;
    }
    None
}

fn has_day_or_year(section: &str) -> bool {
    pieces(section).iter().any(|piece| match piece {
        Piece::Plain(plain) => plain.contains(['D', 'Y', 'E', 'G']),
        _ => false,
    })
}

/// The kind of the format that the office shows as `code` (see [`office_number_format`]).
#[must_use]
pub fn number_format_kind(code: &str) -> NumberFormatKind {
    if code == "General" {
        return NumberFormatKind::Number;
    }
    if code == "BOOLEAN" {
        return NumberFormatKind::Boolean;
    }
    let mut found: Option<NumberFormatKind> = None;
    let mut sections = 0;
    for section in code.split(';') {
        if section.is_empty() {
            continue;
        }
        sections += 1;
        let kind = section_kind(section);
        match (found, kind) {
            (_, Some(NumberFormatKind::Text)) if sections > 1 => {}
            (None, Some(kind)) if sections == 1 => found = Some(kind),
            (Some(first), Some(kind)) if first == kind => {}
            _ => return NumberFormatKind::Undefined,
        }
    }
    found.unwrap_or(NumberFormatKind::Undefined)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The observations of the office: for each format of XLSX, the code it shows and its type.
    /// Every code of up to five of the characters `#`, `0`, `?`, `,` and `.`: the office reads the
    /// commas as thousands separators and writes the code its own way.
    #[test]
    fn digit_codes_are_shown_and_typed_as_the_office_does() {
        let path = concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../sheetrs-testkit/data/number_format_sweep.tsv"
        );
        let text = std::fs::read_to_string(path).expect("the sweep");
        let mut failures = Vec::new();
        let mut checked = 0;
        for line in text.lines() {
            let mut fields = line.split('\t');
            let (source, shown) = (fields.next().unwrap_or(""), fields.next().unwrap_or(""));
            if office_number_format(source) != shown {
                failures.push(format!(
                    "{source:?}: {:?} but {shown:?}",
                    office_number_format(source)
                ));
            }
            checked += 1;
        }
        assert!(checked > 3_900, "{checked}");
        assert!(
            failures.is_empty(),
            "{} differences:\n{}",
            failures.len(),
            failures.join("\n")
        );
    }

    fn office_observations() -> Vec<serde_json::Value> {
        let path = concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../sheetrs-testkit/data/number_format_observations.jsonl"
        );
        std::fs::read_to_string(path)
            .expect("the observations")
            .lines()
            .map(|line| serde_json::from_str(line).expect("json"))
            .collect()
    }

    #[test]
    fn number_formats_are_shown_as_the_office_shows_them() {
        let observations = office_observations();
        let mut failures = Vec::new();
        for value in &observations {
            let shown = value["fmt"].as_str().expect("fmt");
            let code = match value["kind"].as_str() {
                Some("b") => built_in_number_format(
                    u32::try_from(value["src"].as_u64().expect("id")).expect("id"),
                )
                .expect("a built-in")
                .to_owned(),
                _ => office_number_format(value["src"].as_str().expect("code")),
            };
            if code != shown {
                failures.push(format!("code {:?}: {code:?} but {shown:?}", value["src"]));
            }
        }
        assert!(observations.len() >= 140, "{}", observations.len());
        assert!(
            failures.is_empty(),
            "{} differences:\n{}",
            failures.len(),
            failures.join("\n")
        );
    }

    #[test]
    fn number_formats_are_typed_as_the_office_types_them() {
        let observations = office_observations();
        let mut failures = Vec::new();
        for value in &observations {
            let shown = value["fmt"].as_str().expect("fmt");
            let kind = value["type"].as_u64().expect("type") & !1;
            if number_format_kind(shown).code() != u16::try_from(kind).expect("kind") {
                failures.push(format!(
                    "kind of {shown:?}: {:?} but {kind}",
                    number_format_kind(shown)
                ));
            }
        }
        assert!(observations.len() >= 140, "{}", observations.len());
        assert!(
            failures.is_empty(),
            "{} differences:\n{}",
            failures.len(),
            failures.join("\n")
        );
    }

    #[test]
    fn the_word_of_am_and_pm_goes_whole_in_capitals() {
        for (code, stored) in [("h:mm a/p", "H:MM A/P"), ("h:mm am/pm", "H:MM AM/PM")] {
            assert_eq!(office_number_format(code), stored);
        }
    }

    #[test]
    fn the_days_of_the_week_of_the_office_are_those_of_xlsx() {
        for (code, written) in [
            ("NN D", "ddd D"),
            ("NNN D", "dddd D"),
            ("NNNND", r#"dddd", "D"#),
            ("[$-240A]NNNND;NNNND", r#"[$-240A]dddd" "D;dddd", "D"#),
            (r#""NN" \N 0"#, r#""NN" \N 0"#),
        ] {
            assert_eq!(
                xlsx_number_format(code, &Locale::en_us()),
                written,
                "{code}"
            );
        }
    }

    #[test]
    fn the_boolean_of_the_office_is_three_texts_in_xlsx() {
        let spanish = Locale::from_tag("es-ES").expect("a locale");
        assert_eq!(
            xlsx_number_format("BOOLEAN", &spanish),
            r#""VERDADERO";"VERDADERO";"FALSO""#
        );
        let written = xlsx_number_format("BOOLEAN", &Locale::en_us());
        assert_eq!(written, r#""TRUE";"TRUE";"FALSE""#);
        assert_eq!(office_number_format(&written), "BOOLEAN");
        assert_eq!(number_format_kind("BOOLEAN").code(), 1024);
    }

    #[test]
    fn r_is_a_year_of_an_era_only_without_digits() {
        assert_eq!(office_number_format("rr"), "RR");
        assert_eq!(office_number_format("0 r"), "0 r");
        assert_eq!(number_format_kind("R").code(), 2);
        assert_eq!(number_format_kind("#,##0 R").code(), 16);
    }

    #[test]
    fn literals_are_merged_as_the_oracle_wrote_them() {
        for (code, written) in [
            (r##""$"#,##0"##, r"\$#,##0"),
            (r#"#,##0"-""#, r"#,##0\-"),
            (r##""kg"#,##0"##, r##""kg"#,##0"##),
            (r##""a""b"#,##0"##, r##""ab"#,##0"##),
            (r"\a\b#,##0", r##""ab"#,##0"##),
            (
                r#""$"\ #,##0;[Red]\-"$"\ #,##0"#,
                r##""$ "#,##0;[Red]"-$ "#,##0"##,
            ),
            (
                r##""$"#,##0;[Red]\-"$"#,##0"##,
                r##"\$#,##0;[Red]"-$"#,##0"##,
            ),
            (r"$ #,##0", r##""$ "#,##0"##),
            (r##"#,##0;("$"#,##0)"##, r##"#,##0;"($"#,##0\)"##),
            (
                r#"_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"??_);_(@_)"#,
                r"_(\$* #,##0_);_(\$* \(#,##0\);_(\$* \-??_);_(@_)",
            ),
            (r"[$$-409]\ #,##0", r"[$$-409]\ #,##0"),
            (r#"h:mm" h""#, r#"h:mm" h""#),
            (r#"0" "?/?"#, r#"0" "?/?"#),
            (r#"# #/8" x""#, r#"# #/8" x""#),
            (r#"0.000E+00" x""#, r#"0.000E+00" x""#),
            (r"0.0E-00", r"0.0E-00"),
            (r"0 (0)", r#"0" ("0\)"#),
            (r"0 +0", r#"0" +"0"#),
            (r#"0;"""#, r#"0;"""#),
            (r#"""0"#, r#"""0"#),
        ] {
            assert_eq!(merge_format_literals(code), written, "{code}");
            assert_eq!(merge_format_literals(written), written, "{written} again");
        }
    }
}
