//! A serial date written with a format of dates and times, with the names of the locale of the
//! calculation: `TEXT(A1,"dddd d mmmm yyyy")`.

use std::fmt::Write as _;

use sheetrs_core::Locale;

use crate::dates::civil_from_days;

/// What a piece of a format of dates stands for.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Piece {
    Literal(String),
    Day(usize),
    Month(usize),
    Year(usize),
    Hour(usize),
    Minute(usize),
    Second(usize),
    Elapsed(char, usize),
    Meridian(bool),
}

/// Whether a section of a format is one of dates or times: it has a letter of them outside of quotes,
/// brackets and escapes and no place for a digit.
pub(crate) fn is_date_format(section: &str) -> bool {
    let mut quoted = false;
    let mut bracketed = false;
    let mut escaped = false;
    let mut letters = false;
    for c in section.chars() {
        if escaped {
            escaped = false;
        } else if quoted {
            quoted = c != '"';
        } else if bracketed {
            bracketed = c != ']';
        } else {
            match c {
                '\\' | '_' | '*' => escaped = true,
                '"' => quoted = true,
                '[' => bracketed = true,
                '0' | '#' | '?' => return false,
                'd' | 'D' | 'm' | 'M' | 'y' | 'Y' | 'h' | 'H' | 's' | 'S' => letters = true,
                _ => {}
            }
        }
    }
    letters || section.to_uppercase().contains("AM/PM") || section.to_uppercase().contains("A/P")
}

fn pieces(section: &str) -> (Vec<Piece>, bool, bool) {
    let characters: Vec<char> = section.chars().collect();
    let mut found = Vec::new();
    let mut english = false;
    let mut at = 0;
    while at < characters.len() {
        let c = characters[at];
        at += 1;
        match c {
            '"' => {
                let start = at;
                while at < characters.len() && characters[at] != '"' {
                    at += 1;
                }
                found.push(Piece::Literal(characters[start..at].iter().collect()));
                at += 1;
            }
            '\\' => {
                if let Some(next) = characters.get(at) {
                    found.push(Piece::Literal(next.to_string()));
                    at += 1;
                }
            }
            '_' => {
                at += 1;
                found.push(Piece::Literal(" ".to_owned()));
            }
            '*' => at += 1,
            '[' => {
                let start = at;
                while at < characters.len() && characters[at] != ']' {
                    at += 1;
                }
                let inside: String = characters[start..at].iter().collect();
                at += 1;
                let lowered = inside.to_lowercase();
                if let Some(code) = lowered.strip_prefix("$-") {
                    english = code == "409";
                } else if let Some(currency) = inside.strip_prefix('$') {
                    found.push(Piece::Literal(
                        currency.split('-').next().unwrap_or_default().to_owned(),
                    ));
                } else if matches!(lowered.chars().next(), Some('h' | 'm' | 's'))
                    && lowered
                        .chars()
                        .all(|l| l == lowered.chars().next().unwrap_or(' '))
                {
                    found.push(Piece::Elapsed(
                        lowered.chars().next().unwrap_or('h'),
                        lowered.len(),
                    ));
                }
            }
            'd' | 'D' | 'm' | 'M' | 'y' | 'Y' | 'h' | 'H' | 's' | 'S' => {
                let lower = c.to_ascii_lowercase();
                let mut run = 1;
                while characters
                    .get(at)
                    .is_some_and(|next| next.to_ascii_lowercase() == lower)
                {
                    at += 1;
                    run += 1;
                }
                found.push(match lower {
                    'd' => Piece::Day(run),
                    'm' => Piece::Month(run),
                    'y' => Piece::Year(run),
                    'h' => Piece::Hour(run),
                    _ => Piece::Second(run),
                });
            }
            'a' | 'A' => {
                let rest: String = characters[at - 1..].iter().take(5).collect();
                let upper = rest.to_uppercase();
                if upper.starts_with("AM/PM") {
                    at += 4;
                    found.push(Piece::Meridian(false));
                } else if upper.starts_with("A/P") {
                    at += 2;
                    found.push(Piece::Meridian(true));
                } else {
                    found.push(Piece::Literal(c.to_string()));
                }
            }
            other => found.push(Piece::Literal(other.to_string())),
        }
    }
    let twelve = found
        .iter()
        .any(|piece| matches!(piece, Piece::Meridian(_)));
    (found, twelve, english)
}

/// An `m` that follows an hour or comes before a second is a minute.
fn mark_minutes(found: &mut [Piece]) {
    let times = |piece: &Piece| matches!(piece, Piece::Hour(_) | Piece::Elapsed('h', _));
    for at in 0..found.len() {
        if let Piece::Month(run) = found[at] {
            let before = found[..at]
                .iter()
                .rev()
                .find(|piece| !matches!(piece, Piece::Literal(_)))
                .is_some_and(times);
            let after = found[at + 1..]
                .iter()
                .find(|piece| !matches!(piece, Piece::Literal(_)))
                .is_some_and(|piece| matches!(piece, Piece::Second(_)));
            if (before || after) && run <= 2 {
                found[at] = Piece::Minute(run);
            }
        }
    }
}

/// The serial number written with the section of a format of dates and times.
pub(crate) fn write(section: &str, serial: f64, locale: &Locale) -> String {
    let (mut found, twelve, english) = pieces(section);
    let english_locale = Locale::en_us();
    let names: &Locale = if english { &english_locale } else { locale };
    mark_minutes(&mut found);
    let whole_days = serial.floor();
    let mut seconds = ((serial - whole_days) * 86_400.0 + 1e-6).floor();
    let mut day_number = whole_days;
    if seconds >= 86_400.0 {
        seconds -= 86_400.0;
        day_number += 1.0;
    }
    let days = crate::numbers::whole(day_number.abs()).unwrap_or(0);
    let days = if day_number < 0.0 { -days } else { days } + crate::datetext::zero_day();
    let (year, month, day) = civil_from_days(days);
    let weekday = usize::try_from((days + 4).rem_euclid(7)).unwrap_or(0);
    let seconds = crate::numbers::whole(seconds).unwrap_or(0);
    let (hour, minute, second) = (seconds / 3600, seconds / 60 % 60, seconds % 60);
    let mut out = String::new();
    for piece in &found {
        match piece {
            Piece::Literal(text) => out.push_str(text),
            Piece::Day(1) => out.push_str(&day.to_string()),
            Piece::Day(2) => {
                let _ = write!(out, "{day:02}");
            }
            Piece::Day(3) => out.push_str(names.day_name(weekday, true)),
            Piece::Day(_) => out.push_str(names.day_name(weekday, false)),
            Piece::Month(1) => out.push_str(&month.to_string()),
            Piece::Month(2) => {
                let _ = write!(out, "{month:02}");
            }
            Piece::Month(3) => {
                out.push_str(names.month_name(usize::try_from(month).unwrap_or(0), true));
            }
            Piece::Month(4) => {
                out.push_str(names.month_name(usize::try_from(month).unwrap_or(0), false));
            }
            Piece::Month(_) => out.extend(
                names
                    .month_name(usize::try_from(month).unwrap_or(0), false)
                    .chars()
                    .take(1),
            ),
            Piece::Year(run) if *run <= 2 => {
                let _ = write!(out, "{:02}", year.rem_euclid(100));
            }
            Piece::Year(_) => {
                let _ = write!(out, "{year:04}");
            }
            Piece::Hour(run) => {
                let shown = if twelve { (hour + 11) % 12 + 1 } else { hour };
                if *run >= 2 {
                    let _ = write!(out, "{shown:02}");
                } else {
                    out.push_str(&shown.to_string());
                }
            }
            Piece::Minute(run) | Piece::Second(run) => {
                let value = if matches!(piece, Piece::Minute(_)) {
                    minute
                } else {
                    second
                };
                if *run >= 2 {
                    let _ = write!(out, "{value:02}");
                } else {
                    out.push_str(&value.to_string());
                }
            }
            Piece::Elapsed(unit, run) => {
                let elapsed = match unit {
                    'h' => (serial * 24.0 + 1e-9).floor(),
                    'm' => (serial * 1440.0 + 1e-9).floor(),
                    _ => (serial * 86_400.0 + 1e-6).floor(),
                };
                let value = crate::numbers::whole(elapsed.abs()).unwrap_or(0);
                let sign = if elapsed < 0.0 { "-" } else { "" };
                let _ = write!(out, "{sign}{value:0>width$}", width = *run);
            }
            Piece::Meridian(short) => {
                let text = if hour < 12 { locale.am() } else { locale.pm() };
                if *short {
                    out.extend(text.chars().take(1));
                } else {
                    out.push_str(text);
                }
            }
        }
    }
    out
}
