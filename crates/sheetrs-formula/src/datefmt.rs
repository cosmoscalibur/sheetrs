//! A serial date written with a format of dates and times, with the names of the locale of the
//! calculation: `TEXT(A1,"dddd d mmmm yyyy")`.

use std::fmt::Write as _;

use sheetrs_core::Locale;

use crate::dates::calendar_from_days;

/// What a piece of a format of dates stands for.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Piece {
    Literal(String),
    Day(usize),
    Month(usize),
    Year(usize),
    Hour(usize),
    Minute(usize),
    /// The seconds, with the number of decimals that follow them.
    Second(usize, usize),
    Elapsed(char, usize),
    /// The decimals that follow elapsed seconds.
    Fraction(usize),
    Meridian(bool),
    /// What `NNNN` writes after the day of the week, by the locale.
    WeekdaySeparator,
}

/// Whether a section of a format is one of dates or times: it has a letter of them outside of quotes,
/// brackets and escapes and no place for a digit.
pub(crate) fn is_date_format(section: &str) -> bool {
    let mut quoted = false;
    let mut bracketed = false;
    let mut escaped = false;
    let mut letters = false;
    let mut inside = String::new();
    // Whether the last piece outside quotes was the seconds or the decimals that follow them, whose
    // zeros are not places of digits.
    let mut seconds = false;
    let mut decimals = false;
    let characters: Vec<char> = section.chars().collect();
    for (at, &c) in characters.iter().enumerate() {
        if escaped {
            escaped = false;
        } else if quoted {
            quoted = c != '"';
        } else if bracketed {
            bracketed = c != ']';
            if bracketed {
                inside.push(c.to_ascii_lowercase());
            } else if matches!(inside.chars().next(), Some('h' | 'm' | 's'))
                && inside.chars().all(|l| inside.starts_with(l))
            {
                letters = true;
                seconds = inside.starts_with('s');
            }
        } else {
            match c {
                '\\' | '_' | '*' => escaped = true,
                '"' => quoted = true,
                '[' => {
                    bracketed = true;
                    inside.clear();
                }
                '0' if decimals => {}
                '0' | '#' | '?' => return false,
                'd' | 'D' | 'm' | 'M' | 'y' | 'Y' | 'h' | 'H' | 's' | 'S' => letters = true,
                // A run of two or more `N` is the day of the week; a single one is a letter.
                'N' if characters.get(at + 1) == Some(&'N')
                    || (at > 0 && characters[at - 1] == 'N') =>
                {
                    letters = true;
                }
                _ => {}
            }
            decimals = (decimals && c == '0') || (seconds && c == '.');
            seconds = matches!(c, 's' | 'S');
        }
    }
    letters || section.to_uppercase().contains("AM/PM") || section.to_uppercase().contains("A/P")
}

/// The piece that an `a` begins and how many characters after it belong to it: `AM/PM`, `A/P` or
/// the letter itself.
fn meridian(upper: &str, letter: char) -> (Piece, usize) {
    if upper.starts_with("AM/PM") {
        (Piece::Meridian(false), 4)
    } else if upper.starts_with("A/P") {
        (Piece::Meridian(true), 2)
    } else {
        (Piece::Literal(letter.to_string()), 0)
    }
}

/// The locale that a language code of a format (`407`, the hexadecimal of `[$-407]`) names, among the
/// locales that have a table.
fn lcid_locale(code: &str) -> Option<Locale> {
    if !code.bytes().all(|digit| digit.is_ascii_hexdigit()) {
        return None;
    }
    Locale::from_lcid(u32::from_str_radix(code, 16).ok()?)
}

/// The pieces of a run of `N`: the day of the week short (`NN`), long (`NNN`) and long followed by the separator of the locale
/// (`NNNN`).
fn weekday_pieces(run: usize) -> Vec<Piece> {
    match run {
        2 => vec![Piece::Day(3)],
        3 => vec![Piece::Day(4)],
        4 => vec![Piece::Day(4), Piece::WeekdaySeparator],
        _ => vec![Piece::Literal("N".repeat(run))],
    }
}

/// A year as `yy` or `yyyy`; before the year 1 the office counts without a year 0, so the year 0 is `-0001`.
fn year_text(year: i64, run: usize) -> String {
    let shown = if year <= 0 { year - 1 } else { year };
    let sign = if shown < 0 { "-" } else { "" };
    if run <= 2 {
        // Past a century the two digits are padded; a year of fewer than three digits is written whole.
        if shown < 0 && shown > -100 {
            format!("{shown}")
        } else {
            format!("{sign}{:02}", shown.abs() % 100)
        }
    } else {
        format!("{sign}{:04}", shown.abs())
    }
}

/// Whether the office cannot write the number with the pieces: a date outside the serials
/// `-12 661 859` to `11 274 307` (counted from 1899-12-30, as the number is, before it is cut to a day), or elapsed
/// time of 2^32 seconds or more once rounded to the second (whatever the pieces).
fn beyond_limits(found: &[Piece], counted: Option<i64>, serial: f64) -> bool {
    let dated = found
        .iter()
        .any(|piece| matches!(piece, Piece::Day(_) | Piece::Month(_) | Piece::Year(_)));
    let elapsed = found
        .iter()
        .any(|piece| matches!(piece, Piece::Elapsed(..)));
    // The limits are on the number as it is, counted from 1899-12-30 whatever the date system.
    let from_1899 = serial
        + f64::from(
            i32::try_from(
                crate::datetext::zero_day() - crate::dates::days_from_civil(1899, 12, 30),
            )
            .unwrap_or(0),
        );
    let in_range = counted.is_some() && (-12_661_859.0..=11_274_307.0).contains(&from_1899);
    (dated && !in_range) || (elapsed && (serial * 86_400.0).abs().round() >= 4_294_967_296.0)
}

/// The decimals of the seconds: the `kept` digits that the time holds, then zeros up to `places`.
fn decimals_text(units: i64, kept: usize, places: usize) -> String {
    format!(
        ".{units:0>kept$}{}",
        "0".repeat(places.saturating_sub(kept))
    )
}

/// The unit (`h`, `m` or `s`) of the text of a bracket that is all of that letter, as `mm`.
fn elapsed_unit(inside: &str) -> Option<char> {
    let unit = inside
        .chars()
        .next()
        .filter(|c| matches!(c, 'h' | 'm' | 's'))?;
    inside.chars().all(|c| c == unit).then_some(unit)
}

/// The number of zeros after a point at `at`: the decimals of the seconds.
fn decimals_at(characters: &[char], at: usize) -> usize {
    if characters.get(at) != Some(&'.') {
        return 0;
    }
    characters[at + 1..]
        .iter()
        .take_while(|character| **character == '0')
        .count()
}

fn pieces(section: &str) -> (Vec<Piece>, bool, Option<Locale>) {
    let characters: Vec<char> = section.chars().collect();
    let mut found = Vec::new();
    let mut named: Option<Locale> = None;
    let mut at = 0;
    while at < characters.len() {
        let c = characters[at];
        at += 1;
        match c {
            '"' => {
                let end = characters[at..]
                    .iter()
                    .position(|next| *next == '"')
                    .map_or(characters.len(), |length| at + length);
                found.push(Piece::Literal(characters[at..end].iter().collect()));
                at = end + 1;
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
                    named = lcid_locale(code).or(named);
                } else if let Some(currency) = inside.strip_prefix('$') {
                    found.push(Piece::Literal(
                        currency.split('-').next().unwrap_or_default().to_owned(),
                    ));
                } else if let Some(unit) = elapsed_unit(&lowered) {
                    found.push(Piece::Elapsed(unit, lowered.len()));
                    let decimals = if unit == 's' {
                        decimals_at(&characters, at)
                    } else {
                        0
                    };
                    if decimals > 0 {
                        found.push(Piece::Fraction(decimals));
                        at += 1 + decimals;
                    }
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
                    _ => {
                        let decimals = decimals_at(&characters, at);
                        at += usize::from(decimals > 0) * (1 + decimals);
                        Piece::Second(run, decimals)
                    }
                });
            }
            // `NN`, `NNN` and `NNNN` write the day of the week, short, long and long with the separator of the locale.
            'N' => {
                let run = 1 + characters[at..]
                    .iter()
                    .take_while(|next| **next == 'N')
                    .count();
                at += run - 1;
                found.extend(weekday_pieces(run));
            }
            'a' | 'A' => {
                let rest: String = characters[at - 1..].iter().take(5).collect();
                let (piece, length) = meridian(&rest.to_uppercase(), c);
                at += length;
                found.push(piece);
            }
            other => found.push(Piece::Literal(other.to_string())),
        }
    }
    let twelve = found
        .iter()
        .any(|piece| matches!(piece, Piece::Meridian(_)));
    (found, twelve, named)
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
                .is_some_and(|piece| matches!(piece, Piece::Second(..)));
            if (before || after) && run <= 2 {
                found[at] = Piece::Minute(run);
            }
        }
    }
}

/// The text that the edit line of the office shows for a serial number whose format is one of dates
/// and times, in the English of the United States, the only locale measured (the date takes the
/// first pattern of the locale):
///
/// - A format with a date writes the date, as `YYYY-MM-DD` when the format is that of ISO 8601 and
///   as the locale writes it otherwise, and adds ` HH:MM:SS` when the serial has a time of the day
///   or the format has a time.
/// - A format with only a time writes a serial of the first day with the 12-hour clock
///   (`06:00:00 AM`); any other below `ELAPSED_LIMIT_HOURS`, negative ones too, as the hours,
///   minutes and seconds that have elapsed; and the date and the time from there.
/// - The formats `[HH]:MM:SS` and `[HH]:MM:SS.00` write elapsed time on the first day too.
///
/// The seconds are cut. `section` is the first of the format whose whole code is `code`.
pub(crate) fn edit(code: &str, section: &str, serial: f64, locale: &Locale) -> String {
    let (mut found, _, _) = pieces(section);
    mark_minutes(&mut found);
    let has = |wanted: fn(&Piece) -> bool| found.iter().any(wanted);
    let has_date = has(|p| matches!(p, Piece::Day(_) | Piece::Month(_) | Piece::Year(_)));
    let has_time = has(|p| {
        matches!(
            p,
            Piece::Hour(_) | Piece::Minute(_) | Piece::Second(..) | Piece::Elapsed(..)
        )
    });
    // Any fraction of a day, however small, is a time of the day.
    let timed = serial.fract() != 0.0;
    let iso = matches!(
        found
            .iter()
            .find(|piece| !matches!(piece, Piece::Literal(_))),
        Some(Piece::Year(_))
    ) && found.windows(3).any(|three| {
        matches!(three, [Piece::Year(_), Piece::Literal(dash), Piece::Month(2)] if dash == "-")
    });
    let date = if iso {
        "YYYY-MM-DD".to_owned()
    } else {
        locale
            .date_patterns()
            .iter()
            .find(|pattern| pattern.contains('Y'))
            .copied()
            .unwrap_or("M/D/Y")
            .replace('D', "DD")
            .replace('M', "MM")
            .replace('Y', "YYYY")
    };
    // The edit line cuts the seconds, with a margin for the error of the serial: a time of the
    // first day has less of it than a date.
    let first_day = !has_date && (0.0..1.0).contains(&serial);
    let margin = if first_day { 1e-9 } else { 1e-6 };
    let cut = |seconds: f64| (seconds + margin).floor() / 86_400.0;
    let moment = cut(serial * 86_400.0);
    if !moment.is_finite() {
        return "#FMT".to_owned();
    }
    let date_and_time = || write(&format!("{date} HH:MM:SS"), moment, locale);
    // A format of times writes a time of the first day of the clock, any other count of hours as
    // elapsed time, and the date too from the limit of those.
    if !has_date {
        if first_day {
            // Only these two codes, whole, keep the elapsed hours on the first day.
            return match ["[HH]:MM:SS", "[HH]:MM:SS.00"]
                .iter()
                .find(|form| form.eq_ignore_ascii_case(code))
            {
                Some(form) => write(form, serial, locale),
                None => write("HH:MM:SS AM/PM", moment, locale),
            };
        }
        if serial.abs() * 24.0 < ELAPSED_LIMIT_HOURS {
            // Elapsed time is cut towards zero.
            let elapsed = cut(serial.abs() * 86_400.0).copysign(serial);
            return write("[HH]:MM:SS", elapsed, locale);
        }
        return date_and_time();
    }
    if timed || has_time {
        date_and_time()
    } else {
        write(&date, serial, locale)
    }
}

/// The hours below which `edit` writes the time of a format of times as elapsed time: the office
/// writes the date and the time from 32 767 hours (1 365.29 days), measured between 32 766.5 and 32 767.
const ELAPSED_LIMIT_HOURS: f64 = 32_767.0;

/// The decimals of the seconds, their scale and the time as a count of units of a second divided by
/// that scale: seconds that are shown round to their last decimal, and without them the time is cut.
fn time_stamp(found: &[Piece], serial: f64) -> (usize, usize, f64, f64) {
    let decimals = found
        .iter()
        .find_map(|piece| match piece {
            Piece::Second(_, decimals) | Piece::Fraction(decimals) => Some(*decimals),
            _ => None,
        })
        .unwrap_or(0);
    let rounds = found
        .iter()
        .any(|piece| matches!(piece, Piece::Second(..) | Piece::Elapsed('s', _)));
    // The seconds keep 15 significant digits; the decimals past them are zeros.
    let digits = format!("{:.0}", (serial * 86_400.0).abs().trunc()).len();
    let kept = decimals.min(15_usize.saturating_sub(digits));
    let scale = crate::fmath::powi(10.0, i32::try_from(kept).unwrap_or(0));
    let stamp = if rounds {
        (serial * 86_400.0 * scale).round()
    } else if found
        .iter()
        .any(|piece| matches!(piece, Piece::Elapsed(..)))
    {
        // Elapsed time rounds to the second before it is cut to what it shows, half away from
        // zero whatever the error of the serial.
        ((serial * 86_400.0).abs() + 1e-6).round().copysign(serial)
    } else {
        (serial * 86_400.0 + 1e-6).floor() * scale
    };
    (decimals, kept, scale, stamp)
}

/// Whether the format of `found` counts elapsed time and no date: a negative one is then written as
/// the time of its size after one sign.
fn is_time_elapsed(found: &[Piece]) -> bool {
    found
        .iter()
        .any(|piece| matches!(piece, Piece::Elapsed(..)))
        && !found
            .iter()
            .any(|piece| matches!(piece, Piece::Day(_) | Piece::Month(_) | Piece::Year(_)))
}

/// The serial number written with the section of a format of dates and times.
pub(crate) fn write(section: &str, serial: f64, locale: &Locale) -> String {
    let (mut found, twelve, chosen) = pieces(section);
    let names: &Locale = chosen.as_ref().unwrap_or(locale);
    mark_minutes(&mut found);
    let (decimals, kept, scale, stamp) = time_stamp(&found, serial);
    let negative = stamp < 0.0 && is_time_elapsed(&found);
    let stamp = if negative { -stamp } else { stamp };
    let day_units = 86_400.0 * scale;
    let day_number = (stamp / day_units).floor();
    let remainder = stamp - day_number * day_units;
    let seconds = (remainder / scale).floor();
    let fraction = crate::numbers::whole(remainder - seconds * scale).unwrap_or(0);
    let counted = crate::numbers::whole(day_number.abs())
        .map(|days| if day_number < 0.0 { -days } else { days } + crate::datetext::zero_day());
    if beyond_limits(&found, counted, serial) {
        return "#FMT".to_owned();
    }
    let days = counted.unwrap_or(0);
    let (year, month, day) = calendar_from_days(days);
    let weekday = usize::try_from((days + 4).rem_euclid(7)).unwrap_or(0);
    let seconds = crate::numbers::whole(seconds).unwrap_or(0);
    let (hour, minute, second) = (seconds / 3600, seconds / 60 % 60, seconds % 60);
    let mut out = String::new();
    for piece in &found {
        match piece {
            Piece::Literal(text) => out.push_str(text),
            Piece::WeekdaySeparator => out.push_str(names.day_of_week_separator()),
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
            Piece::Year(run) => out.push_str(&year_text(year, *run)),
            Piece::Hour(run) => {
                let shown = if twelve { (hour + 11) % 12 + 1 } else { hour };
                if *run >= 2 {
                    let _ = write!(out, "{shown:02}");
                } else {
                    out.push_str(&shown.to_string());
                }
            }
            Piece::Minute(run) | Piece::Second(run, _) => {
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
                if let (Piece::Second(_, places), true) = (piece, decimals > 0) {
                    out.push_str(&decimals_text(fraction, kept, *places));
                }
            }
            Piece::Elapsed(unit, run) => {
                let elapsed = match unit {
                    'h' => (stamp / (3600.0 * scale)).floor(),
                    'm' => (stamp / (60.0 * scale)).floor(),
                    _ => (stamp / scale).floor(),
                };
                let value = crate::numbers::whole(elapsed.abs()).unwrap_or(0);
                let sign = if negative || elapsed < 0.0 { "-" } else { "" };
                let _ = write!(out, "{sign}{value:0>width$}", width = *run);
            }
            Piece::Fraction(places) => {
                let units = stamp.abs() - (stamp.abs() / scale).floor() * scale;
                let digits = crate::numbers::whole(units).unwrap_or(0);
                out.push_str(&decimals_text(digits, kept, *places));
            }
            Piece::Meridian(short) => {
                let text = if hour < 12 { names.am() } else { names.pm() };
                if *short {
                    out.extend(text.chars().take(1).flat_map(char::to_lowercase));
                } else {
                    out.push_str(text);
                }
            }
        }
    }
    out
}

/// Whether a section has an elapsed-time bracket (`[h]`, `[mm]`, `[s]`).
pub(crate) fn has_elapsed_bracket(section: &str) -> bool {
    let characters: Vec<char> = section.chars().collect();
    let mut at = 0;
    while at < characters.len() {
        match characters[at] {
            '"' => {
                at += 1;
                while at < characters.len() && characters[at] != '"' {
                    at += 1;
                }
            }
            '\\' | '_' | '*' => at += 1,
            '[' => {
                let end = characters[at..]
                    .iter()
                    .position(|c| *c == ']')
                    .map_or(characters.len(), |end| at + end);
                let inside: String = characters[at + 1..end]
                    .iter()
                    .collect::<String>()
                    .to_lowercase();
                if matches!(inside.chars().next(), Some('h' | 'm' | 's'))
                    && inside.chars().all(|l| inside.starts_with(l))
                {
                    return true;
                }
                at = end;
            }
            _ => {}
        }
        at += 1;
    }
    false
}
