//! The dates and times that a text writes, as the serial numbers the oracle converts them to.

use std::cell::Cell;

use sheetrs_core::DateSystem;

use crate::dates::{days_from_civil, zero_of};

thread_local! {
    /// The day, from 1970, of the serial number 0 of the workbook being calculated.
    static ZERO: Cell<i64> = Cell::new(days_from_civil(1899, 12, 30));
}

/// Counts the dates of the texts that follow from the zero of `system`, as the workbook does.
pub(crate) fn use_system(system: DateSystem) {
    ZERO.with(|zero| zero.set(zero_of(system)));
}

/// The serial number of the date and time a text writes, counted from the zero of the workbook.
pub(crate) fn parse(text: &str) -> Option<f64> {
    parse_parts(text).map(|(value, _)| value)
}

/// As [`parse`], and whether the text holds a date.
pub(crate) fn parse_parts(text: &str) -> Option<(f64, bool)> {
    let text = text.trim();
    if text.is_empty() {
        return None;
    }
    if let Some(time) = parse_time(text) {
        return Some((time, false));
    }
    let (date_part, time_part) = match text.find([' ', 'T']) {
        Some(at) if text[at..].len() > 1 => (&text[..at], Some(text[at + 1..].trim_start())),
        _ => (text, None),
    };
    let date = parse_date(date_part).or_else(|| parse_date_with_name(text))?;
    match time_part {
        Some(time) if parse_date(date_part).is_some() => Some((date + parse_time(time)?, true)),
        _ => Some((date, true)),
    }
}

/// The serial number of `year`, `month` and `day` when they are a date of the calendar.
fn serial(year: i64, month: i64, day: i64) -> Option<f64> {
    if year < 1 || !(1..=12).contains(&month) || day < 1 {
        return None;
    }
    let first = days_from_civil(year, month, 1);
    let next = days_from_civil(year + month / 12, month % 12 + 1, 1);
    if day > next - first {
        return None;
    }
    let days = days_from_civil(year, month, day) - ZERO.with(Cell::get);
    f64::from(i32::try_from(days).ok()?).into()
}

/// A year of two digits is in 1930 to 2029.
fn full_year(text: &str) -> Option<i64> {
    let year: i64 = text.parse().ok()?;
    Some(if text.len() <= 2 {
        if year < 30 { 2000 + year } else { 1900 + year }
    } else {
        year
    })
}

fn digits(text: &str, most: usize) -> Option<&str> {
    (!text.is_empty() && text.len() <= most && text.bytes().all(|b| b.is_ascii_digit()))
        .then_some(text)
}

fn parse_date(text: &str) -> Option<f64> {
    if let Some((year, rest)) = text.split_once('-') {
        let (month, day) = rest.split_once('-')?;
        return serial(
            full_year(digits(year, 5)?)?,
            digits(month, 2)?.parse().ok()?,
            digits(day, 2)?.parse().ok()?,
        );
    }
    let mut parts = text.split('/');
    let (month, day, year) = (parts.next()?, parts.next()?, parts.next()?);
    if parts.next().is_some() {
        return None;
    }
    serial(
        full_year(digits(year, 4).filter(|y| y.len() >= 2)?)?,
        digits(month, 2)?.parse().ok()?,
        digits(day, 2)?.parse().ok()?,
    )
}

fn month_of(name: &str) -> Option<i64> {
    const NAMES: [&str; 12] = [
        "january",
        "february",
        "march",
        "april",
        "may",
        "june",
        "july",
        "august",
        "september",
        "october",
        "november",
        "december",
    ];
    let lower = name.to_ascii_lowercase();
    if lower.len() < 3 {
        return None;
    }
    NAMES
        .iter()
        .position(|full| full == &lower || (lower.len() == 3 && full.starts_with(&lower)))
        .map(|at| i64::try_from(at).unwrap_or(0) + 1)
}

/// `Jan 15 2023`, `January 15, 2023` and `15-Jan-2023`.
fn parse_date_with_name(text: &str) -> Option<f64> {
    let cleaned = text.replace(',', " ");
    if let Some((day, rest)) = cleaned.split_once('-') {
        let (name, year) = rest.split_once('-')?;
        return serial(
            full_year(digits(year, 4).filter(|y| y.len() >= 2)?)?,
            month_of(name)?,
            digits(day, 2)?.parse().ok()?,
        );
    }
    let words: Vec<&str> = cleaned.split_whitespace().collect();
    let [name, day, year] = words.as_slice() else {
        return None;
    };
    serial(
        full_year(digits(year, 4).filter(|y| y.len() >= 2)?)?,
        month_of(name)?,
        digits(day, 2)?.parse().ok()?,
    )
}

/// The fraction of a day that `hours:minutes[:seconds[.fraction]]` writes, with `AM` or `PM`.
fn parse_time(text: &str) -> Option<f64> {
    let (negative, body) = match text.strip_prefix('-') {
        Some(rest) => (true, rest),
        None => (false, text),
    };
    let upper = body.to_ascii_uppercase();
    let (clock, meridian) = if let Some(clock) = upper.strip_suffix("AM") {
        (clock.trim_end().to_owned(), Some(false))
    } else if let Some(clock) = upper.strip_suffix("PM") {
        (clock.trim_end().to_owned(), Some(true))
    } else {
        (upper.clone(), None)
    };
    let mut parts = clock.split(':');
    let hours: u32 = digits(parts.next()?, 4)?.parse().ok()?;
    let minutes: u32 = digits(parts.next()?, 2)?.parse().ok()?;
    let (seconds, fraction) = match parts.next() {
        Some(part) => {
            let (whole, fraction) = part.split_once('.').unwrap_or((part, ""));
            let fraction = if fraction.is_empty() {
                0.0
            } else {
                format!("0.{}", digits(fraction, 12)?).parse().ok()?
            };
            (digits(whole, 2)?.parse::<u32>().ok()?, fraction)
        }
        None => (0, 0.0),
    };
    if parts.next().is_some() || minutes > 59 || seconds > 59 {
        return None;
    }
    let hours = match meridian {
        Some(pm) => {
            if !(1..=12).contains(&hours) {
                return None;
            }
            hours % 12 + if pm { 12 } else { 0 }
        }
        None => hours,
    };
    let total =
        f64::from(hours) * 3600.0 + f64::from(minutes) * 60.0 + f64::from(seconds) + fraction;
    let value = total / 86_400.0;
    Some(if negative { -value } else { value })
}
