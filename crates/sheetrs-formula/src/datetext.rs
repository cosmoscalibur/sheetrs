//! The dates and times that a text writes, as the serial numbers the oracle converts them to.

use std::cell::{Cell, RefCell};
use std::rc::Rc;

use sheetrs_core::{DateOrder, DateSystem, Locale};

use crate::dates::{days_from_civil, zero_of};

/// Where the moment of the calculation being made comes from.
#[derive(Clone)]
pub(crate) enum Moment {
    /// A serial date that every reading gives.
    Fixed(f64),
    /// A reading of the clock, made each time the moment is needed.
    Live(Rc<dyn Fn() -> f64>),
}

impl Moment {
    fn serial(&self) -> f64 {
        match self {
            Self::Fixed(serial) => *serial,
            Self::Live(read) => read(),
        }
    }
}

thread_local! {
    /// The moment of the calculation being made, which `NOW`, `TODAY` and the year of a date that is
    /// written without one read.
    static NOW: RefCell<Moment> = const { RefCell::new(Moment::Fixed(0.0)) };
    /// The day, from 1970, of the serial number 0 of the workbook being calculated.
    static ZERO: Cell<i64> = Cell::new(days_from_civil(1899, 12, 30));
}

/// Counts the dates of the texts that follow from the zero of `system`, as the workbook does.
pub(crate) fn use_system(system: DateSystem) {
    ZERO.with(|zero| zero.set(zero_of(system)));
}

/// Takes the moment of the calculation, as a serial date of the workbook being calculated.
pub(crate) fn use_now(now: Moment) {
    NOW.with(|cell| *cell.borrow_mut() = now);
}

/// The moment of the calculation, as a serial date of the workbook being calculated. A live moment reads the
/// clock at each call.
pub(crate) fn now() -> f64 {
    // The reading is made outside the borrow, so that it can calculate with another moment.
    let moment = NOW.with(|cell| cell.borrow().clone());
    moment.serial()
}

/// The moment and the zero of the dates of this thread, to put back with [`restore`].
pub(crate) fn snapshot() -> (Moment, i64) {
    (NOW.with(|cell| cell.borrow().clone()), ZERO.with(Cell::get))
}

/// Puts back what [`snapshot`] gave.
pub(crate) fn restore((now, zero): (Moment, i64)) {
    use_now(now);
    ZERO.with(|cell| cell.set(zero));
}

/// The day, from 1970, of the serial number 0 of the workbook being calculated.
pub(crate) fn zero_day() -> i64 {
    ZERO.with(Cell::get)
}

/// The serial number of the date and time a text writes, counted from the zero of the workbook.
pub(crate) fn parse(text: &str) -> Option<f64> {
    parse_parts(text).map(|(value, _)| value)
}

/// As [`parse`], and whether the text holds a date.
pub(crate) fn parse_parts(text: &str) -> Option<(f64, bool)> {
    parse_parts_with(text, false)
}

/// As [`parse_parts`]; `lenient` lets the minutes and the seconds of a time go past 59, as `TIMEVALUE`
/// takes them and no other conversion does.
pub(crate) fn parse_parts_with(text: &str, lenient: bool) -> Option<(f64, bool)> {
    let latin = crate::eval::latinize_digits(text);
    let text = latin.trim_matches(|c| matches!(c, ' ' | '\u{a0}' | '\u{202f}'));
    if text.is_empty() {
        return None;
    }
    if let Some(time) = parse_localized_time(text, lenient) {
        return Some((time, false));
    }
    if let Some(date) = parse_date(text).filter(|_| !is_measured(&READ_ONLY_WITH_A_TIME, text)) {
        return Some((date, true));
    }
    // A pattern of the locale may hold spaces, so the time may begin after any of them.
    let dated_time = text.match_indices([' ', 'T', 't']).find_map(|(at, mark)| {
        let day = &text[..at];
        let time = text[at + 1..].trim_start();
        // A `T` joins only a date of ISO 8601, and the time after it takes either separator of
        // its fraction.
        let (date, time) = if mark == " " {
            let date = parse_date(day).filter(|_| !is_measured(&READ_WITHOUT_A_TIME, day))?;
            (date, parse_localized_time(time, lenient))
        } else {
            (iso_date(day)?, parse_time(&time.replace(',', "."), lenient))
        };
        Some((date + time?, true))
    });
    dated_time.or_else(|| parse_date_with_name(text).map(|date| (date, true)))
}

/// The patterns that the oracle reads only with a time after the date.
const READ_ONLY_WITH_A_TIME: [(&str, &str); 7] = [
    ("cs-CZ", "D. M. Y"),
    ("is-IS", "D. M. Y"),
    ("sk-SK", "D. M. Y"),
    ("nb-NO", "D/M Y"),
    ("nn-NO", "D/M Y"),
    ("no-NO", "D/M Y"),
    ("sv-SE", "D/M Y"),
];

/// The patterns that the oracle reads only as a date alone.
const READ_WITHOUT_A_TIME: [(&str, &str); 6] = [
    ("gd-GB", "D.M.Y"),
    ("ja-JP", "Y.M.D"),
    ("ko-KR", "M.D."),
    ("ko-KR", "Y.M.D."),
    ("zh-CN", "Y.M.D"),
    ("zh-TW", "Y.M.D"),
];

/// Whether `text` writes a date with one of the `patterns` of the locale of the calculation.
fn is_measured(patterns: &[(&str, &str)], text: &str) -> bool {
    crate::locale_scope::with(|locale| {
        let tag = locale.tag();
        patterns
            .iter()
            .any(|(of, pattern)| *of == tag && parts_of(text, pattern).is_some())
    })
}

/// Days from 1970-01-01 to a date of the Julian calendar.
fn days_from_julian(year: i64, month: i64, day: i64) -> i64 {
    let a = (14 - month) / 12;
    let y = year + 4800 - a;
    let m = month + 12 * a - 3;
    day + (153 * m + 2) / 5 + 365 * y + y.div_euclid(4) - 32_083 - 2_440_588
}

/// The serial number of `year`, `month` and `day` when they are a date of the calendar: the
/// Gregorian from 1582-10-15, and the Julian before it, where 1582-10-05 to 1582-10-14 are not dates.
fn serial(year: i64, month: i64, day: i64) -> Option<f64> {
    (year >= 1).then(|| serial_of_any_year(year, month, day))?
}

/// The serial number of a day of an astronomical year, in which 0 comes before 1.
fn serial_of_any_year(year: i64, month: i64, day: i64) -> Option<f64> {
    if !(1..=12).contains(&month) || day < 1 {
        return None;
    }
    let before = (year, month, day) < (1582, 10, 15);
    if before && year == 1582 && month == 10 && day > 4 {
        return None;
    }
    let days_of = |year, month, day| {
        if before {
            days_from_julian(year, month, day)
        } else {
            days_from_civil(year, month, day)
        }
    };
    let (next_year, next_month) = if month == 12 {
        (year + 1, 1)
    } else {
        (year, month + 1)
    };
    let length = if before && year == 1582 && month == 10 {
        4
    } else {
        days_of(next_year, next_month, 1) - days_of(year, month, 1)
    };
    if day > length {
        return None;
    }
    let days = days_of(year, month, day) - ZERO.with(Cell::get);
    f64::from(i32::try_from(days).ok()?).into()
}

/// The serial number of a date and time written in ISO 8601 as the conversion that accepts only
/// what is not ambiguous reads it: `YYYY-M-D` (any year of up to five digits, one or two digits for
/// the month and the day) of the Gregorian calendar even before 1582, which may be followed by a `T`
/// or a space and a time of the form of [`unambiguous_time`] with an hour under 24; or a time alone.
pub(crate) fn unambiguous(text: &str) -> Option<f64> {
    if let Some((date, time)) = text.split_once(['T', ' ']) {
        let day = unambiguous_date(date)?;
        let (fraction, hours) = unambiguous_time(time)?;
        return (hours < 24).then_some(day + fraction);
    }
    unambiguous_date(text).or_else(|| unambiguous_time(text).map(|(fraction, _)| fraction))
}

fn unambiguous_date(text: &str) -> Option<f64> {
    let (year, rest) = text.split_once('-')?;
    let (month, day) = rest.split_once('-')?;
    let (year, month, day): (i64, i64, i64) = (
        digits(year, 5)?.parse().ok()?,
        digits(month, 2)?.parse().ok()?,
        digits(day, 2)?.parse().ok()?,
    );
    if year < 1 || !(1..=12).contains(&month) || day < 1 {
        return None;
    }
    let length = days_from_civil(
        if month == 12 { year + 1 } else { year },
        if month == 12 { 1 } else { month + 1 },
        1,
    ) - days_from_civil(year, month, 1);
    if day > length {
        return None;
    }
    let days = days_from_civil(year, month, day) - ZERO.with(Cell::get);
    f64::from(i32::try_from(days).ok()?).into()
}

/// The fraction of a day and the hours of `H:M`, `H:M:S` or `H:M:S.f`, with any number of digits in
/// the hours, one or two in the minutes and the seconds, and the minutes and seconds under 60.
fn unambiguous_time(text: &str) -> Option<(f64, i64)> {
    let mut parts = text.split(':');
    let hours: i64 = digits(parts.next()?, 9)?.parse().ok()?;
    let minutes: i64 = digits(parts.next()?, 2)?.parse().ok()?;
    let seconds = match parts.next() {
        None => 0.0,
        Some(part) => {
            let (whole, fraction) = match part.split_once('.') {
                Some((whole, fraction)) => (whole, Some(digits(fraction, 40)?)),
                None => (part, None),
            };
            let whole: i64 = digits(whole, 2)?.parse().ok()?;
            if whole >= 60 {
                return None;
            }
            match fraction {
                None => crate::numbers::float(whole),
                Some(fraction) => format!("{whole}.{fraction}").parse().ok()?,
            }
        }
    };
    if parts.next().is_some() || minutes >= 60 {
        return None;
    }
    let total =
        crate::numbers::float(hours) * 3600.0 + crate::numbers::float(minutes) * 60.0 + seconds;
    Some((total / 86_400.0, hours))
}

/// A year of two digits is in 1950 to 2049.
fn full_year(text: &str) -> Option<i64> {
    let year: i64 = text.parse().ok()?;
    Some(if text.len() <= 2 {
        if year < 50 { 2000 + year } else { 1900 + year }
    } else {
        year
    })
}

fn digits(text: &str, most: usize) -> Option<&str> {
    (!text.is_empty() && text.len() <= most && text.bytes().all(|b| b.is_ascii_digit()))
        .then_some(text)
}

/// The date that `year-month-day` writes.
pub(crate) fn iso_date(text: &str) -> Option<f64> {
    let (year, rest) = text.split_once('-')?;
    let (month, day) = rest.split_once('-')?;
    serial(
        full_year(digits(year, 5)?)?,
        digits(month, 2)?.parse().ok()?,
        digits(day, 2)?.parse().ok()?,
    )
}

fn parse_date(text: &str) -> Option<f64> {
    if let Some(signed) = text.strip_prefix(['+', '-']) {
        // A sign goes before a year of four digits or more; there is no year 0, so the year -1
        // comes right before the year 1.
        let (year, rest) = signed.split_once('-')?;
        let year = full_year(digits(year, 5).filter(|year| year.len() >= 4)?)?;
        if year == 0 {
            return None;
        }
        let (month, day) = rest.split_once('-')?;
        let year = if text.starts_with('-') {
            1 - year
        } else {
            year
        };
        return serial_of_any_year(
            year,
            digits(month, 2)?.parse().ok()?,
            digits(day, 2)?.parse().ok()?,
        );
    }
    // ISO 8601 first where the year has four digits; a shorter first number is that of a
    // pattern of the locale with `-` where one reads it.
    let long_year = text
        .split_once('-')
        .is_some_and(|(year, _)| year.len() >= 4);
    if long_year {
        iso_date(text).or_else(|| numbered_date(text))
    } else {
        numbered_date(text).or_else(|| iso_date(text))
    }
}

/// The date that `text` writes with numbers as one of the patterns of the locale does.
fn numbered_date(text: &str) -> Option<f64> {
    let patterns = crate::locale_scope::with(Locale::date_patterns);
    let parts = patterns
        .iter()
        .find_map(|pattern| parts_of(text, pattern))?;
    if parts[0].is_some_and(|year| year.len() < 2) && is_measured(&YEAR_OF_TWO_DIGITS, text) {
        return None;
    }
    date_of(parts)
}

/// The patterns that the oracle reads only with a year of two digits or more.
const YEAR_OF_TWO_DIGITS: [(&str, &str); 1] = [("hu-HU", "Y. M. D.")];

/// The date of the year, the month and the day that a pattern takes from a text.
fn date_of([year, month, day]: [Option<&str>; 3]) -> Option<f64> {
    let year = match year {
        Some(year) => full_year(digits(year, 4)?)?,
        None => current_year(),
    };
    serial(
        year,
        digits(month?, 2)?.parse().ok()?,
        digits(day?, 2)?.parse().ok()?,
    )
}

/// The year, the month and the day that `text` writes as `pattern` does, where `D`, `M` and `Y`
/// stand for their digits and any other character for itself.
fn parts_of<'a>(text: &'a str, pattern: &str) -> Option<[Option<&'a str>; 3]> {
    let mut parts = [None; 3];
    let mut rest = text;
    for letter in pattern.chars() {
        let part = match letter {
            'Y' => 0,
            'M' => 1,
            'D' => 2,
            other => {
                rest = rest.strip_prefix(other)?;
                continue;
            }
        };
        let end = rest
            .find(|character: char| !character.is_ascii_digit())
            .unwrap_or(rest.len());
        if end == 0 {
            return None;
        }
        parts[part] = Some(&rest[..end]);
        rest = &rest[end..];
    }
    rest.is_empty().then_some(parts)
}

/// Whether `text` writes a date with numbers as one of the patterns of `locale` does.
pub(crate) fn is_numbered_date(text: &str, locale: &Locale) -> bool {
    locale
        .date_patterns()
        .iter()
        .any(|pattern| parts_of(text, pattern).is_some())
}

/// Whether `text` is a date that is read as one of ISO 8601 and not as a pattern of `locale`
/// writes it, as [`parse_date`] orders them.
pub(crate) fn reads_as_iso(text: &str, locale: &Locale) -> bool {
    let Some((year, _)) = text.split_once('-') else {
        return false;
    };
    // The pattern `Y-M-D` writes what ISO 8601 does.
    let numbered = || {
        locale
            .date_patterns()
            .iter()
            .find_map(|pattern| parts_of(text, pattern).map(|parts| (*pattern, parts)))
            .is_some_and(|(pattern, parts)| pattern != "Y-M-D" && date_of(parts).is_some())
    };
    iso_date(text).is_some() && (year.len() >= 4 || !numbered())
}

/// The year of the moment of the calculation.
fn current_year() -> i64 {
    let today = crate::numbers::whole(now().floor()).unwrap_or(0) + ZERO.with(Cell::get);
    crate::dates::civil_from_days(today).0
}

/// [`parse_time`] of a time whose fraction of a second is after a separator of the locale.
fn parse_localized_time(text: &str, lenient: bool) -> Option<f64> {
    let separates =
        |separator| crate::locale_scope::with(|locale| locale.separates_seconds(separator));
    if (text.contains(['.', '\u{66b}']) && !separates('.'))
        || (text.contains(',') && !separates(','))
    {
        return None;
    }
    parse_time(&text.replace([',', '\u{66b}'], "."), lenient)
}

fn month_of(name: &str) -> Option<i64> {
    crate::locale_scope::with(|locale| locale.month_of_name(name))
        .map(|month| i64::try_from(month).unwrap_or(0))
}

/// Whether `word` is the name of a day of the week, whole or abbreviated.
fn is_day_name(word: &str) -> bool {
    let lowered = word.to_lowercase();
    crate::locale_scope::with(|locale| {
        (0..7).any(|day| {
            [true, false]
                .iter()
                .any(|short| locale.day_name(day, *short).to_lowercase() == lowered)
        })
    })
}

/// `Jan 15 2023`, `January 15, 2023` and `15-Jan-2023`, with the names of the months of the locale,
/// a name of a day before them, the day before the name where the locale writes the day first, and
/// a month with a number after it, as [`month_and_number`] reads them.
fn parse_date_with_name(text: &str) -> Option<f64> {
    let mut cleaned = text.replace(',', " ");
    if let Some((day, rest)) = cleaned.split_once('-') {
        if let Some((name, year)) = rest.split_once('-') {
            return serial(
                full_year(digits(year, 4)?)?,
                month_of(name)?,
                digits(day, 2)?.parse().ok()?,
            );
        }
        // A month and its year.
        cleaned = format!("{day} {rest}");
    }
    let mut words: Vec<&str> = cleaned.split_whitespace().collect();
    if words.len() == 4 && is_day_name(words[0]) {
        words.remove(0);
    }
    if let [name, number] = words.as_slice()
        && !text.contains(',')
    {
        return month_and_number(month_of(name)?, number);
    }
    let [first, second, year] = words.as_slice() else {
        return None;
    };
    let (name, day) = if month_of(first).is_some() {
        (first, second)
    } else if crate::locale_scope::with(Locale::date_order) == DateOrder::DayMonthYear {
        (second, first)
    } else {
        return None;
    };
    serial(
        full_year(digits(year, 4)?)?,
        month_of(name)?,
        digits(day, 2)?.parse().ok()?,
    )
}

/// The date of a month and a number after its name: a year, which is of its first day, or, where
/// the short date of the locale does not begin with the day, a day of the year of the moment when it has up to two
/// digits.
fn month_and_number(month: i64, number: &str) -> Option<f64> {
    let number = digits(number, 4)?;
    if !crate::locale_scope::with(Locale::writes_day_first) && number.len() <= 2 {
        serial(current_year(), month, number.parse().ok()?)
    } else {
        serial(full_year(number)?, month, 1)
    }
}

/// The fraction of a day that `hours:minutes[:seconds[.fraction]]` writes, with `AM` or `PM`.
fn parse_time(text: &str, lenient: bool) -> Option<f64> {
    let (negative, body) = match text.strip_prefix('-') {
        Some(rest) => (true, rest),
        None => (false, text),
    };
    let upper = body.to_uppercase();
    // A locale that writes its hours before and after noon with letters only has them read.
    let (am, pm) = crate::locale_scope::with(|locale| {
        let plain = |text: &str| !text.is_empty() && text.chars().all(|c| c.is_ascii_alphabetic());
        (
            plain(locale.am()).then(|| locale.am().to_uppercase()),
            plain(locale.pm()).then(|| locale.pm().to_uppercase()),
        )
    });
    let strip = |marker: &Option<String>| {
        marker
            .as_deref()
            .and_then(|marker| upper.strip_suffix(marker))
    };
    let (clock, meridian) = if let Some(clock) = strip(&am) {
        (clock.trim_end().to_owned(), Some(false))
    } else if let Some(clock) = strip(&pm) {
        (clock.trim_end().to_owned(), Some(true))
    } else {
        (upper.clone(), None)
    };
    let mut parts = clock.split(':');
    let hours: u32 = digits(parts.next()?, 8)?.parse().ok()?;
    let second_part = parts.next()?;
    let mut parts = parts.peekable();
    // `10:30.5` is minutes and seconds.
    if parts.peek().is_none() && second_part.contains('.') {
        let (whole, fraction) = second_part.split_once('.')?;
        let seconds: u32 = digits(whole, 4)?.parse().ok()?;
        let fraction: f64 = format!("0.{}", digits(fraction, 12)?).parse().ok()?;
        let total = f64::from(hours) * 60.0 + f64::from(seconds) + fraction;
        let value = total / 86_400.0;
        return Some(if negative { -value } else { value });
    }
    let minutes: u32 = digits(second_part, 4)?.parse().ok()?;
    let (seconds, fraction) = match parts.next() {
        Some(part) => {
            let (whole, fraction) = part.split_once('.').unwrap_or((part, ""));
            let fraction = if fraction.is_empty() {
                0.0
            } else {
                format!("0.{}", digits(fraction, 12)?).parse().ok()?
            };
            (digits(whole, 4)?.parse::<u32>().ok()?, fraction)
        }
        None => (0, 0.0),
    };
    if parts.next().is_some() || (!lenient && (minutes > 59 || seconds > 59)) {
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
