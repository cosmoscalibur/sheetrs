//! The calendar functions of the catalog: working days, intervals between dates, the length of
//! months and years, Easter and the fraction of a year between two dates.

use sheetrs_core::{ErrorKind, Value, ValueRef};

use super::{Args, Item, Operand, Run, count_result, days_of, each_cell, error, invalid, number};
use crate::dates::{civil_from_days, days_from_civil, zero_of};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these calendar functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "DAYSINMONTH" => (1, 1, |a| of_date(a, days_in_month)),
        "DAYSINYEAR" => (1, 1, |a| of_date(a, |y, _| days_in_year(y))),
        "ISLEAPYEAR" => (1, 1, |a| of_date(a, |y, _| i64::from(leap(y)))),
        "WEEKSINYEAR" => (1, 1, |a| of_date(a, |y, _| weeks_in_year(y))),
        "EASTERSUNDAY" => (1, 1, easter),
        "YEARS" => (3, 3, |a| interval(a, Unit::Years)),
        "MONTHS" => (3, 3, |a| interval(a, Unit::Months)),
        "WEEKS" => (3, 3, |a| interval(a, Unit::Weeks)),
        "NETWORKDAYS" | "NETWORKDAYS_EXCEL2003" => {
            (2, 3, |a| network_days(a, Weekend::Fixed(0b000_0011), 2))
        }
        "NETWORKDAYS.INTL" => (2, 4, |a| network_days(a, Weekend::Argument, 3)),
        "WORKDAY" => (2, 3, |a| work_day(a, Weekend::Fixed(0b000_0011), 2)),
        "WORKDAY.INTL" => (2, 4, |a| work_day(a, Weekend::Argument, 3)),
        "YEARFRAC" => (2, 3, year_fraction),
        "DATEVALUE" => (1, 1, |a| date_text(a, false)),
        "TIMEVALUE" => (1, 1, |a| date_text(a, true)),
        _ => return None,
    })
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    matches!(
        name,
        "DAYSINMONTH"
            | "DAYSINYEAR"
            | "ISLEAPYEAR"
            | "WEEKSINYEAR"
            | "EASTERSUNDAY"
            | "YEARS"
            | "MONTHS"
            | "WEEKS"
    )
}

fn invalid_argument() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

pub(super) fn leap(year: i64) -> bool {
    year % 4 == 0 && (year % 100 != 0 || year % 400 == 0)
}

pub(super) fn days_in_year(year: i64) -> i64 {
    if leap(year) { 366 } else { 365 }
}

pub(super) fn days_in_month(year: i64, month: i64) -> i64 {
    days_from_civil(year + month / 12, month % 12 + 1, 1) - days_from_civil(year, month, 1)
}

/// The ISO weeks of a year: 53 when it starts on a Thursday, or is a leap year that starts on a
/// Wednesday.
fn weeks_in_year(year: i64) -> i64 {
    let first_day = (days_from_civil(year, 1, 1) + 4).rem_euclid(7);
    if first_day == 4 || (leap(year) && first_day == 3) {
        53
    } else {
        52
    }
}

/// A function of the year and the month of the date in the first argument.
fn of_date(args: &mut Args<'_, '_>, calculate: fn(i64, i64) -> i64) -> Operand {
    let serial = match args.number(0) {
        Ok(serial) => serial,
        Err(kind) => return error(kind),
    };
    let Some((days, _)) = days_of(args, serial) else {
        return invalid();
    };
    let (year, month, _) = civil_from_days(days);
    count_result(usize::try_from(calculate(year, month)).unwrap_or(0))
}

fn easter(args: &mut Args<'_, '_>) -> Operand {
    let year = match args.number(0) {
        Ok(year) => year.trunc(),
        Err(kind) => return error(kind),
    };
    let year = match crate::numbers::whole(year) {
        Some(year) if (0..98).contains(&year) => year + 2000,
        Some(year) if (98..100).contains(&year) => year + 1900,
        Some(year) if (1583..=9956).contains(&year) => year,
        _ => return invalid(),
    };
    let golden = year % 19;
    let century = year / 100;
    let in_century = year % 100;
    let leap_centuries = century / 4;
    let century_rest = century % 4;
    let correction = (century + 8) / 25;
    let moon = (century - correction + 1) / 3;
    let epact = (19 * golden + century - leap_centuries - moon + 15) % 30;
    let leaps = in_century / 4;
    let year_rest = in_century % 4;
    let weekday = (32 + 2 * century_rest + 2 * leaps - epact - year_rest) % 7;
    let adjustment = (golden + 11 * epact + 22 * weekday) / 451;
    let month = (epact + weekday - 7 * adjustment + 114) / 31;
    let day = (epact + weekday - 7 * adjustment + 114) % 31 + 1;
    let zero = zero_of(args.site.workbook.date_system());
    number(crate::numbers::float(
        days_from_civil(year, month, day) - zero,
    ))
}

#[derive(Clone, Copy)]
enum Unit {
    Years,
    Months,
    Weeks,
}

/// `YEARS`, `MONTHS` and `WEEKS`: the whole intervals between two dates (mode 0), or the changes
/// of the calendar between them (mode 1), negative when the second is the earlier.
fn interval(args: &mut Args<'_, '_>, unit: Unit) -> Operand {
    let (start, end, mode) = match (args.number(0), args.number(1), args.number(2)) {
        (Ok(start), Ok(end), Ok(mode)) => (start, end, mode),
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
    };
    let (Some((first, _)), Some((last, _))) = (days_of(args, start), days_of(args, end)) else {
        return invalid();
    };
    let calendar = match mode.trunc() {
        0.0 => false,
        1.0 => true,
        _ => return invalid(),
    };
    let (low, high, sign) = if last < first {
        (last, first, -1)
    } else {
        (first, last, 1)
    };
    let (y1, m1, d1) = civil_from_days(low);
    let (y2, m2, d2) = civil_from_days(high);
    let months = (y2 - y1) * 12 + m2 - m1;
    let count = match unit {
        Unit::Years if calendar => y2 - y1,
        Unit::Years => (months - i64::from(d2 < d1)) / 12,
        Unit::Months if calendar => months,
        Unit::Months => months - i64::from(d2 < d1),
        Unit::Weeks if calendar => (high + 3).div_euclid(7) - (low + 3).div_euclid(7),
        Unit::Weeks => (high - low) / 7,
    };
    number(crate::numbers::float(sign * count))
}

#[derive(Clone, Copy)]
enum Weekend {
    /// The days that rest, as bits from Monday.
    Fixed(u8),
    /// The days that rest are given by the argument after the dates.
    Argument,
}

/// The bits of the days that rest, from Monday, that a weekend argument stands for.
fn weekend_mask(args: &mut Args<'_, '_>, at: usize) -> Result<u8, ErrorKind> {
    match args.scalar(at) {
        Value::Text(text) => {
            if text.len() == 7 && text.bytes().all(|b| b == b'0' || b == b'1') {
                let mut mask = 0;
                for (index, byte) in text.bytes().enumerate() {
                    if byte == b'1' {
                        mask |= 1 << (6 - index);
                    }
                }
                Ok(mask)
            } else {
                Err(ErrorKind::Value)
            }
        }
        Value::Error(kind) => Err(kind),
        value => {
            let code = crate::eval::number_of(&value)?;
            if code.fract() != 0.0 {
                return Err(invalid_argument());
            }
            match crate::numbers::whole(code) {
                Some(code @ 1..=7) => {
                    // 1 is Saturday and Sunday, 2 Sunday and Monday, up to 7 Friday and Saturday.
                    let first = (u32::try_from(code).unwrap_or(1) + 4) % 7;
                    Ok((1 << (6 - first)) | (1 << (6 - (first + 1) % 7)))
                }
                Some(code @ 11..=17) => {
                    Ok(1 << (6 - (u32::try_from(code).unwrap_or(11) - 11 + 6) % 7))
                }
                _ => Err(ErrorKind::Value),
            }
        }
    }
}

/// The days that the argument at `at` lists, as days from 1970; a text is `Err:504`.
fn holidays(args: &mut Args<'_, '_>, at: usize, on_text: &str) -> Result<Vec<i64>, ErrorKind> {
    if at >= args.len() || args.missing[at] {
        return Ok(Vec::new());
    }
    let mut found = Vec::new();
    let mut failure: Option<ErrorKind> = None;
    let mut take = |item: Item<'_>| match item {
        Item::Direct(Value::Number(n)) => found.push(*n),
        Item::Cell(ValueRef::Number(n)) => found.push(n),
        Item::Direct(Value::Text(_)) => {
            failure.get_or_insert(ErrorKind::Other(on_text.into()));
        }
        Item::Direct(Value::Error(kind)) => {
            failure.get_or_insert(kind.clone());
        }
        Item::Cell(ValueRef::Error(kind)) => {
            failure.get_or_insert(kind);
        }
        _ => {}
    };
    match args.operand(at) {
        Operand::Scalar(value) => take(Item::Direct(&value)),
        Operand::Area(area) => each_cell(args.site, area, &mut take),
        Operand::Areas(areas) => {
            for area in areas {
                each_cell(args.site, area, &mut take);
            }
        }
        Operand::Array(array) => {
            for value in &array.values {
                take(Item::Cell(super::as_ref(value)));
            }
        }
    }
    if let Some(kind) = failure {
        return Err(kind);
    }
    let mut days = Vec::new();
    for serial in found {
        let (day, _) = days_of(args, serial).ok_or_else(invalid_argument)?;
        days.push(day);
    }
    Ok(days)
}

/// Whether the day `days` from 1970 rests, by weekend or holiday.
fn rests(days: i64, mask: u8, holidays: &[i64]) -> bool {
    // 1970-01-01 was a Thursday; Monday is 0.
    let weekday = (days + 3).rem_euclid(7);
    mask & (1 << (6 - weekday)) != 0 || holidays.contains(&days)
}

fn network_days(args: &mut Args<'_, '_>, weekend: Weekend, holiday_at: usize) -> Operand {
    let (start, end) = match (args.number(0), args.number(1)) {
        (Ok(start), Ok(end)) => (start, end),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let mask = match weekend {
        Weekend::Fixed(mask) => mask,
        Weekend::Argument if args.len() > 2 && !args.missing[2] => match weekend_mask(args, 2) {
            Ok(mask) => mask,
            Err(kind) => return error(kind),
        },
        Weekend::Argument => 0b000_0011,
    };
    let holidays = match holidays(args, holiday_at, super::TEXT_IN_PARAMETERS) {
        Ok(holidays) => holidays,
        Err(kind) => return error(kind),
    };
    let (Some((first, _)), Some((last, _))) = (days_of(args, start), days_of(args, end)) else {
        return invalid();
    };
    let (low, high, sign) = if last < first {
        (last, first, -1)
    } else {
        (first, last, 1)
    };
    // Whole weeks hold the same number of working days; only the rest is walked.
    let total = high - low + 1;
    let per_week = i64::from(7 - mask.count_ones());
    let walked = (high - total % 7 + 1..=high)
        .filter(|day| !rests(*day, mask, &[]))
        .count();
    let mut listed: Vec<i64> = holidays
        .iter()
        .copied()
        .filter(|day| (low..=high).contains(day) && !rests(*day, mask, &[]))
        .collect();
    listed.sort_unstable();
    listed.dedup();
    let worked = total / 7 * per_week + i64::try_from(walked).unwrap_or(0)
        - i64::try_from(listed.len()).unwrap_or(0);
    number(crate::numbers::float(sign * worked))
}

fn work_day(args: &mut Args<'_, '_>, weekend: Weekend, holiday_at: usize) -> Operand {
    let (start, steps) = match (args.number(0), args.number(1)) {
        (Ok(start), Ok(steps)) => (start, steps),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let mask = match weekend {
        Weekend::Fixed(mask) => mask,
        Weekend::Argument if args.len() > 2 && !args.missing[2] => match weekend_mask(args, 2) {
            Ok(mask) => mask,
            Err(kind) => return error(kind),
        },
        Weekend::Argument => 0b000_0011,
    };
    let holidays = match holidays(args, holiday_at, super::INVALID_ARGUMENT) {
        Ok(holidays) => holidays,
        Err(kind) => return error(kind),
    };
    let Some((first, _)) = days_of(args, start) else {
        return invalid();
    };
    if mask == 0x7f {
        return error(if matches!(weekend, Weekend::Argument) {
            ErrorKind::Value
        } else {
            invalid_argument()
        });
    }
    let rounded = if matches!(weekend, Weekend::Argument) {
        steps.floor()
    } else {
        steps.trunc()
    };
    let Some(mut remaining) = crate::numbers::whole(rounded) else {
        return invalid();
    };
    let mut day = first;
    let step = if remaining < 0 { -1 } else { 1 };
    remaining = remaining.saturating_abs();
    if remaining > 1 << 40 {
        return invalid();
    }
    let per_week = i64::from(7 - mask.count_ones());
    if holidays.is_empty() && remaining > 2 * per_week {
        // Whole weeks hold the same number of working days.
        let weeks = (remaining - 1) / per_week - 1;
        let Some(moved) = weeks
            .checked_mul(7)
            .and_then(|days| day.checked_add(step * days))
        else {
            return invalid();
        };
        day = moved;
        remaining -= weeks * per_week;
    }
    let mut guard = 0_u32;
    while remaining > 0 {
        guard += 1;
        if guard > 10_000_000 {
            return invalid();
        }
        day += step;
        if !rests(day, mask, &holidays) {
            remaining -= 1;
        }
    }
    if days_of_serial(args, day).is_none() {
        return invalid();
    }
    let zero = zero_of(args.site.workbook.date_system());
    number(crate::numbers::float(day - zero))
}

/// Whether `days` from 1970 is a date the oracle can hold.
fn days_of_serial(args: &Args<'_, '_>, days: i64) -> Option<i64> {
    let zero = zero_of(args.site.workbook.date_system());
    let limit = i64::from(i32::MAX);
    (-limit - 1..=limit)
        .contains(&(days - zero))
        .then_some(days)
}

/// `DATEVALUE` and `TIMEVALUE`: the date or the time of a text that writes one; anything else is
/// `Err:502`.
fn date_text(args: &mut Args<'_, '_>, time: bool) -> Operand {
    let source = match args.scalar(0) {
        Value::Text(source) => source,
        Value::Error(kind) => return error(kind),
        _ => return invalid(),
    };
    match crate::datetext::parse_parts_with(&source, time) {
        Some((value, true)) if !time => number(value.floor()),
        Some((value, false)) if time => number(whole_seconds(value.rem_euclid(1.0))),
        Some((value, true)) if time && !crate::eval::same(value, value.floor()) => {
            number(whole_seconds(value.rem_euclid(1.0)))
        }
        _ => invalid(),
    }
}

/// A fraction of a day that is a whole number of seconds, without the error of the subtraction
/// that found it.
fn whole_seconds(fraction: f64) -> f64 {
    let seconds = fraction * 86_400.0;
    if (seconds - seconds.round()).abs() < 1e-6 {
        seconds.round() / 86_400.0
    } else {
        fraction
    }
}

/// The days of the month that `DAYS360` of the American method counts for the start `(year,
/// month, day)` and the end of a range that ends on `end_day`: the last day of February counts
/// as the 30th at the start only.
pub(super) fn us_days360_days(start: (i64, i64, i64), end_day: i64) -> (i64, i64) {
    let (year, month, day) = start;
    let start_day = if day == 31 || (month == 2 && crate::dates::is_last_day_of_february(year, day))
    {
        30
    } else {
        day
    };
    let end_day = if end_day == 31 && start_day >= 30 {
        30
    } else {
        end_day
    };
    (start_day, end_day)
}

/// `DAYS360` of the American method from `low` to `high`.
pub(super) fn us_days360(low: i64, high: i64) -> i64 {
    let ((y1, m1, d1), (y2, m2, d2)) = (civil_from_days(low), civil_from_days(high));
    let (d1, d2) = us_days360_days((y1, m1, d1), d2);
    (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1)
}

/// The days between two dates counted with months of 30 days, in the United States way or the
/// European one.
pub(super) fn thirty_day_months(low: i64, high: i64, european: bool) -> i64 {
    let ((y1, m1, mut d1), (y2, m2, mut d2)) = (civil_from_days(low), civil_from_days(high));
    if european {
        d1 = d1.min(30);
        d2 = d2.min(30);
    } else {
        let (first_ends_february, second_ends_february) = (
            m1 == 2 && crate::dates::is_last_day_of_february(y1, d1),
            m2 == 2 && crate::dates::is_last_day_of_february(y2, d2),
        );
        let first_day = d1;
        if first_ends_february && second_ends_february {
            d2 = 30;
        }
        if first_ends_february {
            d1 = 30;
        }
        if d2 == 31 && first_day >= 30 {
            d2 = 30;
        }
        if d1 == 31 {
            d1 = 30;
        }
    }
    (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1)
}

/// Whether the 29th of February of a leap year is between two dates, both included.
fn holds_leap_day(low: i64, high: i64) -> bool {
    let (y1, _, _) = civil_from_days(low);
    let (y2, _, _) = civil_from_days(high);
    (y1..=y2).any(|year| {
        leap(year) && {
            let day = days_from_civil(year, 2, 29);
            low <= day && day <= high
        }
    })
}

fn year_fraction(args: &mut Args<'_, '_>) -> Operand {
    let (start, end) = match (args.number(0), args.number(1)) {
        (Ok(start), Ok(end)) => (start, end),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let basis = if args.len() > 2 {
        match args.scalar(2) {
            Value::Error(kind) => return error(kind),
            value => match crate::eval::number_of(&value) {
                Ok(basis) => basis.trunc(),
                Err(_) => return invalid(),
            },
        }
    } else {
        0.0
    };
    let (Some((first, _)), Some((last, _))) = (days_of(args, start), days_of(args, end)) else {
        return invalid();
    };
    let (low, high) = if last < first {
        (last, first)
    } else {
        (first, last)
    };
    match fraction_of_year(low, high, basis) {
        Some(fraction) => number(fraction),
        None => invalid(),
    }
}

/// The years between two days, from the earlier to the later, counted by `basis`: `0` and `4` with
/// months of 30 days, `1` as the days of the years they are in, `2` and `3` with years of 360 and
/// 365 days; `None` for another basis.
pub(super) fn fraction_of_year(low: i64, high: i64, basis: f64) -> Option<f64> {
    let span = count_float(high - low);
    let (y1, m1, d1) = civil_from_days(low);
    let (y2, _, _) = civil_from_days(high);
    let fraction = match basis {
        0.0 => count_float(thirty_day_months(low, high, false)) / 360.0,
        4.0 => count_float(thirty_day_months(low, high, true)) / 360.0,
        2.0 => span / 360.0,
        3.0 => span / 365.0,
        1.0 => {
            let year_length = if y1 == y2 {
                count_float(days_in_year(y1))
            } else if y2 == y1 + 1 && high <= days_from_civil(y2, m1, d1.min(days_in_month(y2, m1)))
            {
                if holds_leap_day(low, high) {
                    366.0
                } else {
                    365.0
                }
            } else {
                let years = y2 - y1 + 1;
                let days: i64 = (y1..=y2).map(days_in_year).sum();
                count_float(days) / count_float(years)
            };
            span / year_length
        }
        _ => return None,
    };
    Some(fraction)
}

fn count_float(count: i64) -> f64 {
    crate::numbers::float(count)
}
