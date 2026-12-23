//! The date and time functions of the catalog.

use sheetrs_core::ErrorKind;

use super::{Args, Operand, Run, count_arg, days_of, error, invalid, number, office_date, snap};
use crate::dates::{civil_from_days, days_from_civil};
use crate::eval::same;

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these date and time functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "DAY" => (1, 1, day),
        "HOUR" => (1, 1, |a| time_part(a, 3_600, 24)),
        "MINUTE" => (1, 1, |a| time_part(a, 60, 60)),
        "SECOND" => (1, 1, |a| time_part(a, 1, 60)),
        "WEEKDAY" => (1, 2, weekday),
        "TIME" => (3, 3, time),
        "DAYS" => (2, 2, days),
        "EDATE" => (2, 2, |a| months_from(a, false)),
        "EOMONTH" => (2, 2, |a| months_from(a, true)),
        "WEEKNUM" | "WEEKNUM_EXCEL2003" => (1, 2, week_number),
        "WEEKNUM_OOO" => (2, 2, week_number_ooo),
        "ISOWEEKNUM" => (1, 1, |a| week_of(a, Some(21))),
        "DATEDIF" => (3, 3, datedif),
        _ => return None,
    })
}

/// Whether the function of the catalog called `name` is calculated for each item of an array.
pub(super) fn maps(name: &str) -> bool {
    matches!(
        name,
        "DAY"
            | "HOUR"
            | "MINUTE"
            | "SECOND"
            | "WEEKDAY"
            | "TIME"
            | "DAYS"
            | "EDATE"
            | "EOMONTH"
            | "WEEKNUM"
            | "WEEKNUM_EXCEL2003"
            | "ISOWEEKNUM"
            | "DATEDIF"
    )
}

fn day(args: &mut Args<'_, '_>) -> Operand {
    let serial = match args.number(0) {
        Ok(serial) => serial,
        Err(kind) => return error(kind),
    };
    // The office has no day for a serial whose days overflow 32 bits, unlike its month and year.
    if days_of(args, serial)
        .is_none_or(|(_, since_first_day)| since_first_day > i64::from(i32::MAX))
    {
        return invalid();
    }
    let Some((_, _, day)) = office_date(args, serial) else {
        return invalid();
    };
    number(crate::numbers::float(day))
}

/// The hours, minutes or seconds of the time of a serial: the hours and minutes of the day
/// without their decimals, and the seconds rounded to the second, modulo `modulus`.
fn time_part(args: &mut Args<'_, '_>, unit: i64, modulus: i64) -> Operand {
    let serial = match args.number(0) {
        Ok(serial) => serial,
        Err(kind) => return error(kind),
    };
    let fraction = serial - serial.floor();
    let scaled = snap(fraction * 86_400.0 / f64::from(i32::try_from(unit).unwrap_or(1)));
    let counted = if unit == 1 {
        scaled.round()
    } else {
        scaled.floor()
    };
    let Some(whole) = crate::numbers::whole(counted) else {
        return invalid();
    };
    number(crate::numbers::float(whole % modulus))
}

fn weekday(args: &mut Args<'_, '_>) -> Operand {
    let (serial, kind) = match (args.number(0), count_arg(args, 1, 1.0)) {
        (Ok(serial), Ok(kind)) => (serial, kind),
        (Err(failure), _) | (_, Err(failure)) => return error(failure),
    };
    let Some((days, _)) = days_of(args, serial) else {
        return invalid();
    };
    let sunday_first = sunday_first(days);
    let kind = crate::numbers::whole(kind.floor()).unwrap_or(i64::MIN);
    let counted = match kind {
        1 | 17 => sunday_first + 1,
        2 | 11 => (sunday_first + 6) % 7 + 1,
        3 => (sunday_first + 6) % 7,
        12..=16 => (sunday_first + 7 - (kind - 10)) % 7 + 1,
        _ => return invalid(),
    };
    number(crate::numbers::float(counted))
}

/// `TIME`: the fraction of a day that the hours, minutes and seconds make, wrapped to one day.
fn time(args: &mut Args<'_, '_>) -> Operand {
    let (hours, minutes, seconds) = match (args.number(0), args.number(1), args.number(2)) {
        (Ok(h), Ok(m), Ok(s)) => (h, m, s),
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
    };
    let total = hours * 3_600.0 + minutes * 60.0 + seconds;
    if !total.is_finite() {
        return error(ErrorKind::Num);
    }
    if total < 0.0 {
        return invalid();
    }
    number((total - (total / 86_400.0).floor() * 86_400.0) / 86_400.0)
}

/// `DAYS`: the difference between two serials.
fn days(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), args.number(1)) {
        (Ok(end), Ok(start)) => number(end - start),
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

/// `EDATE` and `EOMONTH`: the date some months after another, on the same day of the month or
/// at the end of its month.
fn months_from(args: &mut Args<'_, '_>, end_of_month: bool) -> Operand {
    let (serial, months) = match (args.number(0), args.number(1)) {
        (Ok(serial), Ok(months)) => (serial, months),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let Some((days, _)) = days_of(args, serial) else {
        return invalid();
    };
    // Beyond this many months the year is out of range whatever the date, and the sum stays small.
    let Some(months) = crate::numbers::whole(months).filter(|count| count.abs() <= 1_000_000)
    else {
        return invalid();
    };
    let (year, month, day) = civil_from_days(days);
    let total = year * 12 + month - 1 + months;
    let (year, month) = (total.div_euclid(12), total.rem_euclid(12) + 1);
    if !(0..=32_767).contains(&year) {
        return invalid();
    }
    let last = civil_from_days(days_from_civil(year, month + 1, 1) - 1).2;
    let target = days_from_civil(year, month, if end_of_month { last } else { day.min(last) });
    let zero = crate::dates::zero_of(args.site.workbook.date_system());
    number(crate::numbers::float(target - zero))
}

/// `WEEKNUM`.
fn week_number(args: &mut Args<'_, '_>) -> Operand {
    let kind = match count_arg(args, 1, 1.0) {
        Ok(kind) => kind,
        Err(failure) => return error(failure),
    };
    week_of(args, crate::numbers::whole(kind.floor()))
}

/// `WEEKNUM_OOO`: the week that begins on Sunday and holds the 1st of January for the mode 1, and
/// the ISO week for any other.
fn week_number_ooo(args: &mut Args<'_, '_>) -> Operand {
    let mode = match args.number(1) {
        Ok(mode) => mode.trunc(),
        Err(kind) => return error(kind),
    };
    week_of(args, Some(if same(mode, 1.0) { 1 } else { 21 }))
}

/// The week of the date in the first argument, of the system `kind` (1 and 17 begin on Sunday, 2
/// and 11 on Monday, 12 to 16 `kind - 10` days after Sunday, 21 is the ISO one); `None` is no
/// system.
fn week_of(args: &mut Args<'_, '_>, kind: Option<i64>) -> Operand {
    let serial = match args.number(0) {
        Ok(serial) => serial,
        Err(failure) => return error(failure),
    };
    let Some((days, _)) = days_of(args, serial) else {
        return invalid();
    };
    let Some(kind) = kind else {
        return invalid();
    };
    let (year, _, _) = civil_from_days(days);
    let week = match kind {
        21 => iso_week(days),
        1 | 17 => counted_week(days, year, 0),
        2 | 11 => counted_week(days, year, 1),
        12..=16 => counted_week(days, year, kind - 10),
        _ => return invalid(),
    };
    number(crate::numbers::float(week))
}

/// The day of the week of `days` after 1970-01-01, from Sunday as 0.
fn sunday_first(days: i64) -> i64 {
    (days + 4).rem_euclid(7)
}

/// The first day of the week, beginning on `start`, that holds the first of January of `year`.
fn first_week_start(year: i64, start: i64) -> i64 {
    let first = days_from_civil(year, 1, 1);
    first - (sunday_first(first) - start).rem_euclid(7)
}

/// The week of a date where the week that holds the first of January is the first one.
fn counted_week(days: i64, year: i64, start: i64) -> i64 {
    if days >= first_week_start(year + 1, start) {
        1
    } else {
        (days - first_week_start(year, start)) / 7 + 1
    }
}

/// The ISO week: the one that holds the Thursday decides the year.
fn iso_week(days: i64) -> i64 {
    let thursday = days + 3 - (sunday_first(days) + 6) % 7;
    let (year, _, _) = civil_from_days(thursday);
    (thursday - days_from_civil(year, 1, 1)) / 7 + 1
}

/// `DATEDIF`: the whole years, months or days between two dates.
fn datedif(args: &mut Args<'_, '_>) -> Operand {
    let (start, end) = match (args.number(0), args.number(1)) {
        (Ok(start), Ok(end)) => (start, end),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let unit = match super::text(args, 2) {
        Ok(unit) => unit.to_uppercase(),
        Err(kind) => return error(kind),
    };
    let (Some((first, _)), Some((last, _))) = (days_of(args, start), days_of(args, end)) else {
        return invalid();
    };
    if last < first {
        return invalid();
    }
    if last == first {
        return number(0.0);
    }
    let (y1, m1, d1) = civil_from_days(first);
    let (y2, m2, d2) = civil_from_days(last);
    let months = (y2 - y1) * 12 + m2 - m1 - i64::from(d2 < d1);
    let counted = match unit.as_str() {
        "Y" => months.div_euclid(12),
        "M" => months,
        "D" => last - first,
        "MD" => {
            if d2 >= d1 {
                d2 - d1
            } else {
                let previous = civil_from_days(days_from_civil(y2, m2, 1) - 1).2;
                d2 + previous - d1
            }
        }
        "YM" => months.rem_euclid(12),
        "YD" => {
            let on = |year: i64| {
                let last = civil_from_days(days_from_civil(year, m1 + 1, 1) - 1).2;
                days_from_civil(year, m1, d1.min(last))
            };
            let anniversary = if on(y2) > last { on(y2 - 1) } else { on(y2) };
            last - anniversary
        }
        _ => return invalid(),
    };
    number(crate::numbers::float(counted))
}
