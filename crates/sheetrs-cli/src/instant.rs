//! The instant that `--now` names.

/// Reads the moment of `--now`: a serial date, or an ISO 8601 timestamp (`2026-11-27T14:30:00-05:00`,
/// `2026-11-27 19:30Z`, `2026-11-27`) whose offset, `Z` or none (UTC), is applied to give the serial of the instant in UTC.
///
/// # Errors
///
/// The text to print when the value is neither a finite serial nor a timestamp.
pub fn moment(text: &str) -> Result<f64, String> {
    const MESSAGE: &str = "--now is a serial date or a timestamp such as 2026-11-27T14:30:00-05:00";
    if let Ok(serial) = text.parse::<f64>() {
        return if serial.is_finite() {
            Ok(serial)
        } else {
            Err(MESSAGE.to_owned())
        };
    }
    let number = |part: &str, digits: usize| -> Option<i64> {
        (part.len() == digits && part.bytes().all(|byte| byte.is_ascii_digit()))
            .then(|| part.parse().ok())?
    };
    let parse = || -> Option<f64> {
        let (date, rest) = match text.split_once(['T', ' ']) {
            Some((date, rest)) => (date, Some(rest)),
            None => (text, None),
        };
        let mut parts = date.splitn(3, '-');
        let (year, month, day) = (
            number(parts.next()?, 4)?,
            number(parts.next()?, 2)?,
            number(parts.next()?, 2)?,
        );
        let leap = year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);
        let month_days = match month {
            1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
            4 | 6 | 9 | 11 => 30,
            2 if leap => 29,
            2 => 28,
            _ => return None,
        };
        if year < 1 || !(1..=month_days).contains(&day) {
            return None;
        }
        let mut seconds = 0.0;
        let mut offset = 0;
        if let Some(rest) = rest {
            let (clock, zone) = match rest.find(['Z', '+', '-']) {
                Some(at) => rest.split_at(at),
                None => (rest, ""),
            };
            let mut parts = clock.splitn(3, ':');
            let hour = number(parts.next()?, 2)?;
            let minute = number(parts.next()?, 2)?;
            let second = parts.next().unwrap_or("00");
            let (whole, fraction) = second.split_once('.').unwrap_or((second, "0"));
            let whole = number(whole, 2)?;
            if fraction.is_empty() || !fraction.bytes().all(|byte| byte.is_ascii_digit()) {
                return None;
            }
            let second_value = f64::from(i32::try_from(whole).ok()?)
                + format!("0.{fraction}").parse::<f64>().ok()?;
            if hour > 23 || minute > 59 || whole > 59 {
                return None;
            }
            seconds = f64::from(i32::try_from(hour * 3600 + minute * 60).ok()?) + second_value;
            offset = match zone {
                "" | "Z" => 0,
                _ => {
                    let sign = if zone.starts_with('-') { -1 } else { 1 };
                    let digits = zone[1..].replace(':', "");
                    let (hours, minutes) = match digits.len() {
                        2 => (number(&digits, 2)?, 0),
                        4 => (number(&digits[..2], 2)?, number(&digits[2..], 2)?),
                        _ => return None,
                    };
                    if hours > 23 || minutes > 59 {
                        return None;
                    }
                    sign * (hours * 60 + minutes)
                }
            };
        }
        let days = days_from_civil(year, month, day) + 25_569;
        let instant = f64::from(i32::try_from(days).ok()?) * 86_400.0 + seconds
            - f64::from(i32::try_from(offset * 60).ok()?);
        Some(instant / 86_400.0)
    };
    parse().ok_or_else(|| MESSAGE.to_owned())
}

/// The days from 1970-01-01 to the civil date.
fn days_from_civil(year: i64, month: i64, day: i64) -> i64 {
    let year = if month <= 2 { year - 1 } else { year };
    let era = year.div_euclid(400);
    let of_era = year - era * 400;
    let shifted = (month + 9) % 12;
    let of_year = (153 * shifted + 2) / 5 + day - 1;
    let of_day = of_era * 365 + of_era / 4 - of_era / 100 + of_year;
    era * 146_097 + of_day - 719_468
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn moment_reads_serials_and_timestamps() {
        assert_eq!(moment("46000.5"), Ok(46_000.5));
        // 1970-01-01 is serial 25569; the offset moves the instant to UTC.
        assert_eq!(moment("1970-01-01"), Ok(25_569.0));
        assert_eq!(moment("1970-01-01T12:00:00Z"), Ok(25_569.5));
        assert_eq!(moment("1970-01-01 12:00"), Ok(25_569.5));
        assert_eq!(moment("1970-01-01T07:00:00-05:00"), Ok(25_569.5));
        assert_eq!(moment("1970-01-01T17:30+0530"), Ok(25_569.5));
        assert_eq!(
            moment("1970-01-01T12:00:00.5Z"),
            Ok(25_569.5 + 0.5 / 86_400.0)
        );
        assert_eq!(moment("2024-02-29"), Ok(45_351.0));
        for bad in [
            "x",
            "NaN",
            "2026-13-01",
            "2026-11-27T25:00",
            "2026-11-27T10:00+5",
            "2026-1-1",
        ] {
            assert!(moment(bad).is_err(), "{bad}");
        }
    }

    #[test]
    fn civil_dates() {
        assert_eq!(days_from_civil(1970, 1, 1), 0);
        assert_eq!(days_from_civil(2026, 11, 23), 20_780);
    }
}
