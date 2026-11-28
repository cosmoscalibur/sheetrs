//! The offset from UTC of a time zone of the IANA database at a moment, read from the compiled
//! zone files of the system (`TZif`). The database is a service of the operating system, so a
//! target without it (WebAssembly, and Windows, which has no zone files) refuses a zone by name
//! and takes `--utc-offset`.

use std::time::{SystemTime, UNIX_EPOCH};

/// The offset, in minutes east of UTC, that the zone `name` has now.
///
/// # Errors
///
/// The text to print when the name is not a zone of the database, the database is not on the
/// system or the file does not read.
pub fn offset_minutes_now(name: &str) -> Result<i32, String> {
    let seconds = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map_err(|_| "the clock of the system is before 1970".to_owned())
        .and_then(|elapsed| {
            i64::try_from(elapsed.as_secs())
                .map_err(|_| "the clock of the system is out of range".to_owned())
        })?;
    offset_minutes(name, seconds)
}

/// The offset, in minutes east of UTC, that the zone `name` has at `unix` seconds.
///
/// # Errors
///
/// As [`offset_minutes_now`].
pub fn offset_minutes(name: &str, unix: i64) -> Result<i32, String> {
    let bytes = zone_file(name)?;
    let seconds =
        utc_offset_at(&bytes, unix).map_err(|reason| format!("the zone {name:?}: {reason}"))?;
    Ok(i32::try_from(seconds / 60).unwrap_or(0))
}

#[cfg(not(any(target_family = "wasm", windows)))]
fn zone_file(name: &str) -> Result<Vec<u8>, String> {
    let valid = !name.is_empty()
        && !name.starts_with('/')
        && name
            .split('/')
            .all(|part| !part.is_empty() && part != "." && part != "..");
    if !valid {
        return Err(format!("{name:?} is not the name of a time zone"));
    }
    let directory = std::env::var("TZDIR").unwrap_or_else(|_| "/usr/share/zoneinfo".to_owned());
    let path = std::path::Path::new(&directory).join(name);
    std::fs::read(&path).map_err(|error| {
        format!(
            "the time zone {name:?} cannot be read from {}: {error}; give --utc-offset",
            path.display()
        )
    })
}

#[cfg(any(target_family = "wasm", windows))]
fn zone_file(name: &str) -> Result<Vec<u8>, String> {
    Err(format!(
        "this target has no time zone database for {name:?}; give --utc-offset"
    ))
}

fn be32(bytes: &[u8], at: usize) -> Result<i64, String> {
    bytes
        .get(at..at + 4)
        .and_then(|slice| <[u8; 4]>::try_from(slice).ok())
        .map(|array| i64::from(i32::from_be_bytes(array)))
        .ok_or_else(|| "the file is cut short".to_owned())
}

fn be64(bytes: &[u8], at: usize) -> Result<i64, String> {
    bytes
        .get(at..at + 8)
        .and_then(|slice| <[u8; 8]>::try_from(slice).ok())
        .map(i64::from_be_bytes)
        .ok_or_else(|| "the file is cut short".to_owned())
}

/// The counts of a block of a `TZif` file, in the order of its header.
struct Counts {
    times: usize,
    types: usize,
    chars: usize,
    leaps: usize,
    standard: usize,
    universal: usize,
}

fn counts(bytes: &[u8], at: usize) -> Result<Counts, String> {
    if bytes.get(at..at + 4) != Some(b"TZif") {
        return Err("it is not a compiled zone".to_owned());
    }
    let field = |index: usize| {
        be32(bytes, at + 20 + 4 * index)
            .and_then(|count| usize::try_from(count).map_err(|_| "a count is negative".to_owned()))
    };
    Ok(Counts {
        universal: field(0)?,
        standard: field(1)?,
        leaps: field(2)?,
        times: field(3)?,
        types: field(4)?,
        chars: field(5)?,
    })
}

/// The offset in seconds that the zone of a `TZif` file (version 2 or later) has at `unix`.
fn utc_offset_at(bytes: &[u8], unix: i64) -> Result<i64, String> {
    let first = counts(bytes, 0)?;
    if bytes.get(4).is_none_or(|version| *version < b'2') {
        return Err("only the files of version 2 or later are read".to_owned());
    }
    // The block of 32-bit times is skipped for the one with 64-bit times.
    let skipped = 44
        + first.times * 5
        + first.types * 6
        + first.chars
        + first.leaps * 8
        + first.standard
        + first.universal;
    let block = counts(bytes, skipped)?;
    let times = skipped + 44;
    let indexes = times + block.times * 8;
    let types = indexes + block.times;
    let end =
        types + block.types * 6 + block.chars + block.leaps * 12 + block.standard + block.universal;
    let type_offset = |index: usize| -> Result<(i64, bool), String> {
        let at = types + index * 6;
        Ok((
            be32(bytes, at)?,
            bytes.get(at + 4).is_some_and(|dst| *dst != 0),
        ))
    };
    let mut after_last = None;
    let mut chosen: Option<usize> = None;
    if block.times > 0 {
        let first_time = be64(bytes, times)?;
        let last_time = be64(bytes, times + (block.times - 1) * 8)?;
        if unix < first_time {
            // Before the first transition: the first type that is not summer time.
            let mut found = 0;
            for index in 0..block.types {
                if !type_offset(index)?.1 {
                    found = index;
                    break;
                }
            }
            chosen = Some(found);
        } else if unix >= last_time {
            after_last = Some(usize::from(
                *bytes
                    .get(indexes + block.times - 1)
                    .ok_or("the file is cut short")?,
            ));
        } else {
            let (mut low, mut high) = (0, block.times - 1);
            while high - low > 1 {
                let middle = usize::midpoint(low, high);
                if be64(bytes, times + middle * 8)? <= unix {
                    low = middle;
                } else {
                    high = middle;
                }
            }
            chosen = Some(usize::from(
                *bytes.get(indexes + low).ok_or("the file is cut short")?,
            ));
        }
    }
    let footer = bytes
        .get(end..)
        .and_then(|rest| rest.strip_prefix(b"\n"))
        .and_then(|rest| {
            rest.iter()
                .position(|byte| *byte == b'\n')
                .map(|stop| &rest[..stop])
        })
        .map(|text| String::from_utf8_lossy(text).into_owned())
        .unwrap_or_default();
    if let Some(index) = chosen {
        return Ok(type_offset(index)?.0);
    }
    if block.times == 0 || after_last.is_some() {
        if footer.is_empty() {
            let index = after_last.unwrap_or(0);
            return Ok(type_offset(index)?.0);
        }
        return posix_offset(&footer, unix);
    }
    Ok(type_offset(0)?.0)
}

/// A cursor over the rule of the end of a `TZif` file (`EST5EDT,M3.2.0,M11.1.0`).
struct Rule<'a> {
    text: &'a [u8],
    at: usize,
}

impl Rule<'_> {
    fn peek(&self) -> Option<u8> {
        self.text.get(self.at).copied()
    }

    fn name(&mut self) -> Result<(), String> {
        if self.peek() == Some(b'<') {
            while self.peek().is_some_and(|byte| byte != b'>') {
                self.at += 1;
            }
            self.at += 1;
        } else {
            let start = self.at;
            while self.peek().is_some_and(|byte| byte.is_ascii_alphabetic()) {
                self.at += 1;
            }
            if self.at - start < 3 {
                return Err("the rule has no name of a zone".to_owned());
            }
        }
        Ok(())
    }

    fn number(&mut self) -> Result<i64, String> {
        let start = self.at;
        while self.peek().is_some_and(|byte| byte.is_ascii_digit()) {
            self.at += 1;
        }
        std::str::from_utf8(&self.text[start..self.at])
            .ok()
            .and_then(|digits| digits.parse().ok())
            .ok_or_else(|| "the rule has a number that does not read".to_owned())
    }

    /// `[+-]hh[:mm[:ss]]` in seconds.
    fn time(&mut self) -> Result<i64, String> {
        let sign = match self.peek() {
            Some(b'-') => {
                self.at += 1;
                -1
            }
            Some(b'+') => {
                self.at += 1;
                1
            }
            _ => 1,
        };
        let mut seconds = self.number()? * 3600;
        for unit in [60, 1] {
            if self.peek() == Some(b':') {
                self.at += 1;
                seconds += self.number()? * unit;
            }
        }
        Ok(sign * seconds)
    }

    /// `Mm.w.d[/time]`: the month, the week of it (5 is the last) and the day of the week, with
    /// the time of the day that it happens at.
    fn day(&mut self) -> Result<(i64, i64, i64, i64), String> {
        if self.peek() != Some(b'M') {
            return Err("only the rules of the form Mm.w.d are read".to_owned());
        }
        self.at += 1;
        let month = self.number()?;
        self.at += 1;
        let week = self.number()?;
        self.at += 1;
        let weekday = self.number()?;
        let time = if self.peek() == Some(b'/') {
            self.at += 1;
            self.time()?
        } else {
            7200
        };
        Ok((month, week, weekday, time))
    }
}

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

/// The year of the civil date that is `days` after 1970-01-01.
fn year_of(days: i64) -> i64 {
    let shifted = days + 719_468;
    let era = shifted.div_euclid(146_097);
    let of_era = shifted - era * 146_097;
    let year_of_era = (of_era - of_era / 1460 + of_era / 36_524 - of_era / 146_096) / 365;
    let of_year = of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let month = (5 * of_year + 2) / 153;
    year_of_era + era * 400 + i64::from(month >= 10)
}

/// The moment, in seconds from the epoch as local time reads it, of the day `(month, week,
/// weekday, time)` of `year`.
fn local_moment(year: i64, (month, week, weekday, time): (i64, i64, i64, i64)) -> i64 {
    let first = days_from_civil(year, month, 1);
    // 1970-01-01 was a Thursday, the fourth day of a week that starts on Sunday.
    let first_weekday = (first + 4).rem_euclid(7);
    let mut day = first + (weekday - first_weekday).rem_euclid(7) + (week - 1) * 7;
    let next_month = if month == 12 {
        days_from_civil(year + 1, 1, 1)
    } else {
        days_from_civil(year, month + 1, 1)
    };
    while day >= next_month {
        day -= 7;
    }
    day * 86_400 + time
}

/// The offset in seconds that the rule `text` gives at `unix`.
fn posix_offset(text: &str, unix: i64) -> Result<i64, String> {
    let mut rule = Rule {
        text: text.as_bytes(),
        at: 0,
    };
    rule.name()?;
    let standard = -rule.time()?;
    if rule.peek().is_none() {
        return Ok(standard);
    }
    rule.name()?;
    let summer = if matches!(rule.peek(), Some(b',') | None) {
        standard + 3600
    } else {
        -rule.time()?
    };
    if rule.peek() != Some(b',') {
        return Err("the rule has no days for summer time".to_owned());
    }
    rule.at += 1;
    let start = rule.day()?;
    if rule.peek() != Some(b',') {
        return Err("the rule has no end of summer time".to_owned());
    }
    rule.at += 1;
    let end = rule.day()?;
    let year = year_of((unix + standard).div_euclid(86_400));
    // The start is in standard time and the end in summer time.
    let started = local_moment(year, start) - standard;
    let ended = local_moment(year, end) - summer;
    let in_summer = if started < ended {
        (started..ended).contains(&unix)
    } else {
        !(ended..started).contains(&unix)
    };
    Ok(if in_summer { summer } else { standard })
}

#[cfg(test)]
mod tests {
    use super::*;

    /// One block of a file of version 2 with no transition and one type of the given offset.
    fn block(offset: i32) -> Vec<u8> {
        let mut out = b"TZif2".to_vec();
        out.extend([0; 15]);
        // Universal, standard, leap, times, types and characters.
        for count in [0_u32, 0, 0, 0, 1, 4] {
            out.extend(count.to_be_bytes());
        }
        out.extend(offset.to_be_bytes());
        out.extend([0, 0]);
        out.extend(b"XYZ\0");
        out
    }

    /// A file of version 2 with no transition, one type of the given offset and the rule.
    fn file(offset: i32, rule: &str) -> Vec<u8> {
        let mut bytes = block(offset);
        bytes.extend(block(offset));
        bytes.extend(b"\n");
        bytes.extend(rule.as_bytes());
        bytes.extend(b"\n");
        bytes
    }

    #[test]
    fn fixed_and_summer_time_rules() {
        // A zone with no transitions takes the rule: here, minutes east are -(hours west).
        let utc = |year: i64, month: i64, day: i64, hour: i64| {
            days_from_civil(year, month, day) * 86_400 + hour * 3600
        };
        let india = file(19_800, "<+0530>-5:30");
        assert_eq!(utc_offset_at(&india, utc(2026, 11, 1, 0)), Ok(19_800));
        // The United States: summer time from the second Sunday of March at 2:00 local standard
        // time to the first Sunday of November at 2:00 local summer time.
        let east = file(-18_000, "EST5EDT,M3.2.0,M11.1.0");
        assert_eq!(utc_offset_at(&east, utc(2026, 3, 8, 6)), Ok(-18_000));
        assert_eq!(utc_offset_at(&east, utc(2026, 3, 8, 8)), Ok(-14_400));
        assert_eq!(utc_offset_at(&east, utc(2026, 7, 1, 0)), Ok(-14_400));
        assert_eq!(utc_offset_at(&east, utc(2026, 11, 1, 5)), Ok(-14_400));
        assert_eq!(utc_offset_at(&east, utc(2026, 11, 1, 7)), Ok(-18_000));
        // The southern hemisphere starts in spring and ends in autumn: summer is the new year.
        let south = file(-10_800, "<-03>3<-02>,M10.1.0/0,M2.3.0/0");
        assert_eq!(utc_offset_at(&south, utc(2026, 1, 15, 12)), Ok(-7_200));
        assert_eq!(utc_offset_at(&south, utc(2026, 7, 15, 12)), Ok(-10_800));
        // The last Sunday of a month (week 5) is the last one even in a month of four.
        let europe = file(3_600, "CET-1CEST,M3.5.0,M10.5.0/3");
        assert_eq!(utc_offset_at(&europe, utc(2026, 3, 29, 0)), Ok(3_600));
        assert_eq!(utc_offset_at(&europe, utc(2026, 3, 29, 2)), Ok(7_200));
        assert_eq!(utc_offset_at(&europe, utc(2026, 10, 25, 0)), Ok(7_200));
        assert_eq!(utc_offset_at(&europe, utc(2026, 10, 25, 1)), Ok(3_600));
    }

    /// The files of the system, where there are: the zones of a transition list that ends in a rule
    /// and of one that holds the transitions of the years.
    #[test]
    fn zones_of_the_system() {
        if !std::path::Path::new("/usr/share/zoneinfo/America/New_York").exists() {
            return;
        }
        let utc = |year: i64, month: i64, day: i64| days_from_civil(year, month, day) * 86_400;
        assert_eq!(
            offset_minutes("America/New_York", utc(2026, 7, 1)),
            Ok(-240)
        );
        assert_eq!(
            offset_minutes("America/New_York", utc(2026, 1, 1)),
            Ok(-300)
        );
        assert_eq!(
            offset_minutes("America/New_York", utc(2090, 7, 1)),
            Ok(-240)
        );
        assert_eq!(
            offset_minutes("America/New_York", utc(1990, 1, 1)),
            Ok(-300)
        );
        assert_eq!(offset_minutes("Asia/Kolkata", utc(2026, 7, 1)), Ok(330));
    }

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
    fn names_and_files_that_are_not_zones() {
        assert!(offset_minutes("../etc/passwd", 0).is_err());
        assert!(offset_minutes("/etc/passwd", 0).is_err());
        assert!(offset_minutes("", 0).is_err());
        assert!(utc_offset_at(b"not a zone", 0).is_err());
        assert!(utc_offset_at(b"TZif2", 0).is_err());
    }

    #[test]
    fn civil_dates() {
        assert_eq!(days_from_civil(1970, 1, 1), 0);
        assert_eq!(days_from_civil(2026, 11, 23), 20_780);
        for days in [-1, 0, 59, 60, 11_016, 20_780, 20_454] {
            let year = year_of(days);
            assert!(days_from_civil(year, 1, 1) <= days && days < days_from_civil(year + 1, 1, 1));
        }
    }
}
