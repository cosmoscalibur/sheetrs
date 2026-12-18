//! Serial numbers of calendar dates.

use crate::DateSystem;

/// Days from the serial zero date of the 1900 system (1899-12-30) back to 1970-01-01.
const EPOCH_TO_1900_ZERO: i64 = 25_569;
/// Days from the serial zero date of the 1904 system (1904-01-01) back to 1970-01-01.
const EPOCH_TO_1904_ZERO: i64 = 24_107;

impl DateSystem {
    /// The serial number of a calendar date of the proleptic Gregorian calendar,
    /// or `None` when the date does not exist.
    ///
    /// A [`DateSystem::Custom`] counts days from its own zero date.
    ///
    /// The 1900 system counts days from 1899-12-30, so 1900-03-01 is 61 and the
    /// non-existent 1900-02-29 is rejected. A year whose serial does not fit in 64 bits has none.
    #[must_use]
    pub fn serial_of_date(self, year: i64, month: u32, day: u32) -> Option<i64> {
        self.serial_of_epoch_day(days_from_civil(year, month, day)?)
    }

    /// The serial number of the day that is `epoch_days` days after 1970-01-01 (before it when
    /// negative), or `None` when it does not fit in 64 bits.
    #[must_use]
    pub fn serial_of_epoch_day(self, epoch_days: i64) -> Option<i64> {
        epoch_days.checked_add(match self {
            Self::Date1900 => EPOCH_TO_1900_ZERO,
            Self::Date1904 => EPOCH_TO_1904_ZERO,
            Self::Custom { zero } => zero.checked_neg()?,
        })
    }
}

/// The quotient of `year` by `divisor` as the date class of `LibreOffice` takes it: the one of a
/// division that truncates towards zero, less one for a negative year between `-divisor` and zero.
fn office_quotient(year: i64, divisor: i64) -> i64 {
    let quotient = year / divisor;
    if year < 0 && year > -divisor {
        quotient - 1
    } else {
        quotient
    }
}

/// Whether `LibreOffice` counts February of `year` as 29 days when it counts the days of the year
/// (truncated remainders, so that the leap years before 1 are the multiples of 4).
fn office_counts_leap_day(year: i64) -> bool {
    year % 4 == 0 && (year % 100 != 0 || year % 400 == 0)
}

/// Whether `LibreOffice` accepts 29 February in `year`: a year before 1 is leap when the one after
/// it would be.
fn office_accepts_leap_day(year: i64) -> bool {
    office_counts_leap_day(if year < 0 { year + 1 } else { year })
}

/// The day count of the date class of `LibreOffice`: the days from the start of its calendar to
/// the date, which for the years from 1 are those of the proleptic Gregorian calendar and before
/// them are not.
fn office_days(year: i64, month: u32, day: u32) -> Option<i64> {
    const BEFORE_MONTH: [i64; 12] = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334];
    let before = *BEFORE_MONTH.get(usize::try_from(month.checked_sub(1)?).ok()?)?;
    let leap = i64::from(month > 2 && office_counts_leap_day(year));
    let years = year.checked_sub(1)?;
    years
        .checked_mul(365)?
        .checked_add(office_quotient(years, 4))?
        .checked_sub(office_quotient(years, 100))?
        .checked_add(office_quotient(years, 400))?
        .checked_add(before + leap + i64::from(day))
}

impl DateSystem {
    /// The serial number of a date as the oracle gives it to the date of a cell of type `d` of an
    /// XLSX worksheet, or `None` when it refuses the date.
    ///
    /// For the years from 1 it is [`DateSystem::serial_of_date`]. Before year 1 the date class of
    /// `LibreOffice` is not a calendar: the days of the years count with truncated divisions,
    /// except that the quotient of a negative year that is closer to zero than the divisor is one
    /// less, and the February of a year counts its days by the leap years of the divisions but
    /// accepts the 29th in the years that precede a multiple of 4 (so `-0001-02-29` is accepted
    /// and has the day of 1 March). The rule reproduces every date of the observations
    /// (`xlsx_dates_before_year_one.tsv`, `xlsx_jan1_years_before_one.tsv`).
    #[must_use]
    pub fn serial_of_office_date(self, year: i64, month: u32, day: u32) -> Option<i64> {
        if year > 0 {
            return self.serial_of_date(year, month, day);
        }
        let limit = match month {
            2 if office_accepts_leap_day(year) => 29,
            _ => days_in_month(1, month)?,
        };
        if day == 0 || day > limit {
            return None;
        }
        let epoch_days = office_days(year, month, day)? - office_days(1970, 1, 1)?;
        self.serial_of_epoch_day(epoch_days)
    }
}

fn is_leap_year(year: i64) -> bool {
    year % 4 == 0 && (year % 100 != 0 || year % 400 == 0)
}

fn days_in_month(year: i64, month: u32) -> Option<u32> {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => Some(31),
        4 | 6 | 9 | 11 => Some(30),
        2 => Some(if is_leap_year(year) { 29 } else { 28 }),
        _ => None,
    }
}

/// Days from 1970-01-01 to the given date, counting backwards as negative; `None` when the
/// date does not exist or the count does not fit.
fn days_from_civil(year: i64, month: u32, day: u32) -> Option<i64> {
    if day == 0 || day > days_in_month(year, month)? {
        return None;
    }
    let shifted_year = if month <= 2 {
        year.checked_sub(1)?
    } else {
        year
    };
    let era = shifted_year.div_euclid(400);
    let year_of_era = shifted_year.rem_euclid(400);
    let shifted_month = i64::from(if month > 2 { month - 3 } else { month + 9 });
    let day_of_year = (153 * shifted_month + 2) / 5 + i64::from(day) - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era.checked_mul(146_097)?
        .checked_add(day_of_era)?
        .checked_sub(719_468)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_1900_system_counts_from_30_december_1899() {
        let serial = |y, m, d| DateSystem::Date1900.serial_of_date(y, m, d);
        assert_eq!(serial(2020, 1, 2), Some(43_832));
        assert_eq!(serial(1899, 12, 31), Some(1));
        assert_eq!(serial(1900, 1, 1), Some(2));
        assert_eq!(serial(1900, 2, 28), Some(60));
        assert_eq!(serial(1900, 3, 1), Some(61));
        assert_eq!(serial(1, 1, 1), Some(-693_593));
        assert_eq!(serial(9999, 12, 31), Some(2_958_465));
    }

    #[test]
    fn office_dates_before_year_one_count_negative_serials() {
        let serial = |y, m, d| DateSystem::Date1900.serial_of_office_date(y, m, d);
        assert_eq!(serial(2020, 1, 2), Some(43_832));
        assert_eq!(serial(1, 1, 1), Some(-693_593));
        // A few of the observations.
        assert_eq!(serial(-4, 1, 1), Some(-695_419));
        assert_eq!(serial(-375, 1, 1), Some(-830_925));
        assert_eq!(serial(-1, 2, 29), Some(-694_265));
        assert_eq!(serial(-32768, 1, 1), Some(-12_662_224));
    }

    #[test]
    fn an_office_date_that_the_year_does_not_have_has_no_serial() {
        assert_eq!(DateSystem::Date1900.serial_of_office_date(-4, 2, 29), None);
    }

    #[test]
    fn the_1904_system_counts_from_1_january_1904() {
        let serial = |y, m, d| DateSystem::Date1904.serial_of_date(y, m, d);
        assert_eq!(serial(1904, 1, 1), Some(0));
        assert_eq!(serial(2020, 1, 2), Some(42_370));
        assert_eq!(serial(1900, 1, 1), Some(-1_460));
    }

    #[test]
    fn a_day_that_the_month_does_not_have_has_no_serial() {
        let serial = |y, m, d| DateSystem::Date1900.serial_of_date(y, m, d);
        assert_eq!(serial(2019, 2, 29), None);
        assert_eq!(serial(1900, 2, 29), None);
        assert_eq!(serial(2020, 2, 30), None);
    }

    #[test]
    fn a_month_or_a_day_out_of_range_has_no_serial() {
        let serial = |y, m, d| DateSystem::Date1900.serial_of_date(y, m, d);
        assert_eq!(serial(2020, 13, 1), None);
        assert_eq!(serial(2020, 0, 10), None);
        assert_eq!(serial(2020, 1, 0), None);
    }

    #[test]
    fn a_year_out_of_range_has_no_serial() {
        let serial = |y, m, d| DateSystem::Date1900.serial_of_date(y, m, d);
        assert_eq!(serial(i64::MAX, 1, 1), None);
        assert_eq!(serial(i64::MIN, 3, 1), None);
    }

    #[test]
    fn the_29_of_february_of_a_leap_year_has_a_serial() {
        let serial = |y, m, d| DateSystem::Date1900.serial_of_date(y, m, d);
        assert!(serial(2020, 2, 29).is_some());
        assert!(serial(2000, 2, 29).is_some());
    }
}
