//! Dates as serial numbers: the proleptic Gregorian calendar, counted from the day a workbook
//! calls serial 0.

use sheetrs_core::DateSystem;

/// Days from 1970-01-01 to the date `year`-`month`-`day`, which may be before it.
pub(crate) fn days_from_civil(year: i64, month: i64, day: i64) -> i64 {
    let year = if month <= 2 { year - 1 } else { year };
    let era = year.div_euclid(400);
    let year_of_era = year.rem_euclid(400);
    let shifted_month = (month + 9) % 12;
    let day_of_year = (153 * shifted_month + 2) / 5 + day - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era * 146_097 + day_of_era - 719_468
}

/// The year, month and day of the date that is `days` after 1970-01-01. The year counts as the
/// astronomical years do, with a year 0 before the year 1.
pub(crate) fn civil_from_days(days: i64) -> (i64, i64, i64) {
    let days = days + 719_468;
    let era = days.div_euclid(146_097);
    let day_of_era = days.rem_euclid(146_097);
    let year_of_era =
        (day_of_era - day_of_era / 1_460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let shifted_month = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * shifted_month + 2) / 5 + 1;
    let month = if shifted_month < 10 {
        shifted_month + 3
    } else {
        shifted_month - 9
    };
    let year = year_of_era + era * 400 + i64::from(month <= 2);
    (year, month, day)
}

/// The year, month and day of the calendar that the number formats of the office write: the Gregorian from
/// 1582-10-15 and the Julian before it, `days` after 1970-01-01.
pub(crate) fn calendar_from_days(days: i64) -> (i64, i64, i64) {
    if days >= days_from_civil(1582, 10, 15) {
        return civil_from_days(days);
    }
    let c = days + 2_440_588 + 32_082;
    let d = (4 * c + 3).div_euclid(1_461);
    let e = c - (1_461 * d).div_euclid(4);
    let m = (5 * e + 2).div_euclid(153);
    (
        d - 4_800 + m.div_euclid(10),
        m + 3 - 12 * m.div_euclid(10),
        e - (153 * m + 2).div_euclid(5) + 1,
    )
}

/// Days from 1970-01-01 to the day that a date system calls serial 0.
pub(crate) fn zero_of(system: DateSystem) -> i64 {
    match system {
        DateSystem::Date1900 => days_from_civil(1899, 12, 30),
        DateSystem::Date1904 => days_from_civil(1904, 1, 1),
        DateSystem::Custom { zero } => zero,
    }
}

/// Whether `day` of a month of `year` is the last day of February.
pub(crate) fn is_last_day_of_february(year: i64, day: i64) -> bool {
    days_from_civil(year, 3, 1) - days_from_civil(year, 2, day) == 1
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_serial_zero_of_the_1900_system_is_the_30th_of_december_of_1899() {
        assert_eq!(
            civil_from_days(zero_of(DateSystem::Date1900)),
            (1899, 12, 30)
        );
    }

    #[test]
    fn serials_count_the_days_since_the_zero_of_the_1900_system() {
        let zero = zero_of(DateSystem::Date1900);
        assert_eq!(civil_from_days(zero + 43_831), (2020, 1, 1));
        assert_eq!(days_from_civil(2020, 1, 1) - zero, 43_831);
        assert_eq!(civil_from_days(zero - 693_593), (1, 1, 1));
    }

    #[test]
    fn the_serial_zero_of_the_1904_system_is_the_1st_of_january_of_1904() {
        assert_eq!(zero_of(DateSystem::Date1904), days_from_civil(1904, 1, 1));
    }

    #[test]
    fn the_29th_of_february_of_a_leap_year_is_the_last_day_of_february() {
        assert!(is_last_day_of_february(2020, 29));
    }

    #[test]
    fn the_28th_of_february_of_a_leap_year_is_not_the_last_day_of_february() {
        assert!(!is_last_day_of_february(2020, 28));
    }

    #[test]
    fn the_28th_of_february_of_a_common_year_is_the_last_day_of_february() {
        assert!(is_last_day_of_february(2019, 28));
    }

    #[test]
    fn the_switch_is_the_first_day_of_the_gregorian_calendar() {
        // 1582-10-04 of the Julian calendar is followed by 1582-10-15 of the Gregorian.
        let switch = days_from_civil(1582, 10, 15);
        assert_eq!(calendar_from_days(switch), (1582, 10, 15));
    }

    #[test]
    fn the_day_before_the_switch_is_of_the_julian_calendar() {
        let switch = days_from_civil(1582, 10, 15);
        assert_eq!(calendar_from_days(switch - 1), (1582, 10, 4));
    }

    #[test]
    fn the_year_1_of_the_julian_calendar_begins_on_its_1_january() {
        assert_eq!(calendar_from_days(-719_164), (1, 1, 1));
    }

    #[test]
    fn the_year_0_comes_before_the_year_1_of_the_julian_calendar() {
        assert_eq!(calendar_from_days(-719_165), (0, 12, 31));
    }
}
