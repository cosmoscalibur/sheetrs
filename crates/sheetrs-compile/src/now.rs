//! The moment that `TODAY` and `NOW` give.

use std::fmt;
use std::str::FromStr;

use serde::{Deserialize, Deserializer, Serialize, Serializer};
use sheetrs_calc::Clock;
use sheetrs_core::DateSystem;

use crate::Error;

/// Where the moment of a calculation comes from: a clock that is read in each call of `NOW` and `TODAY`, or a moment
/// that every call gives. It is written as `local`, `utc`, an offset from UTC (`+05:30`), an ISO 8601 timestamp
/// (`2026-11-27T14:30:00`) or a serial date (`46000.5`).
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Now {
    /// The clock of the system where the calculation runs, in the time zone that the system has.
    Local,
    /// The clock of the system in UTC.
    Utc,
    /// The clock of the system at a fixed offset from UTC, in seconds east of it.
    Offset(i32),
    /// The date and the time that the timestamp writes, in the date system of the workbook. The offset that
    /// the timestamp writes, if any, is not part of the moment.
    Timestamp(jiff::civil::DateTime),
    /// A serial date of the date system of the workbook, with the time as its fraction.
    Serial(f64),
}

impl Now {
    /// The clock of the calculation of a workbook of `date_system`.
    ///
    /// # Errors
    ///
    /// [`Error::Now`] when the day of a timestamp is not a serial date of the date system.
    pub fn clock(self, date_system: DateSystem) -> Result<Clock, Error> {
        Ok(match self {
            Self::Local => Clock::Local,
            Self::Utc => Clock::Utc,
            Self::Offset(seconds) => Clock::Offset(seconds),
            Self::Serial(serial) => Clock::Fixed(serial),
            Self::Timestamp(civil) => Clock::Fixed(
                serial_of(civil, date_system).ok_or_else(|| Error::Now(self.to_string()))?,
            ),
        })
    }
}

/// The serial date of `civil` in `date_system`.
fn serial_of(civil: jiff::civil::DateTime, date_system: DateSystem) -> Option<f64> {
    // The civil time is counted from the epoch as if it were UTC, which only gives the day and the second of it.
    let instant = civil
        .to_zoned_datetime(jiff::tz::TimeZone::UTC)
        .ok()?
        .timestamp();
    let seconds = instant.as_second();
    let day = date_system
        .serial_of_epoch_day(seconds.div_euclid(86_400))
        .and_then(|serial| i32::try_from(serial).ok())?;
    let second_of_day = u32::try_from(seconds.rem_euclid(86_400)).ok()?;
    Some(
        f64::from(day)
            + f64::from(second_of_day) / 86_400.0
            + f64::from(instant.subsec_nanosecond()) / 8.64e13,
    )
}

/// The seconds east of UTC that `text` (`+05:30`, `-03:00`) writes.
fn offset_of(text: &str) -> Option<i32> {
    let bytes = text.as_bytes();
    let [sign @ (b'+' | b'-'), h1, h2, b':', m1, m2] = *bytes else {
        return None;
    };
    let digit = |byte: u8| byte.is_ascii_digit().then(|| i32::from(byte - b'0'));
    let hours = digit(h1)? * 10 + digit(h2)?;
    let minutes = digit(m1)? * 10 + digit(m2)?;
    if hours > 23 || minutes > 59 {
        return None;
    }
    let seconds = hours * 3_600 + minutes * 60;
    Some(if sign == b'-' { -seconds } else { seconds })
}

impl FromStr for Now {
    type Err = Error;

    fn from_str(text: &str) -> Result<Self, Error> {
        let text = text.trim();
        match text {
            "local" => return Ok(Self::Local),
            "utc" => return Ok(Self::Utc),
            _ => {}
        }
        if let Some(seconds) = offset_of(text) {
            return Ok(Self::Offset(seconds));
        }
        if let Ok(serial) = text.parse::<f64>() {
            return if serial.is_finite() {
                Ok(Self::Serial(serial))
            } else {
                Err(Error::Now(text.to_owned()))
            };
        }
        // `Z` says the offset is zero, which a civil datetime does not accept, and its offset is ignored anyway.
        let written = text.strip_suffix(['Z', 'z']).unwrap_or(text);
        jiff::fmt::temporal::DateTimeParser::new()
            .parse_datetime(written)
            .or_else(|_| {
                text.parse::<jiff::civil::Date>()
                    .map(|date| date.at(0, 0, 0, 0))
            })
            .map(Self::Timestamp)
            .map_err(|_| Error::Now(text.to_owned()))
    }
}

impl fmt::Display for Now {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Local => formatter.write_str("local"),
            Self::Utc => formatter.write_str("utc"),
            Self::Offset(seconds) => {
                let (sign, seconds) = if *seconds < 0 {
                    ('-', -seconds)
                } else {
                    ('+', *seconds)
                };
                write!(
                    formatter,
                    "{sign}{:02}:{:02}",
                    seconds / 3_600,
                    seconds / 60 % 60
                )
            }
            Self::Timestamp(civil) => write!(formatter, "{civil}"),
            Self::Serial(serial) => write!(formatter, "{serial}"),
        }
    }
}

impl Serialize for Now {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        match self {
            Self::Serial(serial) => serializer.serialize_f64(*serial),
            other => serializer.collect_str(other),
        }
    }
}

impl<'de> Deserialize<'de> for Now {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        #[derive(Deserialize)]
        #[serde(untagged)]
        enum Written {
            Serial(f64),
            Text(String),
        }
        match Written::deserialize(deserializer)? {
            Written::Serial(serial) if serial.is_finite() => Ok(Self::Serial(serial)),
            Written::Serial(serial) => {
                Err(serde::de::Error::custom(Error::Now(serial.to_string())))
            }
            Written::Text(text) => text.parse().map_err(serde::de::Error::custom),
        }
    }
}
