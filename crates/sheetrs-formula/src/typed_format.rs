//! The number format that the office gives a cell of the General format with what is typed into
//! it.

use std::borrow::Cow;

use sheetrs_core::{Locale, TypedKind};

/// The code of the format that typing `text`, which reads as a number in `locale`, gives a cell of
/// the General format; `None` when the cell keeps it.
#[must_use]
pub fn typed_format(text: &str, locale: &Locale) -> Option<Cow<'static, str>> {
    let text = text.trim();
    // A boolean takes the format that shows the words of the locale, and every typed fraction
    // the same one.
    if locale.boolean_of(text).is_some() {
        let (truth, falsehood) = locale.boolean_words();
        return Some(format!("\"{truth}\";\"{truth}\";\"{falsehood}\"").into());
    }
    if is_fraction(text) {
        return Some("# ?/?".into());
    }
    let code = locale.typed_code(kind_of(text, locale)?)?;
    Some(sheetrs_io::office_number_format(&code).into())
}

/// Whether `text` is a whole number and a fraction of it.
fn is_fraction(text: &str) -> bool {
    text.split_once(' ').is_some_and(|(whole, part)| {
        let digits =
            |part: &str| !part.is_empty() && part.bytes().all(|byte| byte.is_ascii_digit());
        part.split_once('/')
            .is_some_and(|(numerator, denominator)| {
                digits(whole.trim_start_matches(['-', '+']))
                    && digits(numerator)
                    && digits(denominator)
            })
    })
}

/// What `text` is, among the values that give a format; `None` for a plain number.
fn kind_of(text: &str, locale: &Locale) -> Option<TypedKind> {
    let upper = text.to_ascii_uppercase();
    if text.ends_with('%') {
        return Some(TypedKind::Percent);
    }
    let symbol = locale.currency_symbol();
    if !symbol.is_empty() && text.contains(symbol) {
        return Some(TypedKind::Currency);
    }
    let clock = upper.trim_end_matches(['A', 'P', 'M', ' ']);
    let iso = |date: &str| crate::datetext::reads_as_iso(date, locale);
    if let Some(colon) = clock.find(':') {
        // A `T` joins only a date of ISO 8601.
        if let Some((date, _)) = upper.split_once('T')
            && crate::datetext::iso_date(date).is_some()
        {
            return Some(TypedKind::IsoInstant);
        }
        if let Some((date, _)) = clock[..colon].split_once(' ') {
            return Some(if iso(date) {
                TypedKind::IsoDateTime
            } else {
                TypedKind::DateTime
            });
        }
        // Minutes and seconds with a fraction, without hours.
        if clock.matches(':').count() == 1 && clock[colon..].contains(['.', ',', '\u{66b}']) {
            return Some(TypedKind::Minutes);
        }
        let hours = clock[..colon].parse::<u32>().unwrap_or(0);
        return Some(if hours >= 24 {
            TypedKind::Elapsed
        } else {
            TypedKind::Time
        });
    }
    if iso(text) {
        return Some(TypedKind::IsoDate);
    }
    // The name of a month may begin with an `E`, so digits have to follow it.
    let exponent = upper.split_once('E').is_some_and(|(mantissa, power)| {
        mantissa
            .trim_end()
            .ends_with(|c: char| c.is_ascii_digit() || c == locale.decimal())
            && power
                .strip_prefix(['+', '-'])
                .unwrap_or(power)
                .starts_with(|c: char| c.is_ascii_digit())
    });
    if exponent {
        return Some(TypedKind::Scientific);
    }
    let named = text.contains(|c: char| c.is_alphabetic());
    (named || text.contains('/') || crate::datetext::is_numbered_date(text, locale))
        .then_some(TypedKind::Date)
}

#[cfg(test)]
mod tests {
    use super::*;

    const DOLLARS: &str = "[$$-409]#,##0.00;[RED]-[$$-409]#,##0.00";

    /// What the oracle gives each of them, typed into a cell of the General format.
    #[test]
    fn typed_numbers_take_the_formats_of_the_office() {
        let observed = [
            ("12.5%", Some("0.00%")),
            ("-5%", Some("0.00%")),
            ("1/2/2020", Some("MM/DD/YY")),
            ("January 2, 2020", Some("MM/DD/YY")),
            ("Jan 2020", Some("MM/DD/YY")),
            ("12/31", Some("MM/DD/YY")),
            ("2020-01-02", Some("YYYY-MM-DD")),
            ("12:30", Some("HH:MM:SS AM/PM")),
            ("10:00 PM", Some("HH:MM:SS AM/PM")),
            ("25:00", Some("[HH]:MM:SS")),
            ("12:30.5", Some("MM:SS.00")),
            ("1/2/2020 10:00", Some("MM/DD/YY HH:MM AM/PM")),
            ("2020-01-02T10:00:05", Some("YYYY-MM-DD\\THH:MM:SS")),
            ("2020-01-02 10:00", Some("YYYY-MM-DD HH:MM:SS")),
            ("2020-1-2", Some("YYYY-MM-DD")),
            ("15-Jan-2023", Some("MM/DD/YY")),
            ("1e3", Some("0.00E+00")),
            ("1.5E+2", Some("0.00E+00")),
            ("-$5", Some(DOLLARS)),
            ("($5)", Some(DOLLARS)),
            ("1 1/2", Some("# ?/?")),
            ("1,000.5", None),
            ("(5)", None),
            ("-3", None),
            ("5-", None),
            ("007", None),
            ("TRUE", Some("\"TRUE\";\"TRUE\";\"FALSE\"")),
            ("FALSE", Some("\"TRUE\";\"TRUE\";\"FALSE\"")),
        ];
        for (text, format) in observed {
            assert_eq!(
                typed_format(text, &Locale::en_us()).as_deref(),
                format,
                "{text}"
            );
        }
    }

    #[test]
    fn typed_values_take_the_formats_of_their_locale() -> Result<(), sheetrs_core::UnknownLocale> {
        for (tag, text, format) in [
            ("es-CO", "12,5%", "0.00%"),
            ("es-ES", "12,5%", "0.00\\\u{a0}%"),
            ("es-CO", "1/2/2024", "DD/MM/YY"),
            ("es-CO", "1/2/2024 10:00", "DD/MM/YY HH:MM"),
            ("es-CO", "12:30", "HH:MM:SS"),
            ("es-CO", "02:03,5", "MM:SS.00"),
            ("es-CO", "1,5E2", "0.00E+00"),
            ("es-CO", "1,5 E2", "0.00E+00"),
            ("es-CO", "15 ene 2024", "DD/MM/YY"),
            ("en-US", "24-3-25", "YYYY-MM-DD"),
            ("en-US", "24-3-25 10:30", "YYYY-MM-DD HH:MM:SS"),
            ("hu-HU", "24-3-25 10:30", "YYYY-MM-DD HH:MM:SS"),
            ("fr-FR", "24-3-25T10:30", "YYYY-MM-DD\\THH:MM:SS"),
            ("fr-FR", "99-3-25", "YYYY-MM-DD"),
            ("en-US", "(1e3)", "0.00E+00"),
            ("en-US", "1e3-", "0.00E+00"),
            ("de-DE", "31.12.2024", "DD/MM/YY"),
            (
                "es-CO",
                "$5",
                "[$$-240A]#,##0.00;[RED]\\([$$-240A]#,##0.00\\)",
            ),
            (
                "pt-BR",
                "R$5",
                "[$R$-416] #,##0.00;[RED]-[$R$-416] #,##0.00",
            ),
        ] {
            let locale = Locale::from_tag(tag)?;
            assert_eq!(
                typed_format(text, &locale).as_deref(),
                Some(format),
                "{text}"
            );
        }
        let japanese = Locale::from_tag("ja-JP")?;
        assert_eq!(typed_format("12%", &japanese).as_deref(), Some("0%"));
        assert_eq!(
            typed_format("2024/3/25 10:30", &japanese).as_deref(),
            Some("YYYY/M/D H:MM")
        );
        Ok(())
    }
}
