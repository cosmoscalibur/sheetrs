//! The number format that the office gives a cell of the General format with what is typed into
//! it.

use std::borrow::Cow;

use sheetrs_core::{DateOrder, Locale};

/// The locales whose formats were measured.
const MEASURED: [&str; 7] = [
    "de-DE", "en-GB", "en-US", "es-CO", "es-ES", "es-MX", "pt-BR",
];

/// The code of the format that typing `text`, which reads as a number in `locale`, gives a cell of
/// the General format; `None` when the cell keeps it, as in a locale that was not measured.
#[must_use]
pub fn typed_format(text: &str, locale: &Locale) -> Option<Cow<'static, str>> {
    let tag = locale.tag();
    if !MEASURED.contains(&tag.as_str()) {
        return None;
    }
    let text = text.trim();
    let upper = text.to_ascii_uppercase();
    if locale.boolean_of(text).is_some() {
        return None;
    }
    if text.ends_with('%') {
        let spaced = matches!(tag.as_str(), "de-DE" | "es-ES");
        // The space before the sign is one that does not break.
        return Some(if spaced { "0.00\\\u{a0}%" } else { "0.00%" }.into());
    }
    let symbol = locale.currency_symbol();
    if !symbol.is_empty() && text.contains(symbol) {
        return Some(currency_code(locale).into());
    }
    let twelve_hours = tag == "en-US";
    let numbered = if locale.date_order() == DateOrder::MonthDayYear {
        "MM/DD/YY"
    } else {
        "DD/MM/YY"
    };
    let clock = upper.trim_end_matches(['A', 'P', 'M', ' ']);
    // A year of four digits, then the month and the day, as numbers.
    let iso = |date: &str| {
        let parts: Vec<&str> = date.split('-').collect();
        parts.len() == 3
            && parts[0].len() == 4
            && parts
                .iter()
                .all(|part| !part.is_empty() && part.bytes().all(|byte| byte.is_ascii_digit()))
    };
    if let Some(colon) = clock.find(':') {
        if let Some((date, _)) = upper.split_once('T')
            && iso(date)
        {
            return Some("YYYY-MM-DD\"T\"HH:MM:SS".into());
        }
        if let Some((date, _)) = clock[..colon].split_once(' ') {
            return Some(match (iso(date), twelve_hours) {
                (true, _) => "YYYY-MM-DD HH:MM:SS".into(),
                (false, true) => "MM/DD/YY HH:MM AM/PM".into(),
                (false, false) => format!("{numbered} HH:MM").into(),
            });
        }
        // Minutes and seconds with a fraction, without hours.
        if clock.matches(':').count() == 1 && clock[colon..].contains(locale.decimal()) {
            return Some("MM:SS.00".into());
        }
        let hours = clock[..colon].parse::<u32>().unwrap_or(0);
        return Some(
            match (hours >= 24, twelve_hours) {
                (true, _) => "[HH]:MM:SS",
                (false, true) => "HH:MM:SS AM/PM",
                (false, false) => "HH:MM:SS",
            }
            .into(),
        );
    }
    if iso(text) {
        return Some("YYYY-MM-DD".into());
    }
    let fraction = text.split_once(' ').is_some_and(|(whole, part)| {
        let digits =
            |part: &str| !part.is_empty() && part.bytes().all(|byte| byte.is_ascii_digit());
        part.split_once('/')
            .is_some_and(|(numerator, denominator)| {
                digits(whole.trim_start_matches(['-', '+']))
                    && digits(numerator)
                    && digits(denominator)
            })
    });
    if fraction {
        return Some("# ?/?".into());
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
        return Some("0.00E+00".into());
    }
    let named = text.contains(|c: char| c.is_alphabetic());
    (named || text.contains('/') || crate::datetext::is_numbered_date(text, locale))
        .then(|| numbered.into())
}

/// The currency format of `locale` as a package writes it: the symbol with the identifier of the
/// locale, the signs and the spaces escaped and the negative amounts in red.
fn currency_code(locale: &Locale) -> String {
    let symbol = match Locale::lcid_of(locale.language(), Some(locale.country())) {
        Some(lcid) => format!("[${}-{lcid:X}]", locale.currency_symbol()),
        None => format!("[${}]", locale.currency_symbol()),
    };
    let section = |negative: bool| {
        locale
            .currency_format(negative)
            .replace('-', "\\-")
            .replace('(', "\\(")
            .replace(')', "\\)")
            .replace([' ', '\u{a0}'], "\\ ")
            .replace('#', "#,##0.00")
            .replace('¤', &symbol)
    };
    format!("{};[RED]{}", section(false), section(true))
}

#[cfg(test)]
mod tests {
    use super::*;

    const DOLLARS: &str = "[$$-409]#,##0.00;[RED]\\-[$$-409]#,##0.00";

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
            ("2020-01-02T10:00:05", Some("YYYY-MM-DD\"T\"HH:MM:SS")),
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
            ("TRUE", None),
            ("FALSE", None),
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
                "[$R$-416]\\ #,##0.00;[RED]\\-[$R$-416]\\ #,##0.00",
            ),
        ] {
            let locale = Locale::from_tag(tag)?;
            assert_eq!(
                typed_format(text, &locale).as_deref(),
                Some(format),
                "{text}"
            );
        }
        assert_eq!(typed_format("12%", &Locale::from_tag("fr-FR")?), None);
        Ok(())
    }
}
