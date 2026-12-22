//! The number format that the office gives a cell of the General format with what is typed into
//! it, in the `en_US` locale.

const CURRENCY: &str = "[$$-409]#,##0.00;[RED]-[$$-409]#,##0.00";

/// The code of the format that typing `text`, which reads as a number, gives a cell of the General
/// format; `None` when the cell keeps it.
#[must_use]
pub fn typed_format(text: &str) -> Option<&'static str> {
    let text = text.trim();
    let upper = text.to_ascii_uppercase();
    if upper == "TRUE" || upper == "FALSE" {
        return None;
    }
    if text.ends_with('%') {
        return Some("0.00%");
    }
    if text.contains('$') {
        return Some(CURRENCY);
    }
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
            return Some("YYYY-MM-DD\"T\"HH:MM:SS");
        }
        if let Some((date, _)) = clock[..colon].split_once(' ') {
            return Some(if iso(date) {
                "YYYY-MM-DD HH:MM:SS"
            } else {
                "MM/DD/YY HH:MM AM/PM"
            });
        }
        // Minutes and seconds with a fraction, without hours.
        if clock.matches(':').count() == 1 && clock[colon..].contains('.') {
            return Some("MM:SS.00");
        }
        let hours = clock[..colon].parse::<u32>().unwrap_or(0);
        return Some(if hours >= 24 {
            "[HH]:MM:SS"
        } else {
            "HH:MM:SS AM/PM"
        });
    }
    if iso(text) {
        return Some("YYYY-MM-DD");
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
        return Some("# ?/?");
    }
    let exponent = upper
        .find('E')
        .is_some_and(|at| upper[..at].ends_with(|c: char| c.is_ascii_digit() || c == '.'));
    if exponent {
        return Some("0.00E+00");
    }
    let named = text.contains(|c: char| c.is_alphabetic());
    (named || text.contains('/')).then_some("MM/DD/YY")
}

#[cfg(test)]
mod tests {
    use super::*;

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
            ("-$5", Some(CURRENCY)),
            ("($5)", Some(CURRENCY)),
            ("1 1/2", Some("# ?/?")),
            ("1,000.5", None),
            ("(5)", None),
            ("-3", None),
            ("5-", None),
            ("007", None),
            ("TRUE", None),
        ];
        for (text, format) in observed {
            assert_eq!(typed_format(text), format, "{text}");
        }
    }
}
