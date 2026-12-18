//! The tables of the locales hold what `LibreOffice` reports for each one (`data/locales.json`).

use sheetrs_core::Locale;

type TestResult = Result<(), Box<dyn std::error::Error>>;

#[test]
fn locales_have_the_separators_of_their_region() -> TestResult {
    for (tag, decimal, group, list) in [
        ("en-US", '.', ',', ';'),
        ("en-GB", '.', ',', ';'),
        ("es-MX", '.', ',', ';'),
        ("de-DE", ',', '.', ';'),
        ("fr-FR", ',', '\u{a0}', ';'),
        ("ja-JP", '.', ',', ';'),
    ] {
        let locale = Locale::from_tag(tag)?;
        assert_eq!(
            (locale.decimal(), locale.group(), locale.list()),
            (decimal, group, list),
            "{tag}"
        );
    }
    Ok(())
}

/// The tag of each locale, and its names of the first two months, whole and short.
const MONTHS: [(&str, [&str; 2], [&str; 2]); 5] = [
    ("en-US", ["January", "February"], ["Jan", "Feb"]),
    ("de-DE", ["Januar", "Februar"], ["Jan", "Feb"]),
    ("es-MX", ["enero", "febrero"], ["ene", "feb"]),
    ("fr-FR", ["janvier", "février"], ["janv.", "févr."]),
    ("ja-JP", ["一月", "二月"], ["1月", "2月"]),
];

#[test]
fn locales_name_the_first_months_in_their_language() -> TestResult {
    for (tag, whole, _) in MONTHS {
        let locale = Locale::from_tag(tag)?;
        for month in [1, 2] {
            assert_eq!(locale.month_name(month, false), whole[month - 1], "{tag}");
        }
    }
    Ok(())
}

#[test]
fn locales_shorten_the_names_of_the_first_months_in_their_language() -> TestResult {
    for (tag, _, short) in MONTHS {
        let locale = Locale::from_tag(tag)?;
        for month in [1, 2] {
            assert_eq!(locale.month_name(month, true), short[month - 1], "{tag}");
        }
    }
    Ok(())
}

/// The tag of each locale, and its names of Sunday and Monday, whole and short.
const DAYS: [(&str, [&str; 2], [&str; 2]); 5] = [
    ("en-GB", ["Sunday", "Monday"], ["Sun", "Mon"]),
    ("de-DE", ["Sonntag", "Montag"], ["So", "Mo"]),
    ("es-MX", ["domingo", "lunes"], ["dom", "lun"]),
    ("fr-FR", ["dimanche", "lundi"], ["dim.", "lun."]),
    ("ja-JP", ["日曜日", "月曜日"], ["日", "月"]),
];

#[test]
fn locales_name_sunday_and_monday_in_their_language() -> TestResult {
    for (tag, whole, _) in DAYS {
        let locale = Locale::from_tag(tag)?;
        for day in [0, 1] {
            assert_eq!(locale.day_name(day, false), whole[day], "{tag}");
        }
    }
    Ok(())
}

#[test]
fn locales_shorten_the_names_of_sunday_and_monday_in_their_language() -> TestResult {
    for (tag, _, short) in DAYS {
        let locale = Locale::from_tag(tag)?;
        for day in [0, 1] {
            assert_eq!(locale.day_name(day, true), short[day], "{tag}");
        }
    }
    Ok(())
}

#[test]
fn locales_write_the_hours_before_and_after_noon_as_their_region_does() -> TestResult {
    for (tag, before, after) in [
        ("en-US", "AM", "PM"),
        ("de-DE", "vorm.", "nachm."),
        ("es-MX", "a.\u{a0}m.", "p.\u{a0}m."),
        ("ja-JP", "午前", "午後"),
    ] {
        let locale = Locale::from_tag(tag)?;
        assert_eq!((locale.am(), locale.pm()), (before, after), "{tag}");
    }
    Ok(())
}

#[test]
fn locales_have_the_currency_symbol_of_their_region() -> TestResult {
    for (tag, symbol) in [
        ("en-US", "$"),
        ("en-GB", "£"),
        ("de-DE", "€"),
        ("es-MX", "$"),
        ("ja-JP", "￥"),
    ] {
        assert_eq!(Locale::from_tag(tag)?.currency_symbol(), symbol, "{tag}");
    }
    Ok(())
}

#[test]
fn locales_accept_the_date_patterns_of_their_region() -> TestResult {
    assert_eq!(
        Locale::from_tag("de-DE")?.date_patterns(),
        ["D.M.", "D.M.Y"]
    );
    assert_eq!(Locale::from_tag("es-MX")?.date_patterns(), ["D/M", "D/M/Y"]);
    assert_eq!(
        Locale::from_tag("en-GB")?.date_patterns(),
        ["D/M", "D-M", "D/M/Y"]
    );
    Ok(())
}

/// The Windows identifier of each locale and its tag.
const IDENTIFIERS: [(u32, &str); 6] = [
    (0x409, "en-US"),
    (0x809, "en-GB"),
    (0x407, "de-DE"),
    (0x80A, "es-MX"),
    (0x40C, "fr-FR"),
    (0x411, "ja-JP"),
];

#[test]
fn windows_identifiers_name_their_locale() {
    for (lcid, tag) in IDENTIFIERS {
        assert_eq!(
            Locale::from_lcid(lcid).map(|locale| locale.tag()),
            Some(tag.to_owned()),
            "{lcid:#x}"
        );
    }
}

#[test]
fn a_language_and_a_country_name_their_windows_identifier() -> TestResult {
    for (lcid, tag) in IDENTIFIERS {
        let (language, country) = tag.split_once('-').ok_or("a tag")?;
        assert_eq!(
            Locale::lcid_of(language, Some(country)),
            Some(lcid),
            "{tag}"
        );
    }
    Ok(())
}
