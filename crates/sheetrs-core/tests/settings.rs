//! The text of a file that says how many steps and what change an iteration has is read as the
//! oracle reads it, and a locale tag without a region is the region the oracle gives it.

use sheetrs_core::{Iteration, Locale, Overrides, Settings};

#[test]
fn steps_text_wraps_sixteen_bits() {
    for (text, steps) in [
        ("100", 100),
        ("65535", 65_535),
        ("65536", 0),
        ("65537", 1),
        ("70000", 4464),
        ("4294967295", 0),
        ("2147483647", 65_535),
        ("2147483648", 0),
        ("-5", 65_531),
        ("-2147483648", 0),
        ("-2147483649", 0),
        ("abc", 0),
        ("1.5", 1),
        ("  7", 7),
        ("+7", 7),
        ("- 5", 0),
        ("5x", 5),
        ("", 0),
    ] {
        assert_eq!(Iteration::steps_from_text(text), steps, "{text:?}");
    }
}

#[test]
fn change_text_reads_number_prefix() {
    for (text, change) in [
        ("0.5", 0.5),
        (".5", 0.5),
        ("5.", 5.0),
        ("-.5", -0.5),
        ("1e+2", 100.0),
        ("1E-2x", 0.01),
        ("1e", 1.0),
        ("1,5", 1.0),
        ("1e5.5", 100_000.0),
        ("  INF", f64::INFINITY),
        ("-INF", f64::NEG_INFINITY),
        ("INFx", f64::INFINITY),
        ("1E400", f64::INFINITY),
        ("1e-400", 0.0),
        ("inf", 0.0),
        ("nan", 0.0),
        ("abc", 0.0),
    ] {
        assert_eq!(Iteration::change_from_text(text), change, "{text:?}");
    }
    assert!(Iteration::change_from_text("NaN").is_nan());
    assert!(Iteration::change_from_text("NaNx").is_nan());
    assert!(Iteration::change_from_text("-NaN").is_sign_negative());
    assert_eq!(Iteration::change_from_text("-NaN"), 0.0);
}

#[test]
fn locale_without_region_default_region() -> Result<(), Box<dyn std::error::Error>> {
    assert_eq!(Locale::from_tag("es")?.tag(), "es-ES");
    assert_eq!(Locale::from_tag("en")?.tag(), "en-US");
    assert_eq!(Locale::from_tag("es.UTF-8")?.tag(), "es-ES");
    assert_eq!(Locale::from_tag("")?.tag(), "en-US");
    assert_eq!(Locale::from_tag("C")?.tag(), "en-US");
    assert!(Locale::from_tag("xx-YY").is_err());
    assert!(Locale::from_tag("de").is_err());
    let environment = Locale::from_environment(|name| (name == "LANG").then(|| "es".to_owned()));
    assert_eq!(environment.tag(), "es-ES");
    let unknown = Locale::from_environment(|name| (name == "LANG").then(|| "xx_YY".to_owned()));
    assert_eq!(unknown.tag(), "en-US");
    Ok(())
}

#[test]
fn layered_applies_locale_parameter() -> Result<(), Box<dyn std::error::Error>> {
    let base = Settings {
        locale: Some(Locale::from_tag("es-MX")?),
        ..Settings::default()
    };
    let none = base.layered(&Overrides::default());
    assert_eq!(none.locale, base.locale);
    let chosen = base.layered(&Overrides {
        locale: Some(Locale::from_tag("es-CO")?),
        ..Overrides::default()
    });
    assert_eq!(chosen.locale, Some(Locale::from_tag("es-CO")?));
    Ok(())
}

#[test]
fn formula_room_checks_tables() -> Result<(), Box<dyn std::error::Error>> {
    let workbook = sheetrs_core::Workbook::new();
    workbook.check_formula_room(10, 1000)?;
    assert!(workbook.check_formula_room(1, usize::MAX).is_err());
    assert!(workbook.check_formula_room(usize::MAX, 1).is_err());
    Ok(())
}
