//! The text of a file that says how many steps and what change an iteration has is read as the
//! oracle reads it, and a locale tag without a region is the region the oracle gives it.

use sheetrs_core::{
    Cell, CellLineBreaks, CellPos, Formula, Iteration, LabelLookup, Locale, Overrides, Settings,
    Value,
};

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
    Ok(())
}

#[test]
fn layered_leaves_the_language_of_the_document() -> Result<(), Box<dyn std::error::Error>> {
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
    assert_eq!(chosen.locale, base.locale);
    Ok(())
}

#[test]
fn layered_applies_the_lookup_of_labels() {
    let base = Settings::default();
    assert_eq!(base.label_lookup, LabelLookup::Automatic);
    let off = base.layered(&Overrides {
        label_lookup: Some(LabelLookup::Off),
        ..Overrides::default()
    });
    assert_eq!(off.label_lookup, LabelLookup::Off);
}

#[test]
fn fingerprint_follows_the_settings_that_a_formula_reads() {
    let mut workbook = sheetrs_core::Workbook::new();
    let before = workbook.fingerprint();
    for change in [
        |settings: &mut Settings| settings.label_lookup = LabelLookup::Off,
        |settings: &mut Settings| settings.cell_line_breaks = CellLineBreaks::Kept,
    ] {
        let mut settings = workbook.settings().clone();
        change(&mut settings);
        workbook.set_settings(settings);
        assert_ne!(workbook.fingerprint(), before);
        workbook.set_settings(Settings::default());
    }
}

#[test]
fn formula_room_checks_tables() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_core::Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Empty,
            formula: Some(Formula::Text("A1".into())),
            stale: false,
        },
    )?;
    builder.finish();
    workbook.check_formula_room(10, 1000)?;
    // The tables count in 32 bits, which is all of `usize` on a 32-bit target, so the request is
    // the largest that fits 32 bits and one formula is already stored.
    let largest = usize::try_from(u32::MAX)?;
    assert!(workbook.check_formula_room(1, largest).is_err());
    assert!(workbook.check_formula_room(largest, 1).is_err());
    Ok(())
}

#[test]
fn every_supported_locale_is_found_by_its_tag() -> Result<(), Box<dyn std::error::Error>> {
    for tag in Locale::supported() {
        let locale = Locale::from_tag(&tag)?;
        assert_eq!(locale.tag(), tag);
        assert_ne!(locale.decimal(), locale.group(), "{tag}");
        assert!(!locale.date_patterns().is_empty(), "{tag}");
        assert!(
            (0..12).all(|month| !locale.month_name(month + 1, false).is_empty()),
            "{tag}"
        );
    }
    Ok(())
}

#[test]
fn the_language_of_the_document_is_not_the_locale_of_the_calculation()
-> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_core::Workbook::new();
    workbook.set_settings(Settings {
        locale: Some(Locale::from_tag("es-CO")?),
        ..Settings::default()
    });
    assert_eq!(workbook.locale().tag(), "en-US");
    workbook.set_overrides(Overrides {
        locale: Some(Locale::from_tag("es-CO")?),
        ..Overrides::default()
    });
    assert_eq!(workbook.locale().tag(), "es-CO");
    Ok(())
}
