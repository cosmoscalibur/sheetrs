//! The text of a file that says how many steps and what change an iteration has is read as the
//! oracle reads it, and a locale tag without a region is the region the oracle gives it.

use sheetrs_core::{
    Cell, CellLineBreaks, CellPos, Formula, Iteration, LabelLookup, Locale, Overrides, SearchMode,
    Settings, Value,
};

#[test]
fn the_text_of_the_steps_wraps_at_sixteen_bits() {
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
fn the_text_of_the_minimum_change_reads_its_numeric_prefix() {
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
}

#[test]
fn the_text_of_the_minimum_change_reads_nan() {
    assert!(Iteration::change_from_text("NaN").is_nan());
    assert!(Iteration::change_from_text("NaNx").is_nan());
}

#[test]
fn the_text_of_the_minimum_change_reads_negative_nan_as_negative_zero() {
    assert!(Iteration::change_from_text("-NaN").is_sign_negative());
    assert_eq!(Iteration::change_from_text("-NaN"), 0.0);
}

#[test]
fn a_locale_without_region_takes_the_default_region() -> Result<(), Box<dyn std::error::Error>> {
    assert_eq!(Locale::from_tag("es")?.tag(), "es-ES");
    assert_eq!(Locale::from_tag("en")?.tag(), "en-US");
    assert_eq!(Locale::from_tag("es.UTF-8")?.tag(), "es-ES");
    assert_eq!(Locale::from_tag("")?.tag(), "en-US");
    assert_eq!(Locale::from_tag("C")?.tag(), "en-US");
    Ok(())
}

#[test]
fn an_unknown_locale_is_refused() {
    assert!(Locale::from_tag("xx-YY").is_err());
    assert!(Locale::from_tag("de").is_err());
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

/// An override and the change that it makes to the settings.
type Case = (Overrides, Box<dyn Fn(&mut Settings)>);

#[test]
fn layered_without_overrides_is_the_base() {
    let base = Settings::default();
    assert_eq!(base.layered(&Overrides::default()), base);
}

#[test]
fn layered_applies_each_override_and_only_it() {
    let base = Settings::default();
    let cases: [Case; 8] = [
        (
            Overrides {
                case_sensitive: Some(!base.case_sensitive),
                ..Overrides::default()
            },
            Box::new(|settings| settings.case_sensitive = !settings.case_sensitive),
        ),
        (
            Overrides {
                whole_cell: Some(!base.whole_cell),
                ..Overrides::default()
            },
            Box::new(|settings| settings.whole_cell = !settings.whole_cell),
        ),
        (
            Overrides {
                search: Some(SearchMode::Regex),
                ..Overrides::default()
            },
            Box::new(|settings| settings.search = SearchMode::Regex),
        ),
        (
            Overrides {
                precision_as_shown: Some(!base.precision_as_shown),
                ..Overrides::default()
            },
            Box::new(|settings| settings.precision_as_shown = !settings.precision_as_shown),
        ),
        (
            Overrides {
                label_lookup: Some(LabelLookup::Off),
                ..Overrides::default()
            },
            Box::new(|settings| settings.label_lookup = LabelLookup::Off),
        ),
        (
            Overrides {
                iteration_enabled: Some(!base.iteration.enabled),
                ..Overrides::default()
            },
            Box::new(|settings| settings.iteration.enabled = !settings.iteration.enabled),
        ),
        (
            Overrides {
                iteration_steps: Some(base.iteration.steps + 7),
                ..Overrides::default()
            },
            Box::new(|settings| settings.iteration.steps += 7),
        ),
        (
            Overrides {
                iteration_minimum_change: Some(base.iteration.minimum_change + 0.5),
                ..Overrides::default()
            },
            Box::new(|settings| settings.iteration.minimum_change += 0.5),
        ),
    ];
    for (index, (overrides, change)) in cases.iter().enumerate() {
        let mut expected = base.clone();
        change(&mut expected);
        assert_ne!(expected, base, "override {index} changes nothing");
        assert_eq!(base.layered(overrides), expected, "override {index}");
    }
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
fn the_room_for_formulas_is_given_within_the_32_bit_tables()
-> Result<(), Box<dyn std::error::Error>> {
    let workbook = workbook_with_one_formula()?;
    workbook.check_formula_room(10, 1000)?;
    Ok(())
}

// The tables count in 32 bits, which is all of `usize` on a 32-bit target, so the request is
// the largest that fits 32 bits and one formula is already stored.
fn workbook_with_one_formula() -> Result<sheetrs_core::Workbook, Box<dyn std::error::Error>> {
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
    Ok(workbook)
}

#[test]
fn the_room_for_formula_bytes_is_refused_past_the_32_bit_tables()
-> Result<(), Box<dyn std::error::Error>> {
    let workbook = workbook_with_one_formula()?;
    assert!(
        workbook
            .check_formula_room(1, usize::try_from(u32::MAX)?)
            .is_err()
    );
    Ok(())
}

#[test]
fn the_room_for_formula_texts_is_refused_past_the_32_bit_tables()
-> Result<(), Box<dyn std::error::Error>> {
    let workbook = workbook_with_one_formula()?;
    assert!(
        workbook
            .check_formula_room(usize::try_from(u32::MAX)?, 1)
            .is_err()
    );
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
    Ok(())
}

#[test]
fn the_override_sets_the_locale_of_the_calculation() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_core::Workbook::new();
    workbook.set_overrides(Overrides {
        locale: Some(Locale::from_tag("es-CO")?),
        ..Overrides::default()
    });
    assert_eq!(workbook.locale().tag(), "es-CO");
    Ok(())
}
