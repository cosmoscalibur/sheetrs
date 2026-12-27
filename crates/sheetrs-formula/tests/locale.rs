//! A locale changes what the formulas of a workbook read and show as it changes what the oracle
//! reads and shows when its system locale is the same. Each locale is set as the parameter of the
//! calculation.

use std::error::Error as StdError;
use std::fs;
use std::path::Path;

use sheetrs_core::{Cell, CellPos, Locale, Overrides, Settings, Value, ValueRef, Workbook};
use sheetrs_formula::{Context, Dialect, Site, edit_text, evaluate, parse, shown_text};
use sheetrs_testkit::defects;

mod cells;

const DATA: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/locale_data.txt"
);
const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/locale_inputs.txt"
);
const DATA_DIR: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

fn observations(tag: &str) -> String {
    format!(
        "{}/../sheetrs-testkit/data/locale_{tag}_observations.tsv",
        env!("CARGO_MANIFEST_DIR")
    )
}

/// The inputs of the table that are not calculated as the oracle does, by locale, from the files
/// `locale_open_defects_*.tsv` (one for each cause); see `docs/specs/model/l10n.md`.
fn open_defects(tag: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    Ok(defects::rows(Path::new(DATA_DIR), "locale")?
        .iter()
        .filter_map(|line| {
            let (tags, input) = line.split_once('\t')?;
            tags.split(',')
                .any(|candidate| candidate == tag)
                .then(|| input.to_owned())
        })
        .collect())
}

fn calculate(tag: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let mut book = cells::data_workbook(DATA)?;
    // The workbook of the oracle is an XLSX.
    book.set_settings(Settings::xlsx_absent());
    book.set_overrides(Overrides {
        locale: Some(Locale::from_tag(tag)?),
        ..Overrides::default()
    });
    let inputs = fs::read_to_string(INPUTS)?;
    let table = fs::read_to_string(observations(tag))?;
    let skipped = open_defects(tag)?;
    let mut found = Vec::new();
    for (index, (input, line)) in inputs.lines().zip(table.lines()).enumerate() {
        let listed = skipped.iter().any(|known| known == input);
        let expression = parse(
            input,
            Dialect::Ooxml,
            Context {
                names: &[],
                sheets: None,
            },
        )
        .map_err(|_| format!("not read: {input}"))?;
        let site = Site {
            workbook: &book,
            sheet: 0,
            cell: CellPos {
                row: u32::try_from(index)?,
                col: 7,
            },
            now: 46_000.5,
            resolver: None,
        };
        let value = evaluate(&expression, &site);
        let seen = line.split_once('\t').ok_or("observation")?.1;
        if cells::same_bits(&value, seen) == listed {
            found.push(format!(
                "{tag}: {input:?}: oracle {seen}, calculated {value:?}, listed as an open defect: {listed}"
            ));
        }
    }
    Ok(found)
}

fn assert_calculates_as_the_oracle(tag: &str) -> Result<(), Box<dyn StdError>> {
    let found = calculate(tag)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn en_us_calculates_the_table_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    assert_calculates_as_the_oracle("en-US")
}

#[test]
fn es_co_calculates_the_table_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    assert_calculates_as_the_oracle("es-CO")
}

#[test]
fn es_mx_calculates_the_table_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    assert_calculates_as_the_oracle("es-MX")
}

#[test]
fn es_es_calculates_the_table_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    assert_calculates_as_the_oracle("es-ES")
}

fn text_of(book: &Workbook, formula: &str) -> Result<String, Box<dyn StdError>> {
    let expression = parse(
        formula,
        Dialect::Ooxml,
        Context {
            names: &[],
            sheets: None,
        },
    )
    .map_err(|_| format!("not read: {formula}"))?;
    let site = Site {
        workbook: book,
        sheet: 0,
        cell: CellPos { row: 0, col: 7 },
        now: 46_000.5,
        resolver: None,
    };
    Ok(match evaluate(&expression, &site) {
        Value::Text(text) => text.to_string(),
        Value::Number(number) => format!("n:{number}"),
        other => format!("{other:?}"),
    })
}

/// The values of `formulas` under the locale `locale`, in a workbook with no other setting.
fn results(locale: Locale, formulas: &[&str]) -> Result<Vec<String>, Box<dyn StdError>> {
    let mut book = Workbook::new();
    book.sheet_builder("S1").finish();
    book.set_settings(Settings::xlsx_absent());
    book.set_overrides(Overrides {
        locale: Some(locale),
        ..Overrides::default()
    });
    formulas
        .iter()
        .map(|formula| text_of(&book, formula))
        .collect()
}

/// `en_US` with the decimal and group separators of `es_CO`, which no table of the oracle has.
fn en_us_with_spanish_separators() -> Result<Locale, Box<dyn StdError>> {
    let spanish = Locale::from_tag("es-CO")?;
    Ok(Locale::en_us()
        .with_decimal(spanish.decimal())
        .with_group(spanish.group()))
}

/// The separators set apart from the locale are what `FIXED` writes: the decimal one and the group one.
#[test]
fn fixed_writes_the_separators_set_apart_from_the_locale() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        results(en_us_with_spanish_separators()?, &["FIXED(1234.5,2)"])?,
        ["1.234,50"]
    );
    Ok(())
}

#[test]
fn fixed_without_the_group_separator_writes_the_decimal_one_set_apart_from_the_locale()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        results(en_us_with_spanish_separators()?, &["FIXED(1234.5,2,TRUE)"])?,
        ["1234,50"]
    );
    Ok(())
}

#[test]
fn a_number_joined_to_a_text_is_written_with_the_decimal_separator_set_apart_from_the_locale()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        results(en_us_with_spanish_separators()?, &["1.5&\"\""])?,
        ["1,5"]
    );
    Ok(())
}

#[test]
fn value_reads_the_separators_set_apart_from_the_locale() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        results(
            en_us_with_spanish_separators()?,
            &["VALUE(\"1.234,5\")", "VALUE(\"1,5\")"]
        )?,
        ["n:1234.5", "n:1.5"]
    );
    Ok(())
}

#[test]
fn numbervalue_reads_the_separators_it_is_given_under_a_locale_with_others()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        results(
            en_us_with_spanish_separators()?,
            &["_xlfn.NUMBERVALUE(\"1.234,5\",\",\",\".\")"]
        )?,
        ["n:1234.5"]
    );
    Ok(())
}

#[test]
fn text_writes_a_percent_under_the_separators_set_apart_from_the_locale()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        results(en_us_with_spanish_separators()?, &["TEXT(0.5,\"0%\")"])?,
        ["50%"]
    );
    Ok(())
}

/// The symbol of the currency set apart is the one that `DOLLAR` writes, for a positive and a negative amount.
#[test]
fn dollar_writes_the_symbol_of_the_currency_set_apart_from_the_locale()
-> Result<(), Box<dyn StdError>> {
    let euro = results(
        Locale::en_us().with_currency_symbol("EUR"),
        &["DOLLAR(1234.5)", "DOLLAR(-1234.5)"],
    )?;
    assert!(euro[0].contains("EUR"), "{euro:?}");
    assert!(euro[1].contains("EUR"), "{euro:?}");
    Ok(())
}

/// The symbol of the locale is not written when the currency is set apart.
#[test]
fn dollar_does_not_write_the_symbol_of_the_locale_when_the_currency_is_set_apart()
-> Result<(), Box<dyn StdError>> {
    let euro = results(
        Locale::en_us().with_currency_symbol("EUR"),
        &["DOLLAR(1234.5)"],
    )?;
    assert!(!euro[0].contains('$'), "{euro:?}");
    Ok(())
}

/// The value of the formula `text` in an empty workbook under the locale `tag`.
fn value_under(tag: &str, text: &str) -> Result<Value, Box<dyn StdError>> {
    let mut book = Workbook::new();
    book.sheet_builder("S1").finish();
    book.set_overrides(Overrides {
        locale: Some(Locale::from_tag(tag)?),
        ..Overrides::default()
    });
    let context = Context {
        names: &[],
        sheets: None,
    };
    let expression = parse(text, Dialect::Ooxml, context).map_err(|e| e.to_string())?;
    let site = Site {
        workbook: &book,
        sheet: 0,
        cell: CellPos { row: 0, col: 0 },
        now: 0.0,
        resolver: None,
    };
    Ok(evaluate(&expression, &site))
}

#[test]
fn the_digits_of_other_scripts_are_numbers_where_the_oracle_reads_them()
-> Result<(), Box<dyn StdError>> {
    for (tag, formula, number) in [
        ("th-TH", "VALUE(\"\u{e51}\u{e52}\")", 12.0),
        ("ja-JP", "\"\u{ff11}\u{ff12}\"+1", 13.0),
        ("ar-SA", "VALUE(\"\u{661}\u{662}\u{66b}\u{665}\")", 12.5),
        (
            "my-MM",
            "VALUE(\"-\u{1041},\u{1042}\u{1043}\u{1044}\")",
            -1234.0,
        ),
        ("th-TH", "VALUE(\"\u{1041}2\")", 12.0),
        ("ja-JP", "VALUE(\"\u{ff0d}\u{ff11}\u{ff0e}\u{ff15}\")", -1.5),
        (
            "th-TH",
            "VALUE(\"\u{661}\u{66c}\u{662}\u{663}\u{664}\")",
            1234.0,
        ),
        (
            "km-KH",
            "VALUE(\"\u{661}\u{66c}\u{662}\u{663}\u{664}\")",
            1.234,
        ),
        (
            "th-TH",
            "DATEVALUE(\"\u{e52}\u{e50}\u{e52}\u{e54}-\u{e50}\u{e51}-\u{e50}\u{e52}\")",
            45293.0,
        ),
        (
            "ja-JP",
            "TIMEVALUE(\"\u{ff11}\u{ff12}:\u{ff10}\u{ff10}\")",
            0.5,
        ),
    ] {
        assert_eq!(
            value_under(tag, formula)?,
            Value::Number(number),
            "{tag} {formula}"
        );
    }
    Ok(())
}

#[test]
fn the_digits_of_other_scripts_are_text_in_the_other_locales() -> Result<(), Box<dyn StdError>> {
    for tag in ["en-US", "es-CO", "ru-RU"] {
        assert!(
            matches!(
                value_under(tag, "VALUE(\"\u{e51}\u{e52}\")")?,
                Value::Error(_)
            ),
            "{tag}"
        );
    }
    Ok(())
}

#[test]
fn an_arabic_separator_between_latin_digits_is_not_read() -> Result<(), Box<dyn StdError>> {
    assert!(matches!(
        value_under("ja-JP", "VALUE(\"12\u{66b}5\")")?,
        Value::Error(_)
    ));
    Ok(())
}

#[test]
fn fixed_writes_burmese_digits_in_my_mm() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_under("my-MM", "FIXED(1234567.891,2,FALSE())")?,
        Value::Text(
            "\u{1041},\u{1042}\u{1043}\u{1044},\u{1045}\u{1046}\u{1047}.\u{1048}\u{1049}".into()
        )
    );
    Ok(())
}

#[test]
fn a_number_of_a_boolean_format_is_edited_as_the_word_of_the_locale()
-> Result<(), Box<dyn StdError>> {
    let spanish = Locale::from_tag("es-CO")?;
    for format in ["BOOLEAN", r#""VERDADERO";"VERDADERO";"FALSO""#] {
        assert_eq!(
            edit_text(format, &ValueRef::Number(1.0), &spanish).as_deref(),
            Some("VERDADERO"),
            "{format}"
        );
    }
    Ok(())
}

#[test]
fn dollar_writes_the_currency_format_of_the_locale() -> Result<(), Box<dyn StdError>> {
    for (tag, written) in [
        ("pt-BR", "-R$ 1.234,50"),
        ("es-EC", "$-1,234.50"),
        ("es-NI", "(C$ 1,234.50)"),
        ("nl-NL", "\u{20ac} 1.234,50-"),
        ("be-BY", "-1\u{a0}234,50Br"),
        ("de-LI", "CHF-1'234.50"),
        ("es-US", "-1.234,50 \u{20ac}"),
    ] {
        assert_eq!(
            value_under(tag, "DOLLAR(-1234.5,2)")?,
            Value::Text(written.into()),
            "{tag}"
        );
    }
    Ok(())
}

#[test]
fn a_text_is_read_with_the_words_and_the_patterns_of_the_locale() -> Result<(), Box<dyn StdError>> {
    for (tag, text, number) in [
        ("es-CO", "VERDADERO", Some(1.0)),
        ("es-CO", "TRUE", None),
        ("de-DE", "FALSCH", Some(0.0)),
        ("pt-BR", "VERDADEIRO", Some(1.0)),
        ("es-CO", "12,5 %", Some(0.125)),
        ("es-CO", "02:03,5", Some(123.5 / 86_400.0)),
        ("es-CO", "02:03.5", None),
        ("es-CO", "1,5 E2", Some(150.0)),
        ("nl-NL", "25-3-2024", Some(45_376.0)),
        ("cs-CZ", "25. 3. 2024", None),
        ("nl-NL", "25-3-2024T12:00", None),
        ("hi-IN", "24-3-25", Some(45_740.0)),
        ("nl-NL", "25-3-4", Some(38_071.0)),
        ("de-DE", "1.2.3", Some(37_653.0)),
        ("hu-HU", "4. 3. 25.", None),
        ("en-US", "15-Jan-3", Some(37_636.0)),
        ("en-US", "Jan 15, 2024 10:30", Some(45_306.437_5)),
        ("en-US", "Apr. 15, 2024", Some(45_397.0)),
        ("en-GB", "Jan 15, 2024", None),
        ("en-US", "3 Jan", None),
        ("en-CA", "3 Jan", Some(37_622.0)),
        ("es-CO", "15 ene. 2024", Some(45_306.0)),
        ("es-CO", "ene 15, 2024", None),
        ("es-CL", "ene-15-2024", Some(45_306.0)),
        ("es-MX", "15.ene.2024", Some(45_306.0)),
        ("es-CO", "15.ene.2024", None),
        ("en-US", "Jan 15 , 2024", Some(45_306.0)),
        ("en-US", "Jan 15,2024", None),
        ("en-US", "Jan/15/2024 10:30", Some(45_306.437_5)),
        ("en-US", "Jan./15/2024", Some(45_306.0)),
        ("en-US", "Jan 15/2024", Some(45_306.0)),
        ("en-US", "Jan. 15.2024", Some(45_306.0)),
        ("en-US", "15-Jan.-2024", None),
        ("en-CA", "Jan.-15-2024", Some(45_306.0)),
        ("es-CO", "15 sept 2024", Some(45_550.0)),
        ("ja-JP", "2024.3.25 12:00", None),
        ("cs-CZ", "25. 3. 2024 12:00", Some(45_376.5)),
        ("fr-FR", "VRAI", Some(1.0)),
        ("it-IT", "vero", Some(1.0)),
        ("it-IT", "TRUE", None),
        ("el-GR", "σωστό", Some(1.0)),
        ("en-US", "2024-01-02 10:30:15,5", None),
        ("es-BO", "02:03.5", Some(123.5 / 86_400.0)),
        ("ar-EG", "02:03.5", Some(123.5 / 86_400.0)),
        ("en-US", "Jan,24", None),
        ("en-US", "1/1/35", Some(49_310.0)),
        ("es-CO", "ene-2024", Some(45_292.0)),
        ("en-GB", "Jan 24", Some(45_292.0)),
        ("de-DE", "Jan 24", Some(45_292.0)),
        ("de-DE", "31.12.2024", Some(45_657.0)),
        ("de-DE", "1/2/2024", None),
        ("en-GB", "1/2/24", Some(45_323.0)),
    ] {
        let value = value_under(tag, &format!("VALUE(\"{text}\")"))?;
        match number {
            Some(number) => assert_eq!(value, Value::Number(number), "{tag} {text}"),
            None => assert!(matches!(value, Value::Error(_)), "{tag} {text}: {value:?}"),
        }
    }
    Ok(())
}

#[test]
fn every_locale_has_the_boolean_words_that_the_oracle_writes() -> Result<(), Box<dyn StdError>> {
    let observed = include_str!("../../sheetrs-testkit/data/boolean_words_observations.tsv");
    for line in observed.lines() {
        let mut fields = line.split('\t');
        let (tags, row, word) = (fields.next(), fields.next(), fields.next());
        let (Some(tags), Some(row), Some(word)) = (tags, row, word) else {
            return Err(line.into());
        };
        let word = word.trim_start_matches("s:");
        for tag in tags.split(',') {
            let locale = Locale::from_tag(tag)?;
            assert_eq!(locale.boolean_of(word), Some(row == "0"), "{tag} {word}");
        }
    }
    Ok(())
}

#[test]
fn a_boolean_word_is_read_with_the_capitals_of_the_locale() -> Result<(), Box<dyn StdError>> {
    let turkish = Locale::from_tag("tr-TR")?;
    assert_eq!(turkish.boolean_of("yanlış"), Some(false));
    assert_eq!(turkish.boolean_of("yanliş"), None);
    Ok(())
}

#[test]
fn a_boolean_is_written_with_the_word_of_the_locale() -> Result<(), Box<dyn StdError>> {
    let locale = std::sync::Arc::new(Locale::from_tag("ru-RU")?);
    let value = ValueRef::Bool(true);
    let shown = shown_text("General", &value, &locale);
    assert_eq!(shown.as_deref(), Some("ИСТИНА"));
    assert_eq!(edit_text("General", &value, &locale), shown);
    Ok(())
}

#[test]
fn a_criterion_of_a_boolean_word_finds_its_text_whatever_the_case() -> Result<(), Box<dyn StdError>>
{
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S1");
    for (row, value) in [Value::Text("ИСТИНА".into()), Value::Bool(true)]
        .into_iter()
        .enumerate()
    {
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: 0,
            },
            &Cell {
                value,
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    book.set_overrides(Overrides {
        locale: Some(Locale::from_tag("ru-RU")?),
        ..Overrides::default()
    });
    let expression = parse(
        "COUNTIF(A1:A2,\"истина\")",
        Dialect::Ooxml,
        Context {
            names: &[],
            sheets: None,
        },
    )
    .map_err(|e| e.to_string())?;
    let site = Site {
        workbook: &book,
        sheet: 0,
        cell: CellPos { row: 0, col: 2 },
        now: 0.0,
        resolver: None,
    };
    assert_eq!(evaluate(&expression, &site), Value::Number(2.0));
    Ok(())
}

/// The texts are those of the edit line of the office for cells whose format is in the language of
/// the locale.
#[test]
fn the_edit_line_follows_the_date_and_the_clock_of_the_locale()
-> Result<(), sheetrs_core::UnknownLocale> {
    for (tag, time, date) in [
        ("en-US", "06:00:00 PM", "03/15/2023"),
        ("es-CO", "18:00:00", "15/03/2023"),
        ("es-CL", "18:00:00", "15-03-2023"),
        ("en-CA", "18:00:00", "2023-03-15"),
    ] {
        let locale = sheetrs_core::Locale::from_tag(tag)?;
        let text = |format, number| {
            sheetrs_formula::edit_text(format, &sheetrs_core::ValueRef::Number(number), &locale)
        };
        assert_eq!(text("HH:MM:SS", 0.75).as_deref(), Some(time), "{tag}");
        assert_eq!(text("DD/MM/YYYY", 45_000.0).as_deref(), Some(date), "{tag}");
        let timed = if tag == "es-CL" { "15/03/2023" } else { date };
        assert_eq!(
            text("DD/MM/YYYY", 45_000.5),
            Some(format!("{timed} 12:00:00")),
            "{tag}"
        );
    }
    Ok(())
}
