//! A locale changes what the formulas of a workbook read and show as it changes what the oracle
//! reads and shows when its system locale is the same. Each locale is set the three ways that the
//! engine takes one: as a parameter, as the locale of the document, and from the environment.

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{Cell, CellPos, Locale, Overrides, Settings, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const DATA: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/locale_data.txt"
);
const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/locale_inputs.txt"
);
const KNOWN: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/locale_known.tsv"
);

fn observations(tag: &str) -> String {
    format!(
        "{}/../sheetrs-testkit/data/locale_{tag}_observations.tsv",
        env!("CARGO_MANIFEST_DIR")
    )
}

/// Whether a value is the one the oracle observed, a boolean being a number there.
fn same(value: &Value, observed: &str) -> bool {
    match (value, observed.split_once(':')) {
        (Value::Number(n), Some(("n", text))) => text
            .parse::<f64>()
            .is_ok_and(|o| o.to_bits() == n.to_bits()),
        (Value::Bool(flag), Some(("n", text))) => {
            text.parse::<f64>() == Ok(f64::from(u8::from(*flag)))
        }
        (Value::Text(t), Some(("s", text))) => **t == text.replace("\\n", "\n"),
        (Value::Error(kind), Some(("e", rest))) => rest
            .split_once(':')
            .is_some_and(|(_, e)| e == kind.as_text()),
        _ => false,
    }
}

fn column(letters: &str) -> u32 {
    letters
        .bytes()
        .fold(0, |n, b| n * 26 + u32::from(b - b'A' + 1))
        - 1
}

fn workbook() -> Result<Workbook, Box<dyn StdError>> {
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S1");
    for line in fs::read_to_string(DATA)?.lines().filter(|l| !l.is_empty()) {
        let (address, content) = line.split_once('\t').ok_or("cell line")?;
        let letters: String = address
            .chars()
            .take_while(char::is_ascii_alphabetic)
            .collect();
        let row: u32 = address[letters.len()..].parse()?;
        let value = match content.split_once(':') {
            Some(("s", text)) => Value::Text(text.into()),
            Some((_, number)) => Value::Number(number.parse()?),
            None => return Err("kind".into()),
        };
        sheet.set(
            CellPos {
                row: row - 1,
                col: column(&letters),
            },
            &Cell {
                value,
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    Ok(book)
}

/// The inputs of the table that are not calculated as the oracle does, by locale, with the stage
/// that closes each; see `docs/specs/model/l10n.md`.
fn known(tag: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    Ok(fs::read_to_string(KNOWN)?
        .lines()
        .filter(|line| !line.is_empty() && !line.starts_with('#'))
        .filter_map(|line| {
            let (tags, input) = line.split_once('\t')?;
            tags.split(',')
                .any(|candidate| candidate == tag)
                .then(|| input.to_owned())
        })
        .collect())
}

fn calculate(tag: &str, how: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let mut book = workbook()?;
    // The workbook of the oracle is an XLSX.
    book.set_settings(Settings::xlsx_absent());
    let posix = format!("{}.UTF-8", tag.replace('-', "_"));
    match how {
        "parameter" => book.set_overrides(Overrides {
            locale: Some(Locale::from_tag(tag)?),
            ..Overrides::default()
        }),
        "document" => book.set_settings(Settings {
            locale: Some(Locale::from_tag(tag)?),
            ..Settings::xlsx_absent()
        }),
        _ => book.set_system_locale(Locale::from_environment(|name| {
            (name == "LC_ALL").then(|| posix.clone())
        })),
    }
    let inputs = fs::read_to_string(INPUTS)?;
    let table = fs::read_to_string(observations(tag))?;
    let skipped = known(tag)?;
    let mut found = Vec::new();
    for (index, (input, line)) in inputs.lines().zip(table.lines()).enumerate() {
        if skipped.iter().any(|known| known == input) {
            continue;
        }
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
        if !same(&value, seen) {
            found.push(format!(
                "{tag} by {how}: {input:?}: oracle {seen}, calculated {value:?}"
            ));
        }
    }
    Ok(found)
}

fn check(tag: &str) -> Result<(), Box<dyn StdError>> {
    let mut found = Vec::new();
    for how in ["parameter", "document", "environment"] {
        found.extend(calculate(tag, how)?);
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn en_us_calculates() -> Result<(), Box<dyn StdError>> {
    check("en-US")
}

#[test]
fn es_co_calculates() -> Result<(), Box<dyn StdError>> {
    check("es-CO")
}

#[test]
fn es_mx_calculates() -> Result<(), Box<dyn StdError>> {
    check("es-MX")
}

#[test]
fn es_es_calculates() -> Result<(), Box<dyn StdError>> {
    check("es-ES")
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

/// The separators and the symbol of the currency set apart from the locale are what the functions
/// that write and read numbers use: with no locale of the tables that has them, the oracle has no
/// observation, so the cases are the ones of `en_US` and `es_CO` that they stand for.
#[test]
fn separators_set_apart_are_used() -> Result<(), Box<dyn StdError>> {
    let mut book = Workbook::new();
    book.sheet_builder("S1").finish();
    book.set_settings(Settings::xlsx_absent());
    let formulas = [
        "FIXED(1234.5,2)",
        "FIXED(1234.5,2,TRUE)",
        "DOLLAR(1234.5)",
        "DOLLAR(-1234.5)",
        "1.5&\"\"",
        "VALUE(\"1.234,5\")",
        "VALUE(\"1,5\")",
        "_xlfn.NUMBERVALUE(\"1.234,5\",\",\",\".\")",
        "TEXT(0.5,\"0%\")",
    ];
    let results = |locale: Locale| -> Result<Vec<String>, Box<dyn StdError>> {
        let mut book = book.clone();
        book.set_overrides(Overrides {
            locale: Some(locale),
            ..Overrides::default()
        });
        formulas
            .iter()
            .map(|formula| text_of(&book, formula))
            .collect()
    };
    // `en_US` with the separators of `es_CO` gives the numbers of `es_CO`.
    let spanish = Locale::from_tag("es-CO")?;
    let set_apart = Locale::en_us()
        .with_decimal(spanish.decimal())
        .with_group(spanish.group());
    let (a, b) = (results(spanish)?, results(set_apart)?);
    assert_eq!(a[0], b[0]);
    assert_eq!(a[1], b[1]);
    assert_eq!(a[4], b[4]);
    assert_eq!(a[5], b[5]);
    assert_eq!(a[6], b[6]);
    assert_eq!(a[7], b[7]);
    assert_eq!(a[8], b[8]);
    // The symbol of the currency set apart is the one written.
    let euro = results(Locale::en_us().with_currency_symbol("EUR"))?;
    assert!(
        euro[2].contains("EUR") && euro[3].contains("EUR"),
        "{euro:?}"
    );
    assert!(!euro[2].contains('$'), "{euro:?}");
    Ok(())
}
