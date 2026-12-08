//! The language identifier of a format (`[$-LCID]`) names the locale that the oracle reads it as: an
//! identifier that the oracle reads and a locale of the table names gives the names of that locale,
//! and a locale of the table has no identifier that the oracle does not read.

use std::collections::BTreeMap;
use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{CellPos, Locale, Settings, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

/// What the oracle gives for each identifier that it reads: the names of a Tuesday in March.
fn observed() -> Result<BTreeMap<u32, String>, Box<dyn StdError>> {
    fs::read_to_string(format!("{DATA}/lcid_observations.tsv"))?
        .lines()
        .map(|line| {
            let (id, names) = line.split_once('\t').ok_or("line")?;
            Ok((u32::from_str_radix(id, 16)?, names.to_owned()))
        })
        .collect()
}

#[test]
fn an_identifier_gives_the_names_of_its_locale() -> Result<(), Box<dyn StdError>> {
    let mut book = Workbook::new();
    book.sheet_builder("S1").finish();
    book.set_settings(Settings::xlsx_absent());
    let mut found = Vec::new();
    for (id, names) in observed()? {
        if Locale::from_lcid(id).is_none() {
            continue;
        }
        let formula = format!("TEXT(DATE(2024,3,5),\"[$-{id:X}]dddd mmmm\")");
        let expression = parse(
            &formula,
            Dialect::Ooxml,
            Context {
                names: &[],
                sheets: None,
            },
        )
        .map_err(|_| "formula")?;
        let site = Site {
            workbook: &book,
            sheet: 0,
            cell: CellPos { row: 0, col: 0 },
            now: 46_000.5,
            resolver: None,
        };
        let value = evaluate(&expression, &site);
        if !matches!(&value, Value::Text(text) if **text == *names) {
            found.push(format!("{id:X}: oracle {names:?}, calculated {value:?}"));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The English identifiers give the names of the default locale, which no list of names tells apart, so each is
/// read through what an English locale does differ in: the formulas of `lcid_english_inputs.txt` for each
/// English locale of the table, in the default locale (`en_US`).
#[test]
fn the_english_identifiers_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    let mut book = Workbook::new();
    book.sheet_builder("S1").finish();
    book.set_settings(Settings::xlsx_absent());
    let inputs = fs::read_to_string(format!("{DATA}/lcid_english_inputs.txt"))?;
    let inputs: Vec<&str> = inputs.lines().collect();
    // The codes that the engine does not write as the oracle does (`docs/specs/model/l10n.md`).
    let known: Vec<String> = fs::read_to_string(format!("{DATA}/format_read_open_defects.tsv"))?
        .lines()
        .filter_map(|line| line.strip_prefix("en-US\t").map(str::to_owned))
        .collect();
    let mut found = Vec::new();
    for line in fs::read_to_string(format!("{DATA}/lcid_english_observations.tsv"))?.lines() {
        let mut fields = line.splitn(3, '\t');
        let (Some(_), Some(row), Some(seen)) = (fields.next(), fields.next(), fields.next()) else {
            return Err("observation".into());
        };
        let input = inputs.get(row.parse::<usize>()?).ok_or("row")?;
        let expression = parse(
            input,
            Dialect::Ooxml,
            Context {
                names: &[],
                sheets: None,
            },
        )
        .map_err(|_| "formula")?;
        let site = Site {
            workbook: &book,
            sheet: 0,
            cell: CellPos { row: 0, col: 0 },
            now: 46_000.5,
            resolver: None,
        };
        let value = evaluate(&expression, &site);
        let seen = seen.strip_prefix("s:").ok_or("observation")?;
        let differs = !matches!(&value, Value::Text(text) if **text == *seen);
        if differs != known.iter().any(|listed| listed == input) {
            found.push(format!(
                "{input}: oracle {seen:?}, calculated {value:?}, listed as an open defect: {}",
                !differs
            ));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn a_locale_has_only_identifiers_that_the_oracle_reads() -> Result<(), Box<dyn StdError>> {
    let observed = observed()?;
    let english = 0x409;
    let found: Vec<String> = Locale::supported()
        .filter_map(|tag| Locale::from_tag(&tag).ok())
        .filter_map(|locale| {
            Locale::lcid_of(locale.language(), Some(locale.country())).map(|id| (locale.tag(), id))
        })
        // The English identifiers give the names of the default locale, which the observation leaves out.
        .filter(|(_, id)| id & 0x3FF != english & 0x3FF && !observed.contains_key(id))
        .map(|(tag, id)| format!("{tag}: {id:X}"))
        .collect();
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
