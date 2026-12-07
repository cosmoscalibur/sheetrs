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

#[test]
fn a_locale_has_only_identifiers_that_the_oracle_reads() -> Result<(), Box<dyn StdError>> {
    let observed = observed()?;
    let english = 0x409;
    let found: Vec<String> = Locale::supported()
        .filter_map(|tag| Locale::from_tag(&tag).ok())
        .filter_map(|locale| locale.lcid().map(|id| (locale.tag(), id)))
        // The English identifiers give the names of the default locale, which the observation leaves out.
        .filter(|(_, id)| id & 0x3FF != english & 0x3FF && !observed.contains_key(id))
        .map(|(tag, id)| format!("{tag}: {id:X}"))
        .collect();
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
