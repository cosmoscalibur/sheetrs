//! Texts order in each locale as the oracle orders them when its system locale is that one: the
//! words of `collation_words.txt` are ranked by a comparison in a formula, and each locale has the
//! ranks that the oracle gave them (`observe_order.py`).

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{Cell, CellPos, Locale, Overrides, Settings, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

fn words() -> Result<Vec<String>, Box<dyn StdError>> {
    Ok(fs::read_to_string(format!("{DATA}/collation_words.txt"))?
        .lines()
        .filter(|line| !line.is_empty())
        .map(str::to_owned)
        .collect())
}

fn book(words: &[String], tag: &str) -> Result<Workbook, Box<dyn StdError>> {
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S1");
    for (row, word) in words.iter().enumerate() {
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: 0,
            },
            &Cell {
                value: Value::Text(word.as_str().into()),
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    book.set_settings(Settings::xlsx_absent());
    book.set_overrides(Overrides {
        locale: Some(Locale::from_tag(tag)?),
        ..Overrides::default()
    });
    Ok(book)
}

/// The words that the oracle ranks differently from the engine, as `word: oracle rank, engine rank`.
/// `less(i, j, site)` tells whether the word `i` is below the word `j`.
fn differences(
    tag: &str,
    words: &[String],
    less: &dyn Fn(usize, usize, &Site<'_>) -> bool,
) -> Result<Vec<String>, Box<dyn StdError>> {
    let book = book(words, tag)?;
    let observed = fs::read_to_string(format!("{DATA}/collation_{tag}_observations.tsv"))?;
    let ranks: Vec<usize> = observed
        .lines()
        .filter(|line| !line.is_empty())
        .map(|line| {
            let (rank, _) = line.split_once('\t').ok_or("rank")?;
            Ok(rank.parse()?)
        })
        .collect::<Result<_, Box<dyn StdError>>>()?;
    let site = Site {
        workbook: &book,
        sheet: 0,
        cell: CellPos { row: 0, col: 5 },
        now: 46_000.5,
        resolver: None,
    };
    let mut found = Vec::new();
    for (index, word) in words.iter().enumerate() {
        let below = (0..words.len())
            .filter(|other| less(*other, index, &site))
            .count();
        if ranks[index] != below {
            found.push(format!("{word:?}: oracle {}, engine {below}", ranks[index]));
        }
    }
    Ok(found)
}

#[test]
fn every_locale_orders_texts_as_the_oracle() -> Result<(), Box<dyn StdError>> {
    let words = words()?;
    let less = (0..words.len())
        .map(|other| {
            (0..words.len())
                .map(|index| {
                    parse(
                        &format!("A{}<A{}", other + 1, index + 1),
                        Dialect::Ooxml,
                        Context {
                            names: &[],
                            sheets: None,
                        },
                    )
                    .map_err(|_| "formula".into())
                })
                .collect::<Result<Vec<_>, Box<dyn StdError>>>()
        })
        .collect::<Result<Vec<_>, _>>()?;
    let below = |other: usize, index: usize, site: &Site<'_>| {
        matches!(evaluate(&less[other][index], site), Value::Bool(true))
    };
    let mut found = Vec::new();
    for tag in Locale::supported() {
        let differences = differences(&tag, &words, &below)?;
        if !differences.is_empty() {
            found.push(format!("{tag}\n{}", differences.join("\n")));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
