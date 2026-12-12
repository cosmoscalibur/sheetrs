//! Texts order in each locale as the oracle orders them when its system locale is that one: the
//! words of `collation_words.txt` are ranked by a comparison in a formula, without regard to case and telling
//! it, and each locale has the ranks that the oracle gave them (`observe_order.py`).

use std::collections::HashMap;
use std::error::Error as StdError;
use std::fs;
use std::io::ErrorKind;

use sheetrs_core::{Cell, CellPos, Locale, Overrides, Settings, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

/// The files of a set of words that the oracle ranked: the words (`collation_<set>words.txt`) and what it observed
/// (`collation_<set><mode>_observations.tsv`); the first set has no name.
fn words(set: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    Ok(
        fs::read_to_string(format!("{DATA}/collation_{set}words.txt"))?
            .lines()
            .filter(|line| !line.is_empty())
            .map(str::to_owned)
            .collect(),
    )
}

fn book(words: &[String], tag: &str, sensitive: bool) -> Result<Workbook, Box<dyn StdError>> {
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
    book.set_settings(Settings {
        case_sensitive: sensitive,
        ..Settings::xlsx_absent()
    });
    book.set_overrides(Overrides {
        locale: Some(Locale::from_tag(tag)?),
        ..Overrides::default()
    });
    Ok(book)
}

/// What the oracle ranked, for each locale: the ranks of the words in the file of the mode (`ignore` or `keep` the
/// case).
fn observed(set: &str, mode: &str) -> Result<HashMap<String, Vec<usize>>, Box<dyn StdError>> {
    let mut found: HashMap<String, Vec<usize>> = HashMap::new();
    for line in
        fs::read_to_string(format!("{DATA}/collation_{set}{mode}_observations.tsv"))?.lines()
    {
        let mut fields = line.splitn(3, '\t');
        let (Some(tags), Some(rank)) = (fields.next(), fields.next()) else {
            return Err("observation".into());
        };
        let rank: usize = rank.parse()?;
        for tag in tags.split(',') {
            found.entry(tag.to_owned()).or_default().push(rank);
        }
    }
    Ok(found)
}

/// The words that the engine does not rank as the oracle does in a locale and mode, from the file of the set
/// (`collation_open_defects.tsv`; a set that has none, as `marks_`, has no file) (`docs/specs/model/l10n.md`).
fn open_defects(set: &str, mode: &str, tag: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let listed = match fs::read_to_string(format!("{DATA}/collation_{set}open_defects.tsv")) {
        Err(error) if error.kind() == ErrorKind::NotFound => return Ok(Vec::new()),
        other => other?,
    };
    Ok(listed
        .lines()
        .filter(|line| !line.is_empty() && !line.starts_with('#'))
        .filter_map(|line| {
            let mut fields = line.splitn(3, '\t');
            let (listed_mode, listed_tag, word) = (fields.next()?, fields.next()?, fields.next()?);
            (listed_mode == mode && listed_tag == tag).then(|| word.to_owned())
        })
        .collect())
}

/// The words that the oracle ranks differently from the engine, as `word: oracle rank, engine rank`, and the
/// words listed as an open defect that it ranks as the oracle does.
/// `less(i, j, site)` tells whether the word `i` is below the word `j`.
fn differences(
    set: &str,
    mode: &str,
    tag: &str,
    words: &[String],
    ranks: &[usize],
    sensitive: bool,
    less: &dyn Fn(usize, usize, &Site<'_>) -> bool,
) -> Result<Vec<String>, Box<dyn StdError>> {
    let book = book(words, tag, sensitive)?;
    let known = open_defects(set, mode, tag)?;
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
        let listed = known.contains(word);
        if (ranks[index] != below) != listed {
            found.push(format!(
                "{word:?}: oracle {}, engine {below}, listed as an open defect: {listed}",
                ranks[index]
            ));
        }
    }
    Ok(found)
}

/// The ranks of the words of a set, in each locale and mode, that the engine does not give as the oracle does.
fn set_differences(set: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let words = words(set)?;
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
    for (mode, sensitive) in [("ignore", false), ("keep", true)] {
        let observed = observed(set, mode)?;
        for tag in Locale::supported() {
            let ranks = observed.get(&tag).ok_or("locale")?;
            let differences = differences(set, mode, &tag, &words, ranks, sensitive, &below)?;
            if !differences.is_empty() {
                found.push(format!("{mode} {tag}\n{}", differences.join("\n")));
            }
        }
    }
    Ok(found)
}

#[test]
fn every_locale_orders_texts_as_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = set_differences("")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// Letters written with marks apart from them (`dž` as `z` and a caron, a letter with two marks in either order)
/// rank as the oracle ranks them (`collation_marks_words.txt`).
#[test]
fn texts_written_with_marks_apart_from_their_letters_order_as_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let found = set_differences("marks_")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The calculations of `case_equal_inputs.txt` that compare with `operator`, in the locales of
/// `case_equal_observations.tsv` (`observe_locales.py`), that the engine does not give as the oracle does.
fn case_differences(operator: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let inputs = fs::read_to_string(format!("{DATA}/case_equal_inputs.txt"))?;
    let inputs: Vec<&str> = inputs.lines().collect();
    let observed = fs::read_to_string(format!("{DATA}/case_equal_observations.tsv"))?;
    let comparison = format!("\"{operator}\"");
    let mut found = Vec::new();
    for line in observed.lines() {
        let mut fields = line.splitn(3, '\t');
        let (Some(tags), Some(row), Some(seen)) = (fields.next(), fields.next(), fields.next())
        else {
            return Err("observation".into());
        };
        let input = inputs.get(row.parse::<usize>()?).ok_or("row")?;
        if !input.contains(&comparison) {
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
        .map_err(|_| "formula")?;
        let wanted: f64 = seen.strip_prefix("n:").ok_or("observation")?.parse()?;
        for tag in tags.split(',') {
            let book = book(&[], tag, false)?;
            let site = Site {
                workbook: &book,
                sheet: 0,
                cell: CellPos { row: 0, col: 5 },
                now: 46_000.5,
                resolver: None,
            };
            let value = evaluate(&expression, &site);
            if !matches!(&value, Value::Number(n) if (*n - wanted).abs() < f64::EPSILON) {
                found.push(format!(
                    "{tag} {input}: oracle {wanted}, calculated {value:?}"
                ));
            }
        }
    }
    Ok(found)
}

/// `=` of texts that differ in case, in the shape of a letter or in how it is written is true where the oracle says.
#[test]
fn texts_that_differ_in_case_or_shape_are_equal_as_the_oracle_has_them()
-> Result<(), Box<dyn StdError>> {
    let found = case_differences("=")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// `<>` of texts that differ in case, in the shape of a letter or in how it is written is true where the oracle says.
#[test]
fn texts_that_differ_in_case_or_shape_are_unequal_as_the_oracle_has_them()
-> Result<(), Box<dyn StdError>> {
    let found = case_differences("<>")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// `<` of texts that differ in case, in the shape of a letter or in how it is written is true where the oracle says.
#[test]
fn texts_that_differ_in_case_or_shape_are_ordered_as_the_oracle_has_them()
-> Result<(), Box<dyn StdError>> {
    let found = case_differences("<")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
