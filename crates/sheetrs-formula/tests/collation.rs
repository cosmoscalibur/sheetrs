//! Texts order in each locale as the oracle orders them when its system locale is that one: the
//! words of `collation_words.txt` are ranked by a comparison in a formula, without regard to case and telling
//! it, and each locale has the ranks that the oracle gave them (`observe_order.py`).

use std::cmp::Ordering;
use std::collections::HashMap;
use std::error::Error as StdError;
use std::fs;
use std::path::Path;

use sheetrs_core::{Cell, CellPos, Locale, Overrides, Settings, Value, Workbook};
use sheetrs_formula::ast::Expr;
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};
use sheetrs_testkit::defects;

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
/// (`collation_open_defects_*.tsv`, `collation_marks_open_defects_*.tsv`, one file for each cause)
/// (`docs/specs/model/l10n.md`).
fn open_defects(set: &str, mode: &str, tag: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let files = if set.is_empty() {
        "collation"
    } else {
        "collation_marks"
    };
    let listed = defects::rows(Path::new(DATA), files)?;
    Ok(listed
        .iter()
        .filter_map(|line| {
            let mut fields = line.splitn(3, '\t');
            let (listed_mode, listed_tag, word) = (fields.next()?, fields.next()?, fields.next()?);
            (listed_mode == mode && listed_tag == tag).then(|| word.to_owned())
        })
        .collect())
}

/// The words whose rank differs between the oracle and the engine, as `word: oracle rank, engine rank`, and the words
/// listed as an open defect that the engine ranks as the oracle does.
fn differences(
    set: &str,
    mode: &str,
    tag: &str,
    words: &[String],
    oracle: &[usize],
    engine: &[usize],
) -> Result<Vec<String>, Box<dyn StdError>> {
    let known = open_defects(set, mode, tag)?;
    let mut found = Vec::new();
    for (index, word) in words.iter().enumerate() {
        let listed = known.contains(word);
        if (oracle[index] != engine[index]) != listed {
            found.push(format!(
                "{word:?}: oracle {}, engine {}, listed as an open defect: {listed}",
                oracle[index], engine[index]
            ));
        }
    }
    Ok(found)
}

/// The site of the cell in row `row` and column `col`, where a formula reads the words by `ROW()` and `COLUMN()`.
fn site_at(book: &Workbook, row: usize, col: usize) -> Site<'_> {
    Site {
        workbook: book,
        sheet: 0,
        cell: CellPos {
            row: u32::try_from(row).unwrap_or(u32::MAX),
            col: u32::try_from(col).unwrap_or(u32::MAX),
        },
        now: 46_000.5,
        resolver: None,
    }
}

/// The formulas `A1<A2`... that compare every two words of a set of `count` words, as `less[other][index]`.
fn pair_formulas(count: usize) -> Result<Vec<Vec<Expr>>, Box<dyn StdError>> {
    (0..count)
        .map(|other| {
            (0..count)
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
                .collect()
        })
        .collect()
}

/// The rank that the engine gives each word, the number of words that are below it, by comparing every two of them
/// with the formulas of `pair_formulas`: the words of `collation_words.txt`.
fn counted_ranks(
    less: &[Vec<Expr>],
    words: &[String],
    tag: &str,
    sensitive: bool,
) -> Result<Vec<usize>, Box<dyn StdError>> {
    let book = book(words, tag, sensitive)?;
    let site = site_at(&book, 0, 5);
    Ok((0..words.len())
        .map(|index| {
            (0..words.len())
                .filter(|other| matches!(evaluate(&less[*other][index], &site), Value::Bool(true)))
                .count()
        })
        .collect())
}

/// The rank that the engine gives each word, the number of words that are below it, by sorting them with the
/// comparison `<` of one formula that reads the words by their position: the sets of marks, which are too long to
/// compare every two of their words.
fn sorted_ranks(
    words: &[String],
    tag: &str,
    sensitive: bool,
) -> Result<Vec<usize>, Box<dyn StdError>> {
    let book = book(words, tag, sensitive)?;
    let count = words.len();
    let formula = parse(
        &format!("INDEX($A$1:$A${count},ROW())<INDEX($A$1:$A${count},COLUMN())"),
        Dialect::Ooxml,
        Context {
            names: &[],
            sheets: None,
        },
    )
    .map_err(|_| "formula")?;
    let less = |first: usize, second: usize| {
        matches!(
            evaluate(&formula, &site_at(&book, first, second)),
            Value::Bool(true)
        )
    };
    let mut order: Vec<usize> = (0..count).collect();
    order.sort_by(|&first, &second| {
        if less(first, second) {
            Ordering::Less
        } else if less(second, first) {
            Ordering::Greater
        } else {
            Ordering::Equal
        }
    });
    let mut ranks = vec![0; count];
    let mut below = 0;
    for (place, &index) in order.iter().enumerate() {
        if place > 0 && less(order[place - 1], index) {
            below = place;
        }
        ranks[index] = below;
    }
    Ok(ranks)
}

/// The ranks of the words of a set, in each locale and mode, that the engine does not give as the oracle does.
fn set_differences(set: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let words = words(set)?;
    let less = if set.is_empty() {
        pair_formulas(words.len())?
    } else {
        Vec::new()
    };
    let mut found = Vec::new();
    for (mode, sensitive) in [("ignore", false), ("keep", true)] {
        let observed = observed(set, mode)?;
        for tag in Locale::supported() {
            let oracle = observed.get(&tag).ok_or("locale")?;
            let engine = if set.is_empty() {
                counted_ranks(&less, &words, &tag, sensitive)?
            } else {
                sorted_ranks(&words, &tag, sensitive)?
            };
            let differences = differences(set, mode, &tag, &words, oracle, &engine)?;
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

/// A mark that Unicode defines as other marks (U+0341 is U+0301, U+0344 is U+0308 and U+0301) orders as the marks it is
/// after `z` in every locale and mode, as the oracle orders it (`collation_marks_words.txt` has these texts for other
/// letters, where some locales order U+0344 as a mark of its own).
#[test]
fn a_mark_that_is_other_marks_orders_as_those_marks() -> Result<(), Box<dyn StdError>> {
    let pairs = [
        ("e\u{300}", "e\u{340}"),
        ("e\u{301}", "e\u{341}"),
        ("z\u{301}", "z\u{341}"),
        ("o\u{313}", "o\u{343}"),
        ("z\u{308}\u{301}", "z\u{344}"),
        ("e\u{323}\u{301}", "e\u{323}\u{341}"),
    ];
    let words: Vec<String> = pairs
        .iter()
        .flat_map(|(plain, other)| [(*plain).to_owned(), (*other).to_owned()])
        .collect();
    let mut found = Vec::new();
    for sensitive in [false, true] {
        for tag in Locale::supported() {
            let ranks = sorted_ranks(&words, &tag, sensitive)?;
            for (pair, texts) in ranks.chunks(2).zip(pairs) {
                if pair[0] != pair[1] {
                    found.push(format!("{tag} {texts:?} {sensitive}"));
                }
            }
        }
    }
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
