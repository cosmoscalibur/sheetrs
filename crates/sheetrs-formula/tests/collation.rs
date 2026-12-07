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
fn differences(tag: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let words = words()?;
    let book = book(&words, tag)?;
    let observed = fs::read_to_string(format!("{DATA}/collation_{tag}_observations.tsv"))?;
    let ranks: Vec<usize> = observed
        .lines()
        .filter(|line| !line.is_empty())
        .map(|line| {
            let (rank, _) = line.split_once('\t').ok_or("rank")?;
            Ok(rank.parse()?)
        })
        .collect::<Result<_, Box<dyn StdError>>>()?;
    let mut found = Vec::new();
    for (index, word) in words.iter().enumerate() {
        let mut below = 0;
        for other in 0..words.len() {
            let expression = parse(
                &format!("A{}<A{}", other + 1, index + 1),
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
                cell: CellPos { row: 0, col: 5 },
                now: 46_000.5,
                resolver: None,
            };
            if matches!(evaluate(&expression, &site), Value::Bool(true)) {
                below += 1;
            }
        }
        if ranks[index] != below {
            found.push(format!("{word:?}: oracle {}, engine {below}", ranks[index]));
        }
    }
    Ok(found)
}

fn check(tag: &str) -> Result<(), Box<dyn StdError>> {
    let found = differences(tag)?;
    assert!(found.is_empty(), "{tag}\n{}", found.join("\n"));
    Ok(())
}

macro_rules! orders {
    ($($name:ident: $tag:literal,)*) => {
        $(
            #[test]
            fn $name() -> Result<(), Box<dyn StdError>> {
                check($tag)
            }
        )*
    };
}

orders! {
    en_us_orders: "en-US",
    es_co_orders: "es-CO",
    es_es_orders: "es-ES",
    de_de_orders: "de-DE",
    fr_fr_orders: "fr-FR",
    fr_ca_orders: "fr-CA",
    ja_jp_orders: "ja-JP",
    ru_ru_orders: "ru-RU",
    pl_pl_orders: "pl-PL",
    tr_tr_orders: "tr-TR",
    zh_cn_orders: "zh-CN",
    ko_kr_orders: "ko-KR",
    sv_se_orders: "sv-SE",
    da_dk_orders: "da-DK",
    fi_fi_orders: "fi-FI",
    nb_no_orders: "nb-NO",
    cs_cz_orders: "cs-CZ",
    el_gr_orders: "el-GR",
    hu_hu_orders: "hu-HU",
    ro_ro_orders: "ro-RO",
    uk_ua_orders: "uk-UA",
    vi_vn_orders: "vi-VN",
    th_th_orders: "th-TH",
}
