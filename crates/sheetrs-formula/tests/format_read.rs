//! A format code is read with the separators of the locale as the oracle reads it when its system
//! locale is that one: the cases of `format_read_inputs.txt` (`TEXT` with codes that write the
//! decimal point and the separator of thousands in every way) and what the oracle gave for each
//! locale (`observe_locale.py`).

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{CellPos, Locale, Overrides, Settings, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

/// The inputs that the engine does not calculate as the oracle does in a locale; see `docs/specs/model/l10n.md`.
fn known(tag: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    Ok(fs::read_to_string(format!("{DATA}/format_read_known.tsv"))?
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

fn differences(tag: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let skipped = known(tag)?;
    let mut book = Workbook::new();
    book.sheet_builder("S1").finish();
    book.set_settings(Settings::xlsx_absent());
    book.set_overrides(Overrides {
        locale: Some(Locale::from_tag(tag)?),
        ..Overrides::default()
    });
    let inputs = fs::read_to_string(format!("{DATA}/format_read_inputs.txt"))?;
    let observed = fs::read_to_string(format!("{DATA}/format_read_{tag}_observations.tsv"))?;
    let mut found = Vec::new();
    for (input, line) in inputs.lines().zip(observed.lines()) {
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
            cell: CellPos { row: 0, col: 0 },
            now: 46_000.5,
            resolver: None,
        };
        let value = evaluate(&expression, &site);
        let seen = line.split_once("\ts:").ok_or("observation")?.1;
        if !matches!(&value, Value::Text(text) if **text == *seen) {
            found.push(format!("{input}: oracle {seen:?}, calculated {value:?}"));
        }
    }
    Ok(found)
}

macro_rules! locales {
    ($($name:ident: $tag:literal,)*) => {
        $(
            #[test]
            fn $name() -> Result<(), Box<dyn StdError>> {
                let found = differences($tag)?;
                assert!(found.is_empty(), "{}\n{}", $tag, found.join("\n"));
                Ok(())
            }
        )*
    };
}

locales! {
    en_us_reads_formats: "en-US",
    es_co_reads_formats: "es-CO",
    de_de_reads_formats: "de-DE",
    fr_fr_reads_formats: "fr-FR",
    ru_ru_reads_formats: "ru-RU",
    de_ch_reads_formats: "de-CH",
    pl_pl_reads_formats: "pl-PL",
    sv_se_reads_formats: "sv-SE",
    pt_pt_reads_formats: "pt-PT",
    cs_cz_reads_formats: "cs-CZ",
    it_it_reads_formats: "it-IT",
    en_in_reads_formats: "en-IN",
    fi_fi_reads_formats: "fi-FI",
}
