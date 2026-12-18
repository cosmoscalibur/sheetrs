//! A format code is read with the separators of the locale as the oracle reads it when its system
//! locale is that one: the cases of `format_read_inputs.txt` (`TEXT` with codes that write the
//! decimal point and the separator of thousands in every way) and what the oracle gave for each
//! locale (`observe_locale.py`).

use std::error::Error as StdError;
use std::fs;
use std::path::Path;

use sheetrs_core::{CellPos, Locale, Overrides, Settings, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};
use sheetrs_testkit::defects;

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

/// The inputs that the engine does not calculate as the oracle does in a locale, from the files `<set>_open_defects_*.tsv`
/// (one for each cause); see `docs/specs/model/l10n.md`.
fn open_defects_in(set: &str, tag: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    Ok(defects::rows(Path::new(DATA), set)?
        .iter()
        .filter_map(|line| {
            let (tags, input) = line.split_once('\t')?;
            tags.split(',')
                .any(|candidate| candidate == tag)
                .then(|| input.to_owned())
        })
        .collect())
}

fn open_defects(tag: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    open_defects_in("format_read", tag)
}

fn book(tag: &str) -> Result<Workbook, Box<dyn StdError>> {
    let mut book = Workbook::new();
    book.sheet_builder("S1").finish();
    book.set_settings(Settings::xlsx_absent());
    book.set_overrides(Overrides {
        locale: Some(Locale::from_tag(tag)?),
        ..Overrides::default()
    });
    Ok(book)
}

/// The formula `input` calculated in the workbook, which holds the locale.
fn calculate(book: &Workbook, input: &str) -> Result<Value, Box<dyn StdError>> {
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
        workbook: book,
        sheet: 0,
        cell: CellPos { row: 0, col: 0 },
        now: 46_000.5,
        resolver: None,
    };
    Ok(evaluate(&expression, &site))
}

fn differences(tag: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let skipped = open_defects(tag)?;
    let book = book(tag)?;
    let inputs = fs::read_to_string(format!("{DATA}/format_read_inputs.txt"))?;
    let observed = fs::read_to_string(format!("{DATA}/format_read_{tag}_observations.tsv"))?;
    let mut found = Vec::new();
    for (input, line) in inputs.lines().zip(observed.lines()) {
        let listed = skipped.iter().any(|known| known == input);
        let value = calculate(&book, input)?;
        let seen = line.split_once("\ts:").ok_or("observation")?.1;
        let alike = matches!(&value, Value::Text(text) if **text == *seen);
        if alike == listed {
            found.push(format!(
                "{input}: oracle {seen:?}, calculated {value:?}, listed as an open defect: {listed}"
            ));
        }
    }
    Ok(found)
}

/// The inputs, and the locale, the input and what the oracle gave for each row of the observations.
type Observations = (Vec<String>, Vec<(String, String, String)>);

/// Each line of `format_spaces_observations.tsv` is the result of a row of `format_spaces_inputs.txt` for the group of
/// locales that gave the same results (`observe_locales.py`): the inputs and, for each locale of a group, the row's
/// input and what the oracle gave for it.
fn spaces_observations() -> Result<Observations, Box<dyn StdError>> {
    let inputs: Vec<String> = fs::read_to_string(format!("{DATA}/format_spaces_inputs.txt"))?
        .lines()
        .map(str::to_owned)
        .collect();
    let observed = fs::read_to_string(format!("{DATA}/format_spaces_observations.tsv"))?;
    let mut rows = Vec::new();
    for line in observed.lines() {
        let mut fields = line.splitn(3, '\t');
        let (Some(tags), Some(row), Some(seen)) = (fields.next(), fields.next(), fields.next())
        else {
            return Err("observation".into());
        };
        let input = inputs.get(row.parse::<usize>()?).ok_or("row")?;
        let seen = seen.strip_prefix("s:").ok_or("observation")?;
        for tag in tags.split(',') {
            rows.push((tag.to_owned(), input.clone(), seen.to_owned()));
        }
    }
    Ok((inputs, rows))
}

#[test]
fn the_observations_of_spaces_and_escapes_cover_every_input_in_every_locale()
-> Result<(), Box<dyn StdError>> {
    let (inputs, rows) = spaces_observations()?;
    assert_eq!(
        rows.len(),
        inputs.len() * Locale::supported().count(),
        "every input in every locale"
    );
    Ok(())
}

/// The codes with spaces, escapes and spaces that begin a section, in every locale of the table.
#[test]
fn spaces_and_escapes_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    let (_, rows) = spaces_observations()?;
    let mut found = Vec::new();
    for (tag, input, seen) in &rows {
        let value = calculate(&book(tag)?, input)?;
        let differs = !matches!(&value, Value::Text(text) if **text == **seen);
        let listed = open_defects_in("format_spaces", tag)?
            .iter()
            .any(|known| known == input);
        if differs != listed {
            found.push(format!(
                "{tag} {input}: oracle {seen:?}, calculated {value:?}, listed as an open defect: {listed}"
            ));
        }
    }
    assert!(
        found.is_empty(),
        "{} differences\n{}",
        found.len(),
        found.join("\n")
    );
    Ok(())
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
    en_us_reads_format_codes_as_the_oracle_does: "en-US",
    es_co_reads_format_codes_as_the_oracle_does: "es-CO",
    de_de_reads_format_codes_as_the_oracle_does: "de-DE",
    fr_fr_reads_format_codes_as_the_oracle_does: "fr-FR",
    ru_ru_reads_format_codes_as_the_oracle_does: "ru-RU",
    de_ch_reads_format_codes_as_the_oracle_does: "de-CH",
    pl_pl_reads_format_codes_as_the_oracle_does: "pl-PL",
    sv_se_reads_format_codes_as_the_oracle_does: "sv-SE",
    pt_pt_reads_format_codes_as_the_oracle_does: "pt-PT",
    cs_cz_reads_format_codes_as_the_oracle_does: "cs-CZ",
    it_it_reads_format_codes_as_the_oracle_does: "it-IT",
    en_in_reads_format_codes_as_the_oracle_does: "en-IN",
    fi_fi_reads_format_codes_as_the_oracle_does: "fi-FI",
}
