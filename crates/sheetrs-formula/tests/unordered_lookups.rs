//! `MATCH`, `LOOKUP`, `XMATCH` and `XLOOKUP` over a list that is not in order find the position that the
//! oracle finds: the lists are written in the call and laid out along a row, with repeated values and
//! with distinct ones.

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{Cell, CellPos, DateSystem, Settings, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const DATA: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/unordered_lookups_data.txt"
);
const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/unordered_lookups_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/unordered_lookups_observations.tsv"
);
/// The inputs that the engine does not calculate as the oracle does (M2): `LOOKUP` over an inline
/// array with equal items stops elsewhere.
const KNOWN: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/unordered_lookups_known.txt"
);

fn column(letters: &str) -> u32 {
    letters
        .bytes()
        .fold(0, |n, b| n * 26 + u32::from(b - b'A' + 1))
        - 1
}

#[test]
fn lookups_in_unordered_lists_find_the_oracle_position() -> Result<(), Box<dyn StdError>> {
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S1");
    for line in fs::read_to_string(DATA)?.lines().filter(|l| !l.is_empty()) {
        let (address, content) = line.split_once('\t').ok_or("cell line")?;
        let letters: String = address
            .chars()
            .take_while(char::is_ascii_alphabetic)
            .collect();
        let row: u32 = address[letters.len()..].parse()?;
        let number = content.strip_prefix("n:").ok_or("number")?.parse()?;
        sheet.set(
            CellPos {
                row: row - 1,
                col: column(&letters),
            },
            &Cell {
                value: Value::Number(number),
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    book.set_settings(Settings::xlsx_absent());
    book.set_date_system(DateSystem::Date1900);
    let inputs = fs::read_to_string(INPUTS)?;
    let table = fs::read_to_string(TABLE)?;
    let known = fs::read_to_string(KNOWN)?;
    let mut found = Vec::new();
    for (index, (input, line)) in inputs.lines().zip(table.lines()).enumerate() {
        let listed = known.lines().any(|skipped| skipped == input);
        let observed = line.splitn(3, '\t').nth(2).ok_or("observation")?;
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
        let matches = match (evaluate(&expression, &site), observed.split_once(':')) {
            (Value::Number(number), Some(("n", text))) => text.parse::<f64>() == Ok(number),
            (Value::Error(kind), Some(("e", rest))) => rest
                .split_once(':')
                .is_some_and(|(_, text)| text == kind.as_text()),
            _ => false,
        };
        if listed == matches {
            found.push(format!(
                "{input}: oracle {observed}, listed as known: {listed}"
            ));
        }
    }
    assert!(
        found.is_empty(),
        "{} differ:\n{}",
        found.len(),
        found.join("\n")
    );
    Ok(())
}
