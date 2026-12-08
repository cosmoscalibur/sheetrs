//! `MATCH`, `LOOKUP`, `XMATCH` and `XLOOKUP` over a list that is not in order find the position that the
//! oracle finds: the lists are written in the call and laid out along a row, with repeated values and
//! with distinct ones.

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{CellPos, DateSystem, Settings};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

mod cells;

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
/// The inputs that the engine does not calculate as the oracle does : `LOOKUP` over an inline
/// array with equal items stops elsewhere.
const EQUAL_ITEMS_FOUND_ELSEWHERE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/unordered_lookup_equal_items.txt"
);

#[test]
fn lookups_in_unordered_lists_find_the_oracle_position() -> Result<(), Box<dyn StdError>> {
    let mut book = cells::data_workbook(DATA)?;
    book.set_settings(Settings::xlsx_absent());
    book.set_date_system(DateSystem::Date1900);
    let inputs = fs::read_to_string(INPUTS)?;
    let table = fs::read_to_string(TABLE)?;
    let known = fs::read_to_string(EQUAL_ITEMS_FOUND_ELSEWHERE)?;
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
        let matches = cells::same_bits(&evaluate(&expression, &site), observed);
        if listed == matches {
            found.push(format!(
                "{input}: oracle {observed}, listed as an open defect: {listed}"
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
