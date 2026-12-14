//! The formats of `TEXT` that the engine does not write as the oracle does, one input for each
//! code of a format: every input of `format_gap_inputs.txt` still differs from what the oracle wrote
//! (`format_gap_observations.tsv`), so that the test fails, and the row is to be deleted, when a code
//! is closed.

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{CellPos, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

#[test]
fn the_format_codes_that_the_engine_does_not_write_as_the_oracle_still_differ()
-> Result<(), Box<dyn StdError>> {
    let inputs = fs::read_to_string(format!("{DATA}/format_gap_inputs.txt"))?;
    let table = fs::read_to_string(format!("{DATA}/format_gap_observations.tsv"))?;
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    let mut closed = Vec::new();
    for (input, line) in inputs.lines().zip(table.lines()) {
        let observed = line.rsplit('\t').next().unwrap_or_default();
        let expression = parse(input, Dialect::Ooxml, Context::default())
            .map_err(|_| format!("not read: {input}"))?;
        let site = Site {
            workbook: &workbook,
            sheet: 0,
            cell: CellPos { row: 0, col: 0 },
            now: 46_000.5,
            resolver: None,
        };
        let same = match (evaluate(&expression, &site), observed.split_once(':')) {
            (Value::Text(text), Some(("s", expected))) => *text == *expected.replace("\\n", "\n"),
            (Value::Error(kind), Some(("e", rest))) => rest
                .split_once(':')
                .is_some_and(|(_, text)| text == kind.as_text()),
            _ => false,
        };
        if same {
            closed.push(input);
        }
    }
    assert!(
        closed.is_empty(),
        "these inputs are written as the oracle does now, delete them from the gap files:\n{}",
        closed.join("\n")
    );
    Ok(())
}
