//! A formula after rows or columns are deleted is what the oracle writes.

use std::error::Error as StdError;
use std::fs;

use sheetrs_formula::{Axis, Context, Deletion, Dialect, delete_span, parse, print};

const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/delete_observations.tsv"
);

#[test]
fn references_after_a_deletion_are_written_as_the_oracle_writes_them()
-> Result<(), Box<dyn StdError>> {
    let table = fs::read_to_string(TABLE)?;
    let sheets = ["S1", "S2"];
    let mut differences = Vec::new();
    for line in table.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [input, axis, first, count, observed] = fields.as_slice() else {
            continue;
        };
        let deletion = Deletion {
            sheet: 0,
            axis: if *axis == "rows" {
                Axis::Rows
            } else {
                Axis::Columns
            },
            first: first.parse()?,
            count: count.parse()?,
        };
        let Ok(expression) = parse(input, Dialect::Ooxml, Context::default()) else {
            differences.push(format!("{input:?} is not read"));
            continue;
        };
        let after = print(
            &delete_span(&expression, &sheets, 0, deletion),
            Dialect::Ooxml,
        );
        if after != *observed {
            differences.push(format!(
                "{input:?} {axis} {first}+{count}: oracle {observed:?}, calculated {after:?}"
            ));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}
