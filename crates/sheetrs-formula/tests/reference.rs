//! The functions of references and of the workbook calculate what the oracle calculated.

use std::error::Error as StdError;

use sheetrs_core::{CellPos, LineAttrs, LineVisibility, Size, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/reference_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/reference_observations.tsv"
);

/// The inputs that the parser does not read: the error `#GETTING_DATA`.
const GETTING_DATA_ERROR_LITERAL: &[&str] = &[
    "ERROR.TYPE(#GETTING_DATA)",
    "_xlfn.ORG.OPENOFFICE.ERRORTYPE(#GETTING_DATA)",
];

#[test]
fn reference_and_workbook_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>>
{
    let found = common::differences(INPUTS, TABLE, &[], &[], GETTING_DATA_ERROR_LITERAL, &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// `CELL("width")` of columns set every third hundredth of a millimeter up to 12000, shown and hidden, in documents whose default font
/// has digits of two widths, as the oracle gave it (`cell_width_observations.tsv`, by
/// `observe_cell_width.py`).
#[test]
fn cell_width_follows_the_columns() -> Result<(), Box<dyn StdError>> {
    let table = std::fs::read_to_string(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../sheetrs-testkit/data/cell_width_observations.tsv"
    ))?;
    let expression = parse(r#"CELL("width",A1)"#, Dialect::Ooxml, Context::default())?;
    let mut found = Vec::new();
    for line in table.lines().filter(|line| !line.is_empty()) {
        let fields: Vec<&str> = line.split('\t').collect();
        let [font, points, hundredths, shown, hidden] = fields[..] else {
            return Err(format!("a line of five fields: {line}").into());
        };
        let hundredths: f64 = hundredths.parse()?;
        for (visibility, expected) in [
            (LineVisibility::Shown, shown),
            (LineVisibility::Hidden, hidden),
        ] {
            let mut workbook = Workbook::new();
            workbook.set_default_font(font, points.parse()?);
            let mut sheet = workbook.sheet_builder("S1");
            sheet.set_column_attrs(
                0,
                0,
                &LineAttrs {
                    visibility,
                    size: Some(Size::Points(hundredths * 72.0 / 2540.0)),
                    custom: true,
                    style: None,
                    extra: String::new(),
                },
            );
            sheet.finish();
            let site = Site {
                workbook: &workbook,
                sheet: 0,
                cell: CellPos { row: 1, col: 1 },
                now: 45_000.0,
                resolver: None,
            };
            let value = evaluate(&expression, &site);
            if value != Value::Number(expected.parse()?) {
                found.push(format!(
                    "{font} {points} {hundredths} {visibility:?}: {value:?}, the office {expected}"
                ));
            }
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
