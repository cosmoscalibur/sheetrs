//! The production flow written as operations of the workbook:
//! `production <input.xlsx> <output.xlsx>`.

use std::fs::File;

use sheetrs_calc::Clock;
use sheetrs_core::CellPos;
use sheetrs_ops::{CellsRef, Matching, Operation, Refs, Search, SheetRef, execute};

#[path = "support/production_flow.rs"]
mod production_flow;
use production_flow::Flow;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let (Some(input), Some(output)) = (arguments.next(), arguments.next()) else {
        return Err("usage: production <input.xlsx> <output.xlsx>".into());
    };
    let mut workbook = sheetrs_xlsx::read(File::open(input)?)?;
    let now = Clock::System {
        utc_offset_minutes: -300,
    };

    // 1. The operations are composed from the headers of the table.
    let flow = Flow {
        table: "INPUTS",
        header_row: 0,
        key_header: "Code",
        filter_header: "Resumen Contadia",
        hidden_text: "1",
        columns_kept: 5,
        other_sheets: &["INFO_PERSONAL", "BIENES", "DEUDAS"],
    };
    let operations = match std::env::var("FLOW").as_deref() {
        // 2. The same flow written by the caller, with the coordinates it already knows.
        Ok("by-hand") => by_hand(),
        // 3. Operations on what a search finds, and on the clipboard.
        Ok("search") => search_and_move(),
        _ => production_flow::operations(&workbook, &flow)?,
    };

    // The executor calculates what each operation needs, and once more at the end.
    execute(&mut workbook, &operations, now)?;
    sheetrs_xlsx::write(&workbook, File::create(output)?)?;
    Ok(())
}

/// Deletes the first columns of a sheet, replaces formulas by their values and hides rows.
fn by_hand() -> Vec<Operation> {
    vec![
        Operation::delete_columns("INFO_PERSONAL", 0, 3),
        Operation::to_values(
            "INPUTS",
            CellPos { row: 1, col: 3 },
            CellPos { row: 900, col: 7 },
        ),
        Operation::hide_rows("INPUTS", &[(10, 5), (40, 2)]),
    ]
}

/// Looks for a text in a sheet, empties the cells it finds, then cuts a block of cells and pastes
/// it in another sheet.
fn search_and_move() -> Vec<Operation> {
    let cell = |row, col| CellPos { row, col };
    vec![
        Operation::Clear {
            target: Refs::find(
                SheetRef {
                    sheet: "INPUTS".to_owned(),
                },
                Search {
                    text: "pending".to_owned(),
                    matching: Matching::Whole,
                    case_sensitive: false,
                    by_row: false,
                    syntax: sheetrs_ops::Syntax::Text,
                    look_in: sheetrs_ops::SearchIn::Values,
                    filtered_rows: false,
                },
            ),
        },
        Operation::Cut {
            target: CellsRef {
                sheet: "INPUTS".to_owned(),
                first: cell(0, 0),
                last: cell(9, 3),
            }
            .into(),
        },
        Operation::Paste {
            target: CellsRef {
                sheet: "BIENES".to_owned(),
                first: cell(0, 0),
                last: cell(0, 0),
            }
            .into(),
        },
    ]
}
