//! The production flow written as operations of the workbook:
//! `production <input.xlsx> <output.xlsx>`.

use sheetrs_testkit::ops;
use std::fs::File;

use sheetrs_calc::Clock;
use sheetrs_core::CellPos;
use sheetrs_ops::{CellsRef, Matching, Notes, Operation, Refs, Search, SheetRef, execute};

#[path = "support/production_books.rs"]
mod production_books;
#[path = "support/production_flow.rs"]
mod production_flow;
use production_books::PRODUCTION;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let (Some(input), Some(output)) = (arguments.next(), arguments.next()) else {
        return Err("usage: production <input.xlsx> <output.xlsx>".into());
    };
    let mut workbook = sheetrs_xlsx::read(File::open(input)?)?;
    let now = Clock::Local;

    let operations = match std::env::var("FLOW").as_deref() {
        // The same flow written by the caller, with the coordinates it already knows.
        Ok("by-hand") => by_hand(),
        // Operations on what a search finds, and on the clipboard.
        Ok("search") => search_and_move(),
        _ => production_flow::operations(&workbook, &PRODUCTION)?,
    };

    // The executor calculates what each operation needs, and once more at the end.
    execute(
        &mut workbook,
        &operations,
        now,
        &sheetrs_ops::Clipboard::new(),
    )?;
    sheetrs_xlsx::write(&workbook, File::create(output)?)?;
    Ok(())
}

/// Deletes the first columns of a sheet, replaces formulas by their values and hides rows.
fn by_hand() -> Vec<Operation> {
    vec![
        ops::delete_columns("INFO_PERSONAL", 0..3),
        ops::to_values(
            "INPUTS",
            CellPos { row: 1, col: 3 },
            CellPos { row: 900, col: 7 },
        ),
        ops::hide_rows("INPUTS", [10..15, 40..42]),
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
            notes: Notes::Keep,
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
