//! Edit flows on a workbook, each as the operations it is written with: `edit_flows <input.xlsx> <flow>`.
//! It prints the cells of the workbook after the flow (`A1 = value  [=formula]`) and the rows that are
//! hidden. The flows are `delete-row`, `hide-row`, `to-values`, `find-replace`, `cut-paste` and `names-sheets`.

use sheetrs_testkit::ops;
use std::fs::File;

use sheetrs_calc::Clock;
use sheetrs_core::{CellPos, FormulaRef, ValueRef, Workbook};
use sheetrs_ops::{
    CellsRef, Matching, NameRef, Operation, Refs, Search, SearchIn, SheetRef, Syntax, execute,
};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let (Some(input), Some(flow)) = (arguments.next(), arguments.next()) else {
        return Err("usage: edit_flows <input.xlsx> <flow>".into());
    };
    let mut workbook = sheetrs_xlsx::read(File::open(input)?)?;
    let operations = match flow.as_str() {
        "delete-row" => vec![ops::delete_rows("Pedidos", 2..3)],
        "hide-row" => vec![ops::hide_rows("Pedidos", 2..3)],
        "to-values" => vec![ops::to_values(
            "Pedidos",
            CellPos { row: 1, col: 3 },
            CellPos { row: 4, col: 3 },
        )],
        "find-replace" => vec![Operation::FindReplace {
            within: SheetRef {
                sheet: "Resumen".to_owned(),
            }
            .into(),
            search: Search {
                text: "Total".to_owned(),
                syntax: Syntax::Text,
                matching: Matching::Contains,
                case_sensitive: true,
                by_row: false,
                look_in: SearchIn::Formulas,
                filtered_rows: false,
            },
            replacement: "Gran total".to_owned(),
        }],
        "cut-paste" => vec![
            Operation::Cut {
                target: cells("Parametros", (0, 1), (2, 1)),
            },
            Operation::Paste {
                target: cells("Parametros", (0, 3), (0, 3)),
            },
        ],
        "names-sheets" => vec![
            Operation::AddName {
                target: NameRef {
                    name: "Subtotal".to_owned(),
                    sheet: None,
                },
                expression: "Pedidos!$D$5".to_owned(),
            },
            Operation::RenameSheet {
                sheet: "Pedidos".to_owned(),
                name: "Detalle".to_owned(),
            },
            Operation::DuplicateSheet {
                sheet: "Resumen".to_owned(),
                name: Some("Resumen copia".to_owned()),
                position: 3,
            },
        ],
        other => return Err(format!("{other} is not a flow").into()),
    };
    execute(
        &mut workbook,
        &operations,
        Clock::Fixed(45_000.0),
        &sheetrs_ops::Clipboard::new(),
    )?;
    dump(&workbook);
    Ok(())
}

/// The cells from `(row, column)` to `(row, column)` of a sheet, as a reference.
fn cells(sheet: &str, first: (u32, u32), last: (u32, u32)) -> Refs {
    CellsRef {
        sheet: sheet.to_owned(),
        first: CellPos {
            row: first.0,
            col: first.1,
        },
        last: CellPos {
            row: last.0,
            col: last.1,
        },
    }
    .into()
}

/// The name of a column from its index (`0` is `A`).
fn column_name(mut column: u32) -> String {
    let mut name = String::new();
    loop {
        name.insert(0, char::from(b'A' + u8::try_from(column % 26).unwrap_or(0)));
        if column < 26 {
            return name;
        }
        column = column / 26 - 1;
    }
}

/// Prints each sheet: its cells in reading order, with the formula of the cells that have one, and its hidden rows.
fn dump(workbook: &Workbook) {
    for view in workbook.sheets() {
        println!("  {}", view.name());
        let mut cells: Vec<_> = view.cells_by_column().collect();
        cells.sort_by_key(|(pos, _)| (pos.row, pos.col));
        for (pos, cell) in cells {
            let value = match cell.value {
                ValueRef::Empty => String::new(),
                ValueRef::Number(number) => number.to_string(),
                ValueRef::Bool(flag) => flag.to_string(),
                ValueRef::Text(text) => format!("{text:?}"),
                ValueRef::Error(kind) => format!("{kind:?}"),
            };
            let formula = match cell.formula {
                Some(FormulaRef::Text(text)) => format!("  [={text}]"),
                Some(FormulaRef::Shared { .. }) => "  [shared]".to_owned(),
                None => String::new(),
            };
            println!(
                "    {}{} = {value}{formula}",
                column_name(pos.col),
                pos.row + 1
            );
        }
        let hidden: Vec<u32> = (0..view.extent().map_or(0, |(_, last)| last.row + 1))
            .filter(|row| {
                view.row_attrs_at(*row)
                    .is_some_and(|attrs| attrs.visibility != sheetrs_core::LineVisibility::Shown)
            })
            .map(|row| row + 1)
            .collect();
        if !hidden.is_empty() {
            println!("    hidden rows: {hidden:?}");
        }
    }
    let names: Vec<String> = workbook
        .names()
        .iter()
        .filter(|defined| defined.scope.is_none())
        .map(|defined| format!("{} = {}", defined.name, defined.expression))
        .collect();
    println!("  names: {}", names.join("; "));
}
