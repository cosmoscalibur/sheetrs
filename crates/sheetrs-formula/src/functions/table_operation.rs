//! `MULTIPLE.OPERATIONS` (`TABLE` in XLSX, which is how a data table is written): the value of a formula cell
//! when the cells that the call names hold the values of other cells.

use sheetrs_core::{CellPos, ErrorKind, Value};

use super::{Args, MANY, Operand, Run, error};
use crate::eval::{Place, Replacement};

/// The number of arguments and the calculation of the function called `name`, when it is this one.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    (name == "MULTIPLE.OPERATIONS").then_some((0, MANY, table_operation as Run))
}

/// A call takes the formula cell and one or two pairs of a cell to replace and the cell that holds its
/// value, all of them references to one cell; any other number of arguments or kind of argument is
/// `Err:504`.
fn table_operation(args: &mut Args<'_, '_>) -> Operand {
    let wrong = || error(ErrorKind::Other("Err:504".into()));
    let count = args.len();
    if count != 3 && count != 5 {
        return wrong();
    }
    let mut cells: Vec<Place> = Vec::new();
    for at in 0..count {
        if args.missing[at] {
            return wrong();
        }
        match args.operand(at) {
            Operand::Area(area)
                if area.sheets.0 == area.sheets.1
                    && area.rows.0 == area.rows.1
                    && area.columns.0 == area.columns.1 =>
            {
                cells.push((
                    area.sheets.0,
                    CellPos {
                        row: area.rows.0,
                        col: area.columns.0,
                    },
                ));
            }
            _ => return wrong(),
        }
    }
    let pairs: Vec<Replacement> = cells[1..]
        .chunks(2)
        .map(|pair| (pair[0], pair[1]))
        .collect();
    let formula = cells[0];
    let value = args
        .site
        .resolver
        .and_then(|resolver| resolver.table_operation(formula, &pairs))
        .unwrap_or_else(|| {
            args.site
                .cell_value(formula.0, formula.1.row, formula.1.col)
        });
    Operand::Scalar(match value {
        Value::Empty | Value::EmptyResult => Value::Text("".into()),
        other => other,
    })
}
