//! What a reference to the cells of another document reads, from the values the file keeps.

use sheetrs_core::{CachedValue, ErrorKind, ExternalCache, Value};

use crate::ast::Area;
use crate::eval::{Array, Operand};

/// The value of the cells `area` of the sheet `sheet` of a document whose cache is `cache`; a
/// workbook without a cache for the number has no such document. A sheet that the cache lacks is
/// `Err:540` for a cell and `#REF!` for a range.
pub(crate) fn linked(cache: Option<&ExternalCache>, sheet: &str, area: Area) -> Operand {
    let Some(cache) = cache else {
        return Operand::Scalar(Value::Error(ErrorKind::Name));
    };
    let Some(cells) = cache
        .sheets
        .iter()
        .find(|(name, _)| sheetrs_core::is_same_name(name, sheet))
        .map(|(_, cells)| cells)
    else {
        return Operand::Scalar(Value::Error(match area {
            Area::Cell(_) => ErrorKind::Other("Err:540".into()),
            _ => ErrorKind::Ref,
        }));
    };
    // Whole rows and columns end at the last cell that the file holds.
    let end = cells
        .keys()
        .fold((0, 0), |end, pos| (end.0.max(pos.row), end.1.max(pos.col)));
    let (rows, columns) = match area {
        Area::Cell(cell) => (
            (cell.row.index, cell.row.index),
            (cell.col.index, cell.col.index),
        ),
        Area::Range(first, last) => (
            (first.row.index, last.row.index),
            (first.col.index, last.col.index),
        ),
        Area::Columns(first, last) => ((0, end.0), (first.index, last.index)),
        Area::Rows(first, last) => ((first.index, last.index), (0, end.1)),
    };
    let value = |row, col| match cells.get(&sheetrs_core::CellPos { row, col }) {
        Some(CachedValue::Number(number)) => Value::Number(*number),
        Some(CachedValue::Text(text)) => Value::Text(text.as_str().into()),
        None => Value::Empty,
    };
    if matches!(area, Area::Cell(_)) {
        // A cell that the file does not hold is 0.
        return Operand::Scalar(match value(rows.0, columns.0) {
            Value::Empty => Value::Number(0.0),
            held => held,
        });
    }
    let mut values = Vec::new();
    for row in rows.0..=rows.1 {
        values.extend((columns.0..=columns.1).map(|col| value(row, col)));
    }
    Operand::Array(Array {
        columns: (columns.1 - columns.0 + 1) as usize,
        values,
    })
}
