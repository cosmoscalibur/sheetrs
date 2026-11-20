//! Rewriting a formula after rows or columns are deleted: the references that pointed past the
//! deleted ones move, the ranges shrink, and the cells that were deleted are an error.

use sheetrs_core::{AxisRef, MAX_COLS, MAX_ROWS};

use crate::ast::{Area, Argument, Cell, Expr, Kind, Reference};
use crate::resolve::resolve;

/// Which line of cells a deletion removes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Axis {
    /// Rows.
    Rows,
    /// Columns.
    Columns,
}

/// Rows or columns that are deleted from a sheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Deletion {
    /// The place of the sheet in the workbook.
    pub sheet: usize,
    /// What is deleted.
    pub axis: Axis,
    /// The first row or column deleted, from zero.
    pub first: u32,
    /// How many are deleted.
    pub count: u32,
}

/// What the references of `expression`, a formula in the sheet `current` of a workbook whose
/// sheets are called `sheets`, are after `deletion`.
#[must_use]
pub fn delete_span(expression: &Expr, sheets: &[&str], current: usize, deletion: Deletion) -> Expr {
    let walk = Walk {
        sheets,
        current,
        deletion,
    };
    walk.expression(expression)
}

struct Walk<'a> {
    sheets: &'a [&'a str],
    current: usize,
    deletion: Deletion,
}

/// Where a coordinate is after the deletion: `None` for a deleted one.
fn moved(index: u32, deletion: Deletion) -> Option<u32> {
    if index < deletion.first {
        Some(index)
    } else if index >= deletion.first + deletion.count {
        Some(index - deletion.count)
    } else {
        None
    }
}

/// The two ends of a span of coordinates after the deletion; `None` when all of it is deleted. A
/// span that reaches the last coordinate of the sheet still reaches it.
#[must_use]
pub fn span(low: u32, high: u32, deletion: Deletion) -> Option<(u32, u32)> {
    let limit = match deletion.axis {
        Axis::Rows => MAX_ROWS,
        Axis::Columns => MAX_COLS,
    };
    let end = deletion.first.saturating_add(deletion.count);
    let last = |shifted: u32| {
        if high == limit - 1 {
            limit - 1
        } else {
            shifted
        }
    };
    if high < deletion.first {
        return Some((low, high));
    }
    if low >= end {
        return Some((low - deletion.count, last(high - deletion.count)));
    }
    if low >= deletion.first && high < end {
        return None;
    }
    let new_low = if low < deletion.first {
        low
    } else {
        deletion.first
    };
    let new_high = if high >= end {
        last(high - deletion.count)
    } else {
        deletion.first.checked_sub(1)?
    };
    Some((new_low, new_high))
}

/// The two axes of a range, the lower one first.
fn ordered(a: AxisRef, b: AxisRef) -> (AxisRef, AxisRef) {
    if a.index <= b.index { (a, b) } else { (b, a) }
}

/// The range between the columns and the rows, written as whole rows or columns when it covers
/// the sheet along the other axis.
fn range(columns: (AxisRef, AxisRef), rows: (AxisRef, AxisRef)) -> Area {
    if columns.0.index == 0 && columns.1.index == MAX_COLS - 1 {
        return Area::Rows(rows.0, rows.1);
    }
    if rows.0.index == 0 && rows.1.index == MAX_ROWS - 1 {
        return Area::Columns(columns.0, columns.1);
    }
    Area::Range(
        Cell {
            col: columns.0,
            row: rows.0,
        },
        Cell {
            col: columns.1,
            row: rows.1,
        },
    )
}

fn with_index(axis: AxisRef, index: u32) -> AxisRef {
    AxisRef {
        index,
        absolute: axis.absolute,
    }
}

impl Walk<'_> {
    fn touches(&self, reference: &Reference) -> bool {
        resolve(reference, self.sheets, self.current)
            .is_some_and(|resolved| resolved.sheets == (self.deletion.sheet, self.deletion.sheet))
    }

    fn area(&self, area: Area) -> Option<Area> {
        let deletion = self.deletion;
        match (area, deletion.axis) {
            (Area::Cell(cell), Axis::Rows) => Some(Area::Cell(Cell {
                row: with_index(cell.row, moved(cell.row.index, deletion)?),
                ..cell
            })),
            (Area::Cell(cell), Axis::Columns) => Some(Area::Cell(Cell {
                col: with_index(cell.col, moved(cell.col.index, deletion)?),
                ..cell
            })),
            (Area::Range(from, to), Axis::Rows) => {
                let (low, high) = span(
                    from.row.index.min(to.row.index),
                    from.row.index.max(to.row.index),
                    deletion,
                )?;
                let (first_row, last_row) = ordered(from.row, to.row);
                Some(range(
                    ordered(from.col, to.col),
                    (with_index(first_row, low), with_index(last_row, high)),
                ))
            }
            (Area::Range(from, to), Axis::Columns) => {
                let (low, high) = span(
                    from.col.index.min(to.col.index),
                    from.col.index.max(to.col.index),
                    deletion,
                )?;
                let (first_col, last_col) = ordered(from.col, to.col);
                Some(range(
                    (with_index(first_col, low), with_index(last_col, high)),
                    ordered(from.row, to.row),
                ))
            }
            (Area::Rows(from, to), Axis::Rows) => {
                let (low, high) =
                    span(from.index.min(to.index), from.index.max(to.index), deletion)?;
                Some(Area::Rows(with_index(from, low), with_index(to, high)))
            }
            (Area::Columns(from, to), Axis::Columns) => {
                let (low, high) =
                    span(from.index.min(to.index), from.index.max(to.index), deletion)?;
                Some(Area::Columns(with_index(from, low), with_index(to, high)))
            }
            (other, _) => Some(other),
        }
    }

    fn expression(&self, expression: &Expr) -> Expr {
        Expr {
            before: expression.before.clone(),
            kind: self.kind(&expression.kind),
        }
    }

    fn boxed(&self, expression: &Expr) -> Box<Expr> {
        Box::new(self.expression(expression))
    }

    fn kind(&self, kind: &Kind) -> Kind {
        match kind {
            Kind::Reference(reference) if self.touches(reference) => {
                match self.area(reference.area) {
                    Some(area) => Kind::Reference(Reference {
                        sheets: reference.sheets.clone(),
                        area,
                    }),
                    None => Kind::ReferenceError,
                }
            }
            Kind::Call {
                function,
                arguments,
                close_before,
            } => Kind::Call {
                function: function.clone(),
                arguments: arguments
                    .iter()
                    .map(|argument| Argument {
                        value: self.expression(&argument.value),
                        separator_before: argument.separator_before.clone(),
                    })
                    .collect(),
                close_before: close_before.clone(),
            },
            Kind::Unary(operator, operand) => Kind::Unary(*operator, self.boxed(operand)),
            Kind::Percent(operand, before) => Kind::Percent(self.boxed(operand), before.clone()),
            Kind::Binary {
                left,
                operator,
                operator_before,
                right,
            } => Kind::Binary {
                left: self.boxed(left),
                operator: *operator,
                operator_before: operator_before.clone(),
                right: self.boxed(right),
            },
            Kind::Group(inner, close_before) => {
                Kind::Group(self.boxed(inner), close_before.clone())
            }
            Kind::Array(items, close_before) => Kind::Array(
                items
                    .iter()
                    .map(|row| {
                        row.iter()
                            .map(|(item, before)| (self.expression(item), before.clone()))
                            .collect()
                    })
                    .collect(),
                close_before.clone(),
            ),
            other => other.clone(),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::{Axis, Deletion, delete_span};
    use crate::{Context, Dialect, parse, print};

    fn after(text: &str, axis: Axis, first: u32, count: u32) -> Result<String, crate::Error> {
        let expression = parse(text, Dialect::Ooxml, Context::default())?;
        let sheets = ["S1", "S2"];
        let deletion = Deletion {
            sheet: 0,
            axis,
            first,
            count,
        };
        Ok(print(
            &delete_span(&expression, &sheets, 0, deletion),
            Dialect::Ooxml,
        ))
    }

    #[test]
    fn references_after_the_deletion_move_and_the_deleted_ones_are_errors()
    -> Result<(), crate::Error> {
        assert_eq!(after("A1+A2+A3+A4", Axis::Rows, 1, 2)?, "A1+#REF!+#REF!+A2");
        assert_eq!(after("$B$1+C1+D1", Axis::Columns, 1, 1)?, "#REF!+B1+C1");
        Ok(())
    }

    #[test]
    fn ranges_shrink_where_the_deletion_cuts_them() -> Result<(), crate::Error> {
        assert_eq!(after("SUM(A1:A5)", Axis::Rows, 1, 2)?, "SUM(A1:A3)");
        assert_eq!(after("SUM(A1:A3)", Axis::Rows, 2, 3)?, "SUM(A1:A2)");
        assert_eq!(after("SUM(A3:A5)", Axis::Rows, 0, 4)?, "SUM(A1)");
        assert_eq!(after("SUM(A2:A3)", Axis::Rows, 1, 2)?, "SUM(#REF!)");
        assert_eq!(after("SUM(B1:D1)", Axis::Columns, 0, 2)?, "SUM(A1:B1)");
        Ok(())
    }

    #[test]
    fn a_reference_to_another_sheet_is_left_alone() -> Result<(), crate::Error> {
        assert_eq!(after("S2!A2+S1!A2", Axis::Rows, 1, 1)?, "'S2'!A2+#REF!");
        Ok(())
    }

    #[test]
    fn whole_columns_do_not_change_when_rows_are_deleted() -> Result<(), crate::Error> {
        assert_eq!(
            after("SUM(A:A)+SUM(2:3)", Axis::Rows, 1, 1)?,
            "SUM(A:A)+SUM(2:2)"
        );
        Ok(())
    }
}
