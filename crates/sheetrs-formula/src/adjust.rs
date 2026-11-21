//! Rewriting a formula after rows or columns are deleted or inserted: the references that pointed
//! past them move, the ranges shrink or grow, and the cells that were deleted are an error.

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

/// Empty rows or columns that are inserted into a sheet, before the one at `first`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Insertion {
    /// The place of the sheet in the workbook.
    pub sheet: usize,
    /// What is inserted.
    pub axis: Axis,
    /// The row or column that the new ones come before, from zero.
    pub first: u32,
    /// How many are inserted.
    pub count: u32,
}

/// The change to the lines of a sheet that the references of a formula follow.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Edit {
    /// Rows or columns are deleted.
    Delete(Deletion),
    /// Empty rows or columns are inserted.
    Insert(Insertion),
}

impl Edit {
    /// A deletion of `count` lines from `first` in the sheet at `sheet`.
    #[must_use]
    pub fn delete(sheet: usize, axis: Axis, first: u32, count: u32) -> Self {
        Self::Delete(Deletion {
            sheet,
            axis,
            first,
            count,
        })
    }

    /// An insertion of `count` lines before `first` in the sheet at `sheet`.
    #[must_use]
    pub fn insert(sheet: usize, axis: Axis, first: u32, count: u32) -> Self {
        Self::Insert(Insertion {
            sheet,
            axis,
            first,
            count,
        })
    }

    /// The place of the changed sheet in the workbook.
    #[must_use]
    pub fn sheet(self) -> usize {
        match self {
            Self::Delete(deletion) => deletion.sheet,
            Self::Insert(insertion) => insertion.sheet,
        }
    }

    /// Whether rows or columns change.
    #[must_use]
    pub fn axis(self) -> Axis {
        match self {
            Self::Delete(deletion) => deletion.axis,
            Self::Insert(insertion) => insertion.axis,
        }
    }

    /// The first line deleted, or the line that the inserted ones come before.
    #[must_use]
    pub fn first(self) -> u32 {
        match self {
            Self::Delete(deletion) => deletion.first,
            Self::Insert(insertion) => insertion.first,
        }
    }

    /// How many lines are deleted or inserted.
    #[must_use]
    pub fn count(self) -> u32 {
        match self {
            Self::Delete(deletion) => deletion.count,
            Self::Insert(insertion) => insertion.count,
        }
    }

    /// Whether lines are inserted.
    #[must_use]
    pub fn is_insertion(self) -> bool {
        matches!(self, Self::Insert(_))
    }

    /// Where a coordinate is after the edit: `None` for a deleted one, or one that an insertion
    /// pushes out of the sheet.
    fn moved(self, index: u32) -> Option<u32> {
        match self {
            Self::Delete(deletion) => {
                if index < deletion.first {
                    Some(index)
                } else if index >= deletion.first + deletion.count {
                    Some(index - deletion.count)
                } else {
                    None
                }
            }
            Self::Insert(insertion) => {
                if index < insertion.first {
                    Some(index)
                } else {
                    index
                        .checked_add(insertion.count)
                        .filter(|shifted| *shifted < limit(insertion.axis))
                }
            }
        }
    }

    /// The two ends of a span of coordinates after the edit; `None` when nothing of it is left.
    #[must_use]
    pub fn span(self, low: u32, high: u32) -> Option<(u32, u32)> {
        match self {
            Self::Delete(deletion) => span(low, high, deletion),
            Self::Insert(insertion) => span_after_insertion(low, high, insertion),
        }
    }
}

/// How many rows or columns a sheet has.
fn limit(axis: Axis) -> u32 {
    match axis {
        Axis::Rows => MAX_ROWS,
        Axis::Columns => MAX_COLS,
    }
}

/// What the references of `expression`, a formula in the sheet `current` of a workbook whose
/// sheets are called `sheets`, are after `edit`.
#[must_use]
pub fn adjust_span(expression: &Expr, sheets: &[&str], current: usize, edit: Edit) -> Expr {
    let walk = Walk {
        sheets,
        current,
        edit,
    };
    walk.expression(expression)
}

/// What the references of `expression`, a formula in the sheet `current` of a workbook whose
/// sheets are called `sheets`, are after `deletion`.
#[must_use]
pub fn delete_span(expression: &Expr, sheets: &[&str], current: usize, deletion: Deletion) -> Expr {
    adjust_span(expression, sheets, current, Edit::Delete(deletion))
}

/// What the references of `expression`, a formula in the sheet `current` of a workbook whose
/// sheets are called `sheets`, are after `insertion`.
#[must_use]
pub fn insert_span(
    expression: &Expr,
    sheets: &[&str],
    current: usize,
    insertion: Insertion,
) -> Expr {
    adjust_span(expression, sheets, current, Edit::Insert(insertion))
}

struct Walk<'a> {
    sheets: &'a [&'a str],
    current: usize,
    edit: Edit,
}

/// The two ends of a span of coordinates after the deletion; `None` when all of it is deleted. A
/// span that reaches the last coordinate of the sheet still reaches it.
#[must_use]
pub fn span(low: u32, high: u32, deletion: Deletion) -> Option<(u32, u32)> {
    let limit = limit(deletion.axis);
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

/// The two ends of a span of coordinates after the insertion; `None` when it is pushed out of the
/// sheet. A span with the insertion point inside grows, one that ends before it stays, and one
/// that starts at it or after it moves; a span that reaches the last coordinate of the sheet
/// still reaches it; a span of the whole axis stays whole.
#[must_use]
pub fn span_after_insertion(low: u32, high: u32, insertion: Insertion) -> Option<(u32, u32)> {
    let last = limit(insertion.axis) - 1;
    if low == 0 && high == last {
        return Some((low, high));
    }
    let shifted = |index: u32| index.saturating_add(insertion.count).min(last);
    if high < insertion.first {
        Some((low, high))
    } else if low >= insertion.first {
        let moved = low.checked_add(insertion.count).filter(|at| *at <= last)?;
        Some((moved, shifted(high)))
    } else {
        Some((low, shifted(high)))
    }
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
        let sheet = self.edit.sheet();
        resolve(reference, self.sheets, self.current).is_some_and(|resolved| {
            let (first, last) = resolved.sheets;
            // Lines inserted into any sheet of a range of sheets change the range; a deletion
            // is followed only on a reference to the sheet alone.
            if self.edit.is_insertion() {
                (first..=last).contains(&sheet)
            } else {
                (first, last) == (sheet, sheet)
            }
        })
    }

    fn area(&self, area: Area) -> Option<Area> {
        let edit = self.edit;
        match (area, edit.axis()) {
            (Area::Cell(cell), Axis::Rows) => Some(Area::Cell(Cell {
                row: with_index(cell.row, edit.moved(cell.row.index)?),
                ..cell
            })),
            (Area::Cell(cell), Axis::Columns) => Some(Area::Cell(Cell {
                col: with_index(cell.col, edit.moved(cell.col.index)?),
                ..cell
            })),
            (Area::Range(from, to), Axis::Rows) => {
                let (low, high) = edit.span(
                    from.row.index.min(to.row.index),
                    from.row.index.max(to.row.index),
                )?;
                let (first_row, last_row) = ordered(from.row, to.row);
                Some(range(
                    ordered(from.col, to.col),
                    (with_index(first_row, low), with_index(last_row, high)),
                ))
            }
            (Area::Range(from, to), Axis::Columns) => {
                let (low, high) = edit.span(
                    from.col.index.min(to.col.index),
                    from.col.index.max(to.col.index),
                )?;
                let (first_col, last_col) = ordered(from.col, to.col);
                Some(range(
                    (with_index(first_col, low), with_index(last_col, high)),
                    ordered(from.row, to.row),
                ))
            }
            (Area::Rows(from, to), Axis::Rows) => {
                let (low, high) = edit.span(from.index.min(to.index), from.index.max(to.index))?;
                Some(Area::Rows(with_index(from, low), with_index(to, high)))
            }
            (Area::Columns(from, to), Axis::Columns) => {
                let (low, high) = edit.span(from.index.min(to.index), from.index.max(to.index))?;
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
    use super::{Axis, Deletion, Insertion, delete_span, insert_span};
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

    fn after_insertion(
        text: &str,
        axis: Axis,
        first: u32,
        count: u32,
    ) -> Result<String, crate::Error> {
        let expression = parse(text, Dialect::Ooxml, Context::default())?;
        let sheets = ["S1", "S2"];
        let insertion = Insertion {
            sheet: 0,
            axis,
            first,
            count,
        };
        Ok(print(
            &insert_span(&expression, &sheets, 0, insertion),
            Dialect::Ooxml,
        ))
    }

    #[test]
    fn references_from_the_insertion_point_move() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("A1+A2+$A$3+A4", Axis::Rows, 2, 2)?,
            "A1+A2+$A$5+A6"
        );
        assert_eq!(
            after_insertion("A1+B1+C1", Axis::Columns, 1, 1)?,
            "A1+C1+D1"
        );
        Ok(())
    }

    #[test]
    fn a_range_with_the_insertion_point_inside_grows_and_one_that_ends_before_it_stays()
    -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("SUM(A1:A5)", Axis::Rows, 2, 1)?,
            "SUM(A1:A6)"
        );
        assert_eq!(
            after_insertion("SUM(A1:A5)", Axis::Rows, 1, 3)?,
            "SUM(A1:A8)"
        );
        assert_eq!(
            after_insertion("SUM(A1:A5)", Axis::Rows, 5, 1)?,
            "SUM(A1:A5)"
        );
        assert_eq!(
            after_insertion("SUM(A3:A5)", Axis::Rows, 2, 1)?,
            "SUM(A4:A6)"
        );
        assert_eq!(
            after_insertion("SUM(A3:A5)", Axis::Rows, 0, 1)?,
            "SUM(A4:A6)"
        );
        assert_eq!(
            after_insertion("SUM(B1:D1)", Axis::Columns, 2, 2)?,
            "SUM(B1:F1)"
        );
        Ok(())
    }

    #[test]
    fn whole_lines_follow_the_insertion_on_their_own_axis_only() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("SUM(A:A)+SUM(3:3)+SUM(2:4)", Axis::Rows, 1, 1)?,
            "SUM(A:A)+SUM(4:4)+SUM(3:5)"
        );
        assert_eq!(
            after_insertion("SUM(B:C)+SUM(3:3)", Axis::Columns, 1, 1)?,
            "SUM(C:D)+SUM(3:3)"
        );
        Ok(())
    }

    #[test]
    fn a_range_of_the_whole_axis_stays_whole_and_one_of_all_sheets_follows_any_of_them()
    -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("SUM(A1:A1048576)", Axis::Rows, 0, 1)?,
            "SUM(A:A)"
        );
        assert_eq!(
            after_insertion("SUM(A2:A1048576)", Axis::Rows, 0, 1)?,
            "SUM(A3:A1048576)"
        );
        let expression = parse("SUM(S1:S2!A1:A5)", Dialect::Ooxml, Context::default())?;
        let sheets = ["S0", "S1", "S2", "S3"];
        let insertion = Insertion {
            sheet: 2,
            axis: Axis::Rows,
            first: 1,
            count: 1,
        };
        assert_eq!(
            print(
                &insert_span(&expression, &sheets, 3, insertion),
                Dialect::Ooxml
            ),
            "SUM('S1:S2'!A1:A6)"
        );
        Ok(())
    }

    #[test]
    fn a_reference_to_another_sheet_is_left_alone_by_an_insertion() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("S2!A2+S1!A2", Axis::Rows, 1, 1)?,
            "'S2'!A2+'S1'!A3"
        );
        Ok(())
    }

    #[test]
    fn what_the_insertion_pushes_out_of_the_sheet_is_an_error_and_a_full_span_stays_full()
    -> Result<(), crate::Error> {
        assert_eq!(after_insertion("A1048576", Axis::Rows, 0, 1)?, "#REF!");
        assert_eq!(
            after_insertion("SUM(A2:A1048576)", Axis::Rows, 0, 1)?,
            "SUM(A3:A1048576)"
        );
        assert_eq!(
            after_insertion("SUM(A:A)", Axis::Columns, 0, 1)?,
            "SUM(B:B)"
        );
        Ok(())
    }
}
