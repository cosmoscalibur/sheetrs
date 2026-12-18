//! Rewriting a formula after rows or columns are deleted or inserted: the references that pointed
//! past them move, the ranges shrink or grow, and the cells that were deleted are an error.

use sheetrs_core::{AxisRef, MAX_COLS, MAX_ROWS};

use crate::ast::{Area, Argument, Cell, Expr, Function, Kind, Reference};
use crate::leaves::visit;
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
    #[must_use]
    pub fn moved(self, index: u32) -> Option<u32> {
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

/// Whether `LibreOffice` calculates a formula again after `edit`, because a reference of it reads
/// cells that the edit removes or a range that gains cells, whatever else the edit does to the
/// formula (a reference that only moves keeps its result).
///
/// `expression` is a formula in the sheet `current` of a workbook whose sheets are called
/// `sheets`. The edit is followed on the references to the sheet and on the ranges of sheets
/// that take it in.
#[must_use]
pub fn reads_changed_cells(expression: &Expr, sheets: &[&str], current: usize, edit: Edit) -> bool {
    let walk = Walk {
        sheets,
        current,
        edit,
    };
    let mut changed = false;
    visit(expression, &mut |kind| {
        if let Kind::Reference(reference) = kind {
            changed |= walk.touches(reference)
                && walk.changes_cells(reference.area, walk.spans_sheets(reference));
        }
    });
    changed
}

/// Whether a formula calls `ROW` or `COLUMN`, whose result `LibreOffice` calculates again when
/// the formula moves.
#[must_use]
pub fn reads_own_position(expression: &Expr) -> bool {
    let mut found = false;
    visit(expression, &mut |kind| {
        if let Kind::Call {
            function: Function::Known(name),
            ..
        } = kind
        {
            found |= name.eq_ignore_ascii_case("ROW") || name.eq_ignore_ascii_case("COLUMN");
        }
    });
    found
}

/// Whether a formula uses one of `names`, each folded by [`sheetrs_core::uppercase_name`].
#[must_use]
pub fn uses_name(expression: &Expr, names: &[String]) -> bool {
    let mut found = false;
    visit(expression, &mut |kind| {
        if let Kind::Name { text, .. } = kind {
            let folded = sheetrs_core::uppercase_name(text);
            found |= names.contains(&folded);
        }
    });
    found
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
    /// Whether `reference` reads more than one sheet.
    fn spans_sheets(&self, reference: &Reference) -> bool {
        resolve(reference, self.sheets, self.current)
            .is_some_and(|resolved| resolved.sheets.0 != resolved.sheets.1)
    }

    /// The first line, along the axis of the edit, of the cells that `area` covers; `None` for
    /// whole lines across it.
    fn low_along(&self, area: Area) -> Option<u32> {
        match (area, self.edit.axis()) {
            (Area::Cell(cell), Axis::Rows) => Some(cell.row.index),
            (Area::Cell(cell), Axis::Columns) => Some(cell.col.index),
            (Area::Range(from, to), Axis::Rows) => Some(from.row.index.min(to.row.index)),
            (Area::Range(from, to), Axis::Columns) => Some(from.col.index.min(to.col.index)),
            (Area::Rows(from, to), Axis::Rows) | (Area::Columns(from, to), Axis::Columns) => {
                Some(from.index.min(to.index))
            }
            (Area::Rows(..), Axis::Columns) | (Area::Columns(..), Axis::Rows) => None,
        }
    }

    /// Whether `reference` reads the sheet that the edit changes, alone or in a range of sheets.
    fn touches(&self, reference: &Reference) -> bool {
        let sheet = self.edit.sheet();
        resolve(reference, self.sheets, self.current)
            .is_some_and(|resolved| (resolved.sheets.0..=resolved.sheets.1).contains(&sheet))
    }

    /// Whether `reference` reads several sheets and starts, along the axis of the edit, after the
    /// lines deleted or at or after the insertion point: its cells move in one of its sheets
    /// only, and it keeps its text.
    fn keeps_text(&self, reference: &Reference) -> bool {
        let after = match self.edit {
            Edit::Delete(deletion) => deletion.first.saturating_add(deletion.count),
            Edit::Insert(insertion) => insertion.first,
        };
        self.touches(reference)
            && self.spans_sheets(reference)
            && self
                .low_along(reference.area)
                .is_some_and(|low| low >= after)
    }

    /// Whether the cells of `area` lose some to the deletion, or gain some from the insertion:
    /// whole lines across the edit always do, since every line of the sheet is cut or grows.
    ///
    /// A reference to several sheets is calculated again when it reaches the first line that
    /// the edit deletes or inserts before, or goes past it: its cells there change or move.
    fn changes_cells(&self, area: Area, several_sheets: bool) -> bool {
        let edit = self.edit;
        let along = |low: u32, high: u32| match edit {
            Edit::Insert(Insertion { first, .. }) | Edit::Delete(Deletion { first, .. })
                if several_sheets =>
            {
                high >= first
            }
            Edit::Delete(deletion) => {
                low < deletion.first.saturating_add(deletion.count) && high >= deletion.first
            }
            Edit::Insert(insertion) => {
                let last = limit(insertion.axis) - 1;
                (low < insertion.first && insertion.first <= high) || (low == 0 && high == last)
            }
        };
        let span =
            |from: AxisRef, to: AxisRef| along(from.index.min(to.index), from.index.max(to.index));
        match (area, edit.axis()) {
            (Area::Cell(cell), Axis::Rows) => {
                (matches!(edit, Edit::Delete(_)) || several_sheets)
                    && along(cell.row.index, cell.row.index)
            }
            (Area::Cell(cell), Axis::Columns) => {
                (matches!(edit, Edit::Delete(_)) || several_sheets)
                    && along(cell.col.index, cell.col.index)
            }
            (Area::Range(from, to), Axis::Rows) => span(from.row, to.row),
            (Area::Range(from, to), Axis::Columns) => span(from.col, to.col),
            (Area::Rows(from, to), Axis::Rows) | (Area::Columns(from, to), Axis::Columns) => {
                span(from, to)
            }
            (Area::Rows(..), Axis::Columns) | (Area::Columns(..), Axis::Rows) => true,
        }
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
            Kind::Reference(reference) if self.keeps_text(reference) => kind.clone(),
            Kind::Reference(reference) if self.touches(reference) => {
                match self.area(reference.area) {
                    Some(area) => Kind::Reference(Reference {
                        sheets: reference.sheets.clone(),
                        area,
                    }),
                    None => Kind::ReferenceError(None),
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
    use super::{
        Axis, Deletion, Edit, Insertion, delete_span, insert_span, reads_changed_cells,
        reads_own_position, uses_name,
    };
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
    fn a_deletion_of_rows_moves_the_later_references_and_turns_the_deleted_ones_into_errors()
    -> Result<(), crate::Error> {
        assert_eq!(after("A1+A2+A3+A4", Axis::Rows, 1, 2)?, "A1+#REF!+#REF!+A2");
        Ok(())
    }

    #[test]
    fn a_deletion_of_columns_moves_the_later_references_and_turns_the_deleted_ones_into_errors()
    -> Result<(), crate::Error> {
        assert_eq!(after("$B$1+C1+D1", Axis::Columns, 1, 1)?, "#REF!+B1+C1");
        Ok(())
    }

    #[test]
    fn deletion_inside_a_range_shrinks_it() -> Result<(), crate::Error> {
        assert_eq!(after("SUM(A1:A5)", Axis::Rows, 1, 2)?, "SUM(A1:A3)");
        assert_eq!(after("SUM(A1:A3)", Axis::Rows, 2, 3)?, "SUM(A1:A2)");
        Ok(())
    }

    #[test]
    fn deletion_of_all_but_one_row_of_a_range_leaves_a_cell() -> Result<(), crate::Error> {
        assert_eq!(after("SUM(A3:A5)", Axis::Rows, 0, 4)?, "SUM(A1)");
        Ok(())
    }

    #[test]
    fn deletion_of_a_whole_range_leaves_a_reference_error() -> Result<(), crate::Error> {
        assert_eq!(after("SUM(A2:A3)", Axis::Rows, 1, 2)?, "SUM(#REF!)");
        Ok(())
    }

    #[test]
    fn deletion_of_columns_shrinks_a_range_of_columns() -> Result<(), crate::Error> {
        assert_eq!(after("SUM(B1:D1)", Axis::Columns, 0, 2)?, "SUM(A1:B1)");
        Ok(())
    }

    #[test]
    fn a_deletion_leaves_the_references_to_other_sheets_as_they_are() -> Result<(), crate::Error> {
        assert_eq!(after("S2!A2+S1!A2", Axis::Rows, 1, 1)?, "'S2'!A2+#REF!");
        Ok(())
    }

    const SHEETS: [&str; 4] = ["S1", "S2", "S3", "S4"];

    fn rewritten(text: &str, sheet: usize) -> Result<String, crate::Error> {
        let expression = parse(text, Dialect::Ooxml, Context::default())?;
        let edit = Edit::delete(sheet, Axis::Rows, 1, 1);
        Ok(print(
            &super::adjust_span(&expression, &SHEETS, 3, edit),
            Dialect::Ooxml,
        ))
    }

    fn changed_by_the_deletion(text: &str) -> Result<bool, crate::Error> {
        let expression = parse(text, Dialect::Ooxml, Context::default())?;
        let edit = Edit::delete(1, Axis::Rows, 1, 1);
        Ok(reads_changed_cells(&expression, &SHEETS, 3, edit))
    }

    #[test]
    fn deletion_in_a_sheet_of_a_range_of_sheets_shrinks_the_range() -> Result<(), crate::Error> {
        assert_eq!(rewritten("SUM(S1:S3!A1:A5)", 1)?, "SUM('S1:S3'!A1:A4)");
        Ok(())
    }

    #[test]
    fn deletion_in_a_sheet_of_a_range_of_sheets_leaves_the_rows_above_the_deleted_one()
    -> Result<(), crate::Error> {
        assert_eq!(rewritten("SUM(S1:S3!A3:A5)", 1)?, "SUM('S1:S3'!A3:A5)");
        Ok(())
    }

    #[test]
    fn deletion_of_the_cell_of_a_range_of_sheets_leaves_a_reference_error()
    -> Result<(), crate::Error> {
        assert_eq!(rewritten("SUM(S1:S3!B2)", 2)?, "SUM(#REF!)");
        Ok(())
    }

    #[test]
    fn deletion_in_a_sheet_outside_a_range_of_sheets_leaves_it() -> Result<(), crate::Error> {
        assert_eq!(rewritten("SUM(S1:S2!A1:A5)", 2)?, "SUM('S1:S2'!A1:A5)");
        Ok(())
    }

    #[test]
    fn a_range_of_sheets_that_holds_cells_below_the_deletion_reads_changed_cells()
    -> Result<(), crate::Error> {
        assert!(changed_by_the_deletion("SUM(S1:S3!A6:A8)")?);
        Ok(())
    }

    #[test]
    fn a_range_of_sheets_that_holds_cells_above_the_deletion_reads_no_changed_cell()
    -> Result<(), crate::Error> {
        assert!(!changed_by_the_deletion("SUM(S1:S3!A1)")?);
        Ok(())
    }

    #[test]
    fn row_deletion_keeps_whole_columns() -> Result<(), crate::Error> {
        assert_eq!(
            after("SUM(A:A)+SUM(2:3)", Axis::Rows, 1, 1)?,
            "SUM(A:A)+SUM(2:2)"
        );
        Ok(())
    }

    fn changes(text: &str, edit: Edit) -> Result<bool, crate::Error> {
        let expression = parse(text, Dialect::Ooxml, Context::default())?;
        Ok(reads_changed_cells(&expression, &["S1", "S2"], 0, edit))
    }

    #[test]
    fn deletion_changes_cells_it_removes() -> Result<(), crate::Error> {
        let column_c = Edit::delete(0, Axis::Columns, 2, 1);
        for (text, expected) in [
            ("A1+1", false),
            ("D1+1", false),
            ("C1+1", true),
            ("SUM(D1:E1)", false),
            ("SUM(A1:E1)", true),
            ("SUM(A1:B1)+SUM(C1:C2)", true),
            ("SUM(B1:B3)+SUM(D1:D3)", false),
            ("SUM(A:A)", false),
            ("SUM(C:C)", true),
            ("SUM(D:F)", false),
            ("SUM(1:1)", true),
            ("S2!C1+1", false),
        ] {
            assert_eq!(changes(text, column_c)?, expected, "{text}");
        }
        let row_three = Edit::delete(0, Axis::Rows, 2, 1);
        for (text, expected) in [
            ("SUM(1:1)", false),
            ("SUM(A1:F2)", false),
            ("SUM(A1:F3)", true),
            ("SUM(A:A)", true),
            ("SUM(2:3)", true),
            ("SUM(4:4)", false),
        ] {
            assert_eq!(changes(text, row_three)?, expected, "{text}");
        }
        Ok(())
    }

    #[test]
    fn insertion_changes_ranges_it_grows() -> Result<(), crate::Error> {
        let before_c = Edit::insert(0, Axis::Columns, 2, 1);
        for (text, expected) in [
            ("C1+1", false),
            ("SUM(C1:E1)", false),
            ("SUM(A1:B1)", false),
            ("SUM(B1:D1)", true),
            ("SUM(A1:F1)", true),
            ("SUM(A:A)", false),
            ("SUM(A:E)", true),
            ("SUM(C:E)", false),
            ("SUM(1:1)", true),
        ] {
            assert_eq!(changes(text, before_c)?, expected, "{text}");
        }
        let before_row_three = Edit::insert(0, Axis::Rows, 2, 1);
        for (text, expected) in [
            ("SUM(A1:A3)", true),
            ("SUM(A3:A5)", false),
            ("SUM(A:A)", true),
            ("SUM(1:1)", false),
            ("SUM(2:3)", true),
        ] {
            assert_eq!(changes(text, before_row_three)?, expected, "{text}");
        }
        Ok(())
    }

    #[test]
    fn a_formula_that_calls_row_or_column_reads_its_own_position() -> Result<(), crate::Error> {
        let read = |text| parse(text, Dialect::Ooxml, Context::default());
        assert!(reads_own_position(&read("1+ROW(A1)")?));
        assert!(reads_own_position(&read("COLUMN()")?));
        Ok(())
    }

    #[test]
    fn a_formula_that_counts_rows_reads_no_own_position() -> Result<(), crate::Error> {
        let read = |text| parse(text, Dialect::Ooxml, Context::default());
        assert!(!reads_own_position(&read("ROWS(A1:A2)+SUM(A1)")?));
        Ok(())
    }

    #[test]
    fn a_formula_that_writes_a_name_uses_it() -> Result<(), crate::Error> {
        let context = Context {
            names: &["Total"],
            sheets: None,
        };
        let names = vec![sheetrs_core::uppercase_name("total")];
        assert!(uses_name(
            &parse("SUM(total)", Dialect::Ooxml, context)?,
            &names
        ));
        Ok(())
    }

    #[test]
    fn a_formula_that_writes_no_name_uses_none() -> Result<(), crate::Error> {
        let context = Context {
            names: &["Total"],
            sheets: None,
        };
        let names = vec![sheetrs_core::uppercase_name("total")];
        assert!(!uses_name(
            &parse("SUM(A1)", Dialect::Ooxml, context)?,
            &names
        ));
        Ok(())
    }

    /// A name that the office takes for another is used by a formula that writes the other.
    #[test]
    fn a_formula_that_writes_a_name_the_office_takes_for_another_uses_it()
    -> Result<(), crate::Error> {
        let context = Context {
            names: &["Σ"],
            sheets: None,
        };
        let names = vec![sheetrs_core::uppercase_name("Σ")];
        assert!(uses_name(&parse("ς+1", Dialect::Ooxml, context)?, &names));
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
    fn insertion_of_rows_moves_later_references() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("A1+A2+$A$3+A4", Axis::Rows, 2, 2)?,
            "A1+A2+$A$5+A6"
        );
        Ok(())
    }

    #[test]
    fn insertion_of_columns_moves_later_references() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("A1+B1+C1", Axis::Columns, 1, 1)?,
            "A1+C1+D1"
        );
        Ok(())
    }

    #[test]
    fn a_range_grows_with_an_insertion_inside_it() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("SUM(A1:A5)", Axis::Rows, 2, 1)?,
            "SUM(A1:A6)"
        );
        assert_eq!(
            after_insertion("SUM(A1:A5)", Axis::Rows, 1, 3)?,
            "SUM(A1:A8)"
        );
        Ok(())
    }

    #[test]
    fn a_range_does_not_grow_with_an_insertion_after_it() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("SUM(A1:A5)", Axis::Rows, 5, 1)?,
            "SUM(A1:A5)"
        );
        Ok(())
    }

    #[test]
    fn a_range_moves_with_an_insertion_before_it() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("SUM(A3:A5)", Axis::Rows, 2, 1)?,
            "SUM(A4:A6)"
        );
        assert_eq!(
            after_insertion("SUM(A3:A5)", Axis::Rows, 0, 1)?,
            "SUM(A4:A6)"
        );
        Ok(())
    }

    #[test]
    fn a_range_of_columns_grows_with_an_insertion_of_columns_inside_it() -> Result<(), crate::Error>
    {
        assert_eq!(
            after_insertion("SUM(B1:D1)", Axis::Columns, 2, 2)?,
            "SUM(B1:F1)"
        );
        Ok(())
    }

    #[test]
    fn whole_row_ranges_follow_the_axis_of_the_insertion_of_rows() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("SUM(A:A)+SUM(3:3)+SUM(2:4)", Axis::Rows, 1, 1)?,
            "SUM(A:A)+SUM(4:4)+SUM(3:5)"
        );
        Ok(())
    }

    #[test]
    fn whole_column_ranges_follow_the_axis_of_the_insertion_of_columns() -> Result<(), crate::Error>
    {
        assert_eq!(
            after_insertion("SUM(B:C)+SUM(3:3)", Axis::Columns, 1, 1)?,
            "SUM(C:D)+SUM(3:3)"
        );
        Ok(())
    }

    #[test]
    fn a_range_that_covers_a_whole_axis_becomes_a_whole_range_after_an_insertion()
    -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("SUM(A1:A1048576)", Axis::Rows, 0, 1)?,
            "SUM(A:A)"
        );
        Ok(())
    }

    #[test]
    fn a_range_that_does_not_start_at_the_first_row_stays_a_range_to_the_last_after_an_insertion()
    -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("SUM(A2:A1048576)", Axis::Rows, 0, 1)?,
            "SUM(A3:A1048576)"
        );
        Ok(())
    }

    #[test]
    fn a_range_of_sheets_grows_with_an_insertion_in_one_of_them() -> Result<(), crate::Error> {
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
    fn insertion_keeps_other_sheet_reference() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("S2!A2+S1!A2", Axis::Rows, 1, 1)?,
            "'S2'!A2+'S1'!A3"
        );
        Ok(())
    }

    #[test]
    fn a_reference_pushed_out_of_the_sheet_is_an_error() -> Result<(), crate::Error> {
        assert_eq!(after_insertion("A1048576", Axis::Rows, 0, 1)?, "#REF!");
        Ok(())
    }

    #[test]
    fn a_range_to_the_last_row_stays_a_range_to_the_last_row() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("SUM(A2:A1048576)", Axis::Rows, 0, 1)?,
            "SUM(A3:A1048576)"
        );
        Ok(())
    }

    #[test]
    fn a_whole_column_moves_with_an_insertion_of_columns() -> Result<(), crate::Error> {
        assert_eq!(
            after_insertion("SUM(A:A)", Axis::Columns, 0, 1)?,
            "SUM(B:B)"
        );
        Ok(())
    }
}
