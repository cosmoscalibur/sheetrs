//! Rewriting a formula after a rectangle of cells is moved to another place: the references that
//! cover only cells of the rectangle follow them, and nothing else changes.

use sheetrs_core::{AxisRef, MAX_COLS, MAX_ROWS};

use crate::ast::{Area, Argument, Cell, Expr, Kind, Reference, Sheets};
use crate::resolve::resolve;

/// A rectangle of cells that moves, from where it is to where it goes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Relocation {
    /// The place in the workbook of the sheet the cells leave.
    pub from_sheet: usize,
    /// The first and last row of the rectangle, from zero.
    pub rows: (u32, u32),
    /// The first and last column of the rectangle, from zero.
    pub columns: (u32, u32),
    /// The place in the workbook of the sheet the cells go to.
    pub to_sheet: usize,
    /// How many rows down the rectangle goes; negative for up.
    pub down: i64,
    /// How many columns right the rectangle goes; negative for left.
    pub right: i64,
}

/// What the references of `expression` are after `moved`, for a formula that is in the sheet
/// `before` of a workbook whose sheets are called `sheets` and that is in the sheet `after` once
/// the cells have moved (the two differ for a formula inside the rectangle that goes to another
/// sheet).
///
/// A reference follows the cells when it names one sheet, the one that they leave, and covers
/// only cells of the rectangle; one that covers any other, a range of sheets included, stays as
/// it is. A reference that stays still reads the cells it read, so it names its sheet when the
/// formula changes sheet, and a reference that follows names the sheet the cells go to unless it
/// is in that sheet.
#[must_use]
pub fn relocate(
    expression: &Expr,
    sheets: &[&str],
    before: usize,
    after: usize,
    moved: Relocation,
) -> Expr {
    Walk {
        sheets,
        before,
        after,
        moved,
    }
    .expression(expression)
}

struct Walk<'a> {
    sheets: &'a [&'a str],
    before: usize,
    after: usize,
    moved: Relocation,
}

fn shifted(axis: AxisRef, by: i64, limit: u32) -> Option<AxisRef> {
    let index = u32::try_from(i64::from(axis.index) + by)
        .ok()
        .filter(|index| *index < limit)?;
    Some(AxisRef {
        index,
        absolute: axis.absolute,
    })
}

fn within(index: u32, (low, high): (u32, u32)) -> bool {
    (low..=high).contains(&index)
}

impl Walk<'_> {
    /// The area after the move, when all of it is in the rectangle.
    fn follow(&self, area: Area) -> Option<Area> {
        let moved = self.moved;
        let whole_columns = moved.rows == (0, MAX_ROWS - 1);
        let whole_rows = moved.columns == (0, MAX_COLS - 1);
        let cell = |cell: Cell| -> Option<Cell> {
            (within(cell.row.index, moved.rows) && within(cell.col.index, moved.columns))
                .then_some(())?;
            Some(Cell {
                col: shifted(cell.col, moved.right, MAX_COLS)?,
                row: shifted(cell.row, moved.down, MAX_ROWS)?,
            })
        };
        match area {
            Area::Cell(only) => Some(Area::Cell(cell(only)?)),
            Area::Range(from, to) => Some(Area::Range(cell(from)?, cell(to)?)),
            Area::Columns(from, to) if whole_columns => {
                let (low, high) = (from.index.min(to.index), from.index.max(to.index));
                (within(low, moved.columns) && within(high, moved.columns)).then_some(())?;
                Some(Area::Columns(
                    shifted(from, moved.right, MAX_COLS)?,
                    shifted(to, moved.right, MAX_COLS)?,
                ))
            }
            Area::Rows(from, to) if whole_rows => {
                let (low, high) = (from.index.min(to.index), from.index.max(to.index));
                (within(low, moved.rows) && within(high, moved.rows)).then_some(())?;
                Some(Area::Rows(
                    shifted(from, moved.down, MAX_ROWS)?,
                    shifted(to, moved.down, MAX_ROWS)?,
                ))
            }
            Area::Columns(..) | Area::Rows(..) => None,
        }
    }

    fn reference(&self, reference: &Reference) -> Reference {
        let Some(resolved) = resolve(reference, self.sheets, self.before) else {
            return reference.clone();
        };
        let single = resolved.sheets.0 == resolved.sheets.1;
        if !single
            || reference
                .sheets
                .as_ref()
                .is_some_and(|named| named.last.is_some())
        {
            return reference.clone();
        }
        let sheet = resolved.sheets.0;
        let followed = if sheet == self.moved.from_sheet {
            self.follow(reference.area)
        } else {
            None
        };
        let target = if followed.is_some() {
            self.moved.to_sheet
        } else {
            sheet
        };
        let area = followed.unwrap_or(reference.area);
        // A reference without a sheet reads the sheet of its formula; one with a sheet keeps
        // naming it.
        let named = reference.sheets.is_some() || target != self.after;
        let sheets = if named {
            self.sheets.get(target).map(|name| Sheets {
                first: match &reference.sheets {
                    Some(written) if sheet == target => written.first.clone(),
                    _ => (*name).to_owned(),
                },
                last: None,
                repeated: reference
                    .sheets
                    .as_ref()
                    .is_some_and(|written| written.repeated),
                first_relative: reference
                    .sheets
                    .as_ref()
                    .is_some_and(|written| written.first_relative),
                last_relative: false,
            })
        } else {
            None
        };
        Reference { sheets, area }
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
            Kind::Reference(reference) => Kind::Reference(self.reference(reference)),
            Kind::Call {
                function,
                arguments,
                close_before,
                spaced,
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
                spaced: *spaced,
            },
            Kind::Unary(signs, operand) => Kind::Unary(signs.clone(), self.boxed(operand)),
            Kind::Percent(operand, signs) => Kind::Percent(self.boxed(operand), signs.clone()),
            Kind::Chain { first, links } => Kind::Chain {
                first: self.boxed(first),
                links: links
                    .iter()
                    .map(|link| link.with_operand(self.expression(&link.operand)))
                    .collect(),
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
    use super::{Relocation, relocate};
    use crate::{Context, Dialect, parse, print};

    const SHEETS: [&str; 2] = ["S1", "S2"];

    /// A1:C3 of the first sheet goes to A6 of the same sheet.
    const SAME_SHEET: Relocation = Relocation {
        from_sheet: 0,
        rows: (0, 2),
        columns: (0, 2),
        to_sheet: 0,
        down: 5,
        right: 0,
    };

    /// A1:C3 of the first sheet goes to B5 of the second.
    const OTHER_SHEET: Relocation = Relocation {
        from_sheet: 0,
        rows: (0, 2),
        columns: (0, 2),
        to_sheet: 1,
        down: 4,
        right: 1,
    };

    fn after(
        text: &str,
        before: usize,
        after_sheet: usize,
        moved: Relocation,
    ) -> Result<String, crate::Error> {
        let expression = parse(text, Dialect::Ooxml, Context::default())?;
        Ok(print(
            &relocate(&expression, &SHEETS, before, after_sheet, moved),
            Dialect::Ooxml,
        ))
    }

    #[test]
    fn references_inside_the_rectangle_follow_the_move() -> Result<(), crate::Error> {
        assert_eq!(
            after("A1+$B$2+C4+SUM(A1:B2)", 0, 0, SAME_SHEET)?,
            "A6+$B$7+C4+SUM(A6:B7)"
        );
        Ok(())
    }

    #[test]
    fn a_range_that_the_rectangle_covers_in_part_stays() -> Result<(), crate::Error> {
        assert_eq!(
            after("SUM(A1:A9)+SUM(B3:B4)+A:A+1:1", 0, 0, SAME_SHEET)?,
            "SUM(A1:A9)+SUM(B3:B4)+A:A+1:1"
        );
        Ok(())
    }

    #[test]
    fn whole_lines_follow_a_rectangle_of_whole_lines() -> Result<(), crate::Error> {
        let columns = Relocation {
            from_sheet: 0,
            rows: (0, sheetrs_core::MAX_ROWS - 1),
            columns: (0, 0),
            to_sheet: 0,
            down: 0,
            right: 4,
        };
        assert_eq!(
            after("SUM(A:A)+SUM(A1:A2)+B1", 0, 0, columns)?,
            "SUM(E:E)+SUM(E1:E2)+B1"
        );
        Ok(())
    }

    #[test]
    fn a_range_of_sheets_and_the_other_sheets_stay() -> Result<(), crate::Error> {
        assert_eq!(
            after("SUM(S1:S2!A1)+S2!A1", 0, 0, SAME_SHEET)?,
            "SUM('S1:S2'!A1)+'S2'!A1"
        );
        Ok(())
    }

    #[test]
    fn a_reference_that_follows_a_move_to_another_sheet_is_moved_with_it()
    -> Result<(), crate::Error> {
        assert_eq!(after("A1+S1!B2", 1, 1, OTHER_SHEET)?, "A1+'S2'!C6");
        Ok(())
    }

    #[test]
    fn a_reference_inside_the_move_names_the_sheet_it_moves_to() -> Result<(), crate::Error> {
        assert_eq!(after("A1+S1!B2", 0, 0, OTHER_SHEET)?, "'S2'!B5+'S2'!C6");
        Ok(())
    }

    #[test]
    fn a_moved_formula_keeps_reading_what_it_read() -> Result<(), crate::Error> {
        // E1 is outside the rectangle: it was in the sheet of the formula and still is read there.
        assert_eq!(
            after("E1+A1+S2!A1", 0, 1, OTHER_SHEET)?,
            "'S1'!E1+B5+'S2'!A1"
        );
        Ok(())
    }
}
