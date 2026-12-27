//! Moving a formula to another cell: the references that are not absolute move with it.

use sheetrs_core::{AxisRef, MAX_COLS, MAX_ROWS};

use crate::ast::{Area, Argument, Cell, Expr, Kind, Reference, Sheets};

/// The formula of the cell `rows` rows and `columns` columns away from the one `expression` is
/// the formula of. A reference that would leave the sheet becomes the error of a reference that
/// is not there.
#[must_use]
pub fn shift(expression: &Expr, rows: i64, columns: i64) -> Expr {
    Moved {
        rows,
        columns,
        into_calls: true,
        sheet: None,
    }
    .expr(expression)
}

/// Like [`shift`], leaving the arguments of the calls as they are: the way `LibreOffice` moves to
/// `A1` the references of a name written from another cell when it saves it to XLSX.
#[must_use]
pub fn shift_outside_calls(expression: &Expr, rows: i64, columns: i64) -> Expr {
    Moved {
        rows,
        columns,
        into_calls: false,
        sheet: None,
    }
    .expr(expression)
}

fn axis(axis: AxisRef, by: i64, limit: u32) -> Option<AxisRef> {
    if axis.absolute {
        return Some(axis);
    }
    let moved = i64::from(axis.index) + by;
    u32::try_from(moved)
        .ok()
        .filter(|index| *index < limit)
        .map(|index| AxisRef {
            index,
            absolute: false,
        })
}

fn cell(cell: Cell, rows: i64, columns: i64) -> Option<Cell> {
    Some(Cell {
        col: axis(cell.col, columns, MAX_COLS)?,
        row: axis(cell.row, rows, MAX_ROWS)?,
    })
}

fn area(area: Area, rows: i64, columns: i64) -> Option<Area> {
    Some(match area {
        Area::Cell(only) => Area::Cell(cell(only, rows, columns)?),
        Area::Range(from, to) => Area::Range(cell(from, rows, columns)?, cell(to, rows, columns)?),
        Area::Columns(from, to) => {
            Area::Columns(axis(from, columns, MAX_COLS)?, axis(to, columns, MAX_COLS)?)
        }
        Area::Rows(from, to) => Area::Rows(axis(from, rows, MAX_ROWS)?, axis(to, rows, MAX_ROWS)?),
    })
}

/// `expression` with `sheet` named by each reference that names none, as `LibreOffice` saves the
/// expression of a name.
pub(crate) fn in_sheet(expression: &Expr, sheet: &str) -> Expr {
    Moved {
        rows: 0,
        columns: 0,
        into_calls: true,
        sheet: Some(sheet),
    }
    .expr(expression)
}

/// A move of the references of an expression that are not absolute.
#[derive(Clone, Copy)]
struct Moved<'a> {
    rows: i64,
    columns: i64,
    into_calls: bool,
    /// The sheet for the references that name none.
    sheet: Option<&'a str>,
}

impl Moved<'_> {
    fn expr(self, expression: &Expr) -> Expr {
        Expr {
            before: expression.before.clone(),
            kind: self.kind(&expression.kind),
        }
    }

    fn boxed(self, expression: &Expr) -> Box<Expr> {
        Box::new(self.expr(expression))
    }

    fn kind(self, kind: &Kind) -> Kind {
        match kind {
            Kind::Reference(reference) => match area(reference.area, self.rows, self.columns) {
                Some(moved) => Kind::Reference(Reference {
                    sheets: reference.sheets.clone().or_else(|| {
                        self.sheet.map(|name| Sheets {
                            first: name.to_owned(),
                            last: None,
                            repeated: false,
                            first_relative: false,
                            last_relative: false,
                        })
                    }),
                    area: moved,
                }),
                None => Kind::ReferenceError(None),
            },
            Kind::Call {
                function,
                arguments,
                close_before,
                spaced,
            } if self.into_calls => Kind::Call {
                function: function.clone(),
                arguments: arguments
                    .iter()
                    .map(|argument| Argument {
                        value: self.expr(&argument.value),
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
                    .map(|link| link.with_operand(self.expr(&link.operand)))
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
                            .map(|(item, before)| (self.expr(item), before.clone()))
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
    use super::shift;
    use crate::{Context, Dialect, parse, print};

    fn moved(text: &str, rows: i64, columns: i64) -> Result<String, crate::Error> {
        let expression = parse(text, Dialect::Ooxml, Context::default())?;
        Ok(print(&shift(&expression, rows, columns), Dialect::Ooxml))
    }

    #[test]
    fn relative_references_move_and_absolute_ones_stay() -> Result<(), crate::Error> {
        assert_eq!(moved("SUM($A1:B$2)+C3", 1, 2)?, "SUM($A2:D$2)+E4");
        Ok(())
    }

    #[test]
    fn whole_column_and_row_references_move_with_their_axis() -> Result<(), crate::Error> {
        assert_eq!(moved("A:B+1:2", 1, 1)?, "B:C+2:3");
        Ok(())
    }

    #[test]
    fn a_reference_that_leaves_the_sheet_is_an_error() -> Result<(), crate::Error> {
        assert_eq!(moved("A1+1", -1, 0)?, "#REF!+1");
        Ok(())
    }
}
