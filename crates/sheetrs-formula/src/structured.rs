//! Structured references: what `Table[Column]` and the name of a table stand for in a workbook.

use sheetrs_core::{AxisRef, CellPos, SheetView, Table, ValueRef, Workbook, is_same_name};

use crate::ast::{Area, Cell, Expr, Kind, Reference, Sheets};
use crate::{map_leaves, visit};

/// The place in `table` of the column called `name`: by the name that the table was read with,
/// which a formula keeps meaning when the header cell is edited, and else by the text of the
/// header cell.
fn column(view: &SheetView<'_>, table: &Table, name: &str) -> Option<u32> {
    let (first, last) = table.area;
    let index = table
        .columns
        .iter()
        .position(|column| is_same_name(column, name))
        .or_else(|| {
            (first.col..=last.col).position(|col| {
                let cell = view.get(CellPos {
                    row: first.row,
                    col,
                });
                table.header
                    && cell.is_some_and(|cell| {
                        matches!(cell.value, ValueRef::Text(text) if is_same_name(text, name))
                    })
            })
        })?;
    u32::try_from(index).ok()
}

/// The table called `name`, with its sheet.
fn table<'a>(workbook: &'a Workbook, name: &str) -> Option<(SheetView<'a>, &'a Table)> {
    workbook.sheets().find_map(|view| {
        view.named_tables()
            .iter()
            .find(|table| is_same_name(&table.name, name))
            .map(|table| (view, table))
    })
}

/// The reference to the cells from `first` to `last` of the sheet `sheet`, whose rows are relative
/// when `this_row` is set, as the office writes a reference to the row of the formula.
fn cells(sheet: &str, first: CellPos, last: CellPos, this_row: bool) -> Kind {
    let cell = |at: CellPos| Cell {
        col: AxisRef {
            index: at.col,
            absolute: true,
        },
        row: AxisRef {
            index: at.row,
            absolute: !this_row,
        },
    };
    let area = if first == last {
        Area::Cell(cell(first))
    } else {
        Area::Range(cell(first), cell(last))
    };
    Kind::Reference(Reference {
        sheets: Some(Sheets {
            first: sheet.to_owned(),
            last: None,
            repeated: false,
            last_relative: false,
        }),
        area,
    })
}

/// All the cells of the table called `name`, which is what its name alone reads; `None` when the
/// workbook has no such table.
pub(crate) fn table_range(workbook: &Workbook, name: &str) -> Option<Kind> {
    let (view, table) = table(workbook, name)?;
    Some(cells(view.name(), table.area.0, table.area.1, false))
}

/// The items of a specifier without its outer brackets: the texts of its brackets, or itself when
/// it has none. A `'` takes the next character as it is.
fn items(specifier: &str) -> Vec<String> {
    let inner = specifier
        .strip_prefix('[')
        .and_then(|rest| rest.strip_suffix(']'))
        .unwrap_or(specifier);
    let mut items = Vec::new();
    let mut item = String::new();
    let mut depth = 0_usize;
    let mut characters = inner.chars();
    let bracketed = inner.trim_start().starts_with('[');
    while let Some(character) = characters.next() {
        match character {
            '\'' => item.extend(characters.next()),
            '[' => depth += 1,
            ']' => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    items.push(std::mem::take(&mut item));
                }
            }
            other if depth > 0 || !bracketed => item.push(other),
            _ => {}
        }
    }
    if !bracketed && !item.is_empty() {
        items.push(item);
    }
    items
}

/// What the structured reference `name` followed by `specifier` stands for in the formula of the
/// cell `at`: a reference, or what the office reads of a part that the table does not have. `None`
/// when the workbook has no table called `name`.
#[must_use]
pub(crate) fn expand_table(
    workbook: &Workbook,
    name: &str,
    specifier: &str,
    (at, place): (CellPos, Place),
) -> Option<Kind> {
    let (view, table) = table(workbook, name)?;
    let (first, last) = table.area;
    // A table whose rows were all deleted keeps its header and no data.
    let top = first.row + u32::from(table.header);
    let bottom = last.row.checked_sub(u32::from(table.totals));
    let data = bottom
        .filter(|bottom| *bottom >= top)
        .map(|bottom| (top, bottom));
    let mut rows: Option<(u32, u32)> = None;
    let mut columns: Option<(u32, u32)> = None;
    let mut this_row = false;
    let mut part_missing = false;
    for item in items(specifier) {
        let part = match item.to_ascii_lowercase().as_str() {
            "#all" => Some((first.row, last.row)),
            "#data" => {
                part_missing |= data.is_none();
                data
            }
            "#headers" if table.header => Some((first.row, first.row)),
            "#totals" if table.totals => Some((last.row, last.row)),
            "#headers" | "#totals" => {
                part_missing = true;
                None
            }
            "#this row" => {
                // Only a row of data has a part in this row.
                // A name is written from its base cell, whose row moves with the cell that
                // uses it, and is judged there.
                if place == Place::Cell
                    && !data.is_some_and(|(top, bottom)| (top..=bottom).contains(&at.row))
                {
                    return Some(Kind::Error("#VALUE!".to_owned()));
                }
                this_row = true;
                Some((at.row, at.row))
            }
            _ => {
                let Some(col) = column(&view, table, &item) else {
                    // The office keeps the text of a column that it does not find, in lower case,
                    // as a name that is not defined.
                    return Some(Kind::Name {
                        text: item.to_lowercase(),
                        defined: false,
                    });
                };
                let col = first.col + col;
                columns =
                    Some(columns.map_or((col, col), |(low, high)| (low.min(col), high.max(col))));
                None
            }
        };
        if let Some((top, bottom)) = part {
            rows = Some(rows.map_or((top, bottom), |(low, high)| {
                (low.min(top), high.max(bottom))
            }));
        }
    }
    let Some((top, bottom)) = rows.or(data.filter(|_| !part_missing)) else {
        return Some(Kind::ReferenceError(None));
    };
    let (left, right) = columns.unwrap_or((first.col, last.col));
    let from = CellPos {
        row: top,
        col: left,
    };
    let to = CellPos {
        row: bottom,
        col: right,
    };
    Some(cells(view.name(), from, to, this_row))
}

/// Where the text of a structured reference is written.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Place {
    /// In the formula of a cell.
    Cell,
    /// In a name, a validation or a condition, whose references are written from a base cell.
    Base,
}

/// The expression of the formula of the cell `at` with its structured references, and the names
/// of tables that stand alone, written as the references that they read; `None` when it names a
/// table that the workbook does not have.
#[must_use]
pub fn expand_tables(
    workbook: &Workbook,
    expression: Expr,
    at: CellPos,
    place: Place,
) -> Option<Expr> {
    let tables = workbook
        .sheets()
        .any(|view| !view.named_tables().is_empty());
    let mut structured = false;
    let mut named = false;
    visit(&expression, &mut |kind| match kind {
        Kind::TableReference { .. } => structured = true,
        Kind::Name { .. } => named = true,
        _ => {}
    });
    if !(structured || tables && named) {
        return Some(expression);
    }
    map_leaves(&expression, &mut |kind| match kind {
        Kind::TableReference { table, specifier } => {
            expand_table(workbook, table, specifier, (at, place))
                .map(Some)
                .ok_or(())
        }
        // A defined name comes before a table of the same name.
        Kind::Name { text, .. } => Ok(table_range(workbook, text).filter(|_| {
            !workbook
                .names()
                .iter()
                .any(|name| is_same_name(&name.name, text))
        })),
        _ => Ok(None),
    })
    .ok()
}
