//! The plan of operations that prepares the workbook of a production flow: the columns are found
//! by their headers, the rows are filtered, the formulas of the columns that stay become values
//! and the columns before them are deleted.

use sheetrs_core::{CellPos, ValueRef, Workbook};

use crate::{Matching, Operation, Part, Reference, Refs, RowsRef, Search};

/// What the flow looks for.
#[derive(Debug, Clone, Copy)]
pub struct Rules<'a> {
    /// The sheet with the table that is filtered.
    pub table: &'a str,
    /// The header of the column that the columns before it are deleted up to.
    pub key_header: &'a str,
    /// The header of the column that decides which rows stay visible.
    pub filter_header: &'a str,
    /// The number that the filter column has in the rows that are hidden: the filter keeps the
    /// rows that have anything else, a text that reads as the number included.
    pub hidden_value: f64,
    /// How many columns after the key stay as they are, with their formulas.
    pub columns_kept: u32,
    /// The sheets that only lose their first columns.
    pub other_sheets: &'a [&'a str],
}

/// Why no plan could be made.
#[derive(Debug, PartialEq, Eq)]
pub enum PlanError {
    /// The workbook has no sheet with that name.
    NoSuchSheet(String),
    /// The first row of the table has no cell with exactly that header.
    NoSuchHeader(String),
}

impl std::fmt::Display for PlanError {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::NoSuchSheet(name) => {
                write!(formatter, "the workbook has no sheet called {name:?}")
            }
            Self::NoSuchHeader(name) => write!(formatter, "the first row has no header {name:?}"),
        }
    }
}

impl std::error::Error for PlanError {}

/// The column of the first cell of the first row that holds exactly `header`: the composition of
/// a `find` over the first row of the sheet and the `select` of the columns of what it found.
fn header_column(workbook: &Workbook, sheet: &str, header: &str) -> Result<u32, PlanError> {
    let first_row = RowsRef {
        sheet: sheet.to_owned(),
        first: 0,
        count: 1,
    };
    let search = Search {
        text: header.to_owned(),
        matching: Matching::Whole,
        case_sensitive: true,
        by_row: false,
    };
    let column = Refs::select(Part::Columns, Refs::find(first_row, search))
        .resolve(workbook)
        .map_err(|_| PlanError::NoSuchSheet(sheet.to_owned()))?;
    match column.first() {
        Some(Reference::Columns(found)) => Ok(found.first),
        _ => Err(PlanError::NoSuchHeader(header.to_owned())),
    }
}

/// The first column that holds a value, and the last column and row that hold one.
fn used(workbook: &Workbook, sheet: &str) -> Result<Option<(u32, u32, u32)>, PlanError> {
    let view = workbook
        .sheet(sheet)
        .ok_or_else(|| PlanError::NoSuchSheet(sheet.to_owned()))?;
    let mut found: Option<(u32, u32, u32)> = None;
    for (pos, cell) in view.cells_by_column() {
        if matches!(cell.value, ValueRef::Empty) && cell.formula.is_none() {
            continue;
        }
        found = Some(match found {
            None => (pos.col, pos.col, pos.row),
            Some((first, last, rows)) => (first.min(pos.col), last.max(pos.col), rows.max(pos.row)),
        });
    }
    Ok(found)
}

/// The plan for `workbook`, with the coordinates of the workbook as it is now.
///
/// # Errors
///
/// [`PlanError`] when a sheet or a header the rules name is not there.
pub fn plan(workbook: &Workbook, rules: &Rules<'_>) -> Result<Vec<Operation>, PlanError> {
    let key = header_column(workbook, rules.table, rules.key_header)?;
    let filter = header_column(workbook, rules.table, rules.filter_header)?;
    let (_, last_column, last_row) = used(workbook, rules.table)?
        .ok_or_else(|| PlanError::NoSuchHeader(rules.key_header.to_owned()))?;
    let view = workbook
        .sheet(rules.table)
        .ok_or_else(|| PlanError::NoSuchSheet(rules.table.to_owned()))?;
    let mut operations = Vec::new();
    // The rows whose filter column is the number are hidden, in runs.
    let mut hidden = vec![false; usize::try_from(last_row).unwrap_or(0) + 1];
    for row in 1..=last_row {
        if let Some(cell) = view.get(CellPos { row, col: filter })
            && matches!(cell.value, ValueRef::Number(number) if number.to_bits() == rules.hidden_value.to_bits())
        {
            hidden[usize::try_from(row).unwrap_or(0)] = true;
        }
    }
    let mut runs: Vec<(u32, u32)> = Vec::new();
    let mut row = 1;
    while row <= last_row {
        if !hidden[usize::try_from(row).unwrap_or(0)] {
            row += 1;
            continue;
        }
        let start = row;
        while row <= last_row && hidden[usize::try_from(row).unwrap_or(0)] {
            row += 1;
        }
        runs.push((start, row - start));
    }
    if !runs.is_empty() {
        operations.push(Operation::hide_rows(rules.table, &runs));
    }
    operations.push(Operation::to_values(
        rules.table,
        CellPos { row: 0, col: key },
        CellPos {
            row: last_row,
            col: key,
        },
    ));
    let external = key + 1 + rules.columns_kept;
    if external <= last_column {
        operations.push(Operation::to_values(
            rules.table,
            CellPos {
                row: 0,
                col: external,
            },
            CellPos {
                row: last_row,
                col: last_column,
            },
        ));
    }
    if key > 1 {
        operations.push(Operation::delete_columns(rules.table, 1, key - 1));
    }
    for name in rules.other_sheets {
        if let Some((first, _, _)) = used(workbook, name)?
            && first > 1
        {
            operations.push(Operation::delete_columns(name, 1, first - 1));
        }
    }
    Ok(operations)
}
