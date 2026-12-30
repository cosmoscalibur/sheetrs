//! The production flow written as a composition of references: the columns are found by their
//! headers with `find` over the row that holds them and `select`, the columns that stay are
//! reached with `offset`, the extent of the data is `used_range`, and a run of columns is `span`.
//! The references are resolved on the workbook as it is read, so the operations that come back
//! name lines and cells and can be fused.

use sheetrs_core::{CellPos, Workbook};
use sheetrs_ops::{
    CellsRef, ColumnsRef, Matching, Operation, Part, Reference, Refs, RowsRef, Search, SheetRef,
    used_range,
};

/// What the flow looks for.
#[derive(Debug, Clone, Copy)]
pub struct Flow<'a> {
    /// The sheet with the table that is filtered.
    pub table: &'a str,
    /// The row of the table (from zero) that holds the headers; the headers are looked for in
    /// this row alone.
    pub header_row: u32,
    /// The header of the column that the columns before it are deleted up to.
    pub key_header: &'a str,
    /// The header of the column that decides which rows are hidden.
    pub filter_header: &'a str,
    /// The whole text that a search finds in a cell of the filter column, below the header row,
    /// whose row is hidden (see [`sheetrs_ops::find`] for the text of a cell).
    pub hidden_text: &'a str,
    /// How many columns after the key stay as they are, with their formulas.
    pub columns_kept: u32,
    /// The sheets that only lose their first columns.
    pub other_sheets: &'a [&'a str],
}

/// Why the flow could not be composed.
#[derive(Debug)]
pub enum FlowError {
    /// The header row has no cell with exactly that text, or has several.
    Header(String),
    /// A reference could not be resolved, for instance a sheet that is not there.
    Reference(sheetrs_ops::Error),
}

impl std::fmt::Display for FlowError {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Header(text) => write!(formatter, "{text}"),
            Self::Reference(error) => write!(formatter, "{error}"),
        }
    }
}

impl std::error::Error for FlowError {}

impl From<sheetrs_ops::Error> for FlowError {
    fn from(error: sheetrs_ops::Error) -> Self {
        Self::Reference(error)
    }
}

/// The operations of the flow for `workbook`.
///
/// Hide the rows whose filter column, below the header row, holds the text; convert the key column
/// and the columns after the kept ones to values; delete the columns from `B` to the one before the key (when the
/// key is after `B`); and delete, in each other sheet, the columns from `B` to the one before its
/// first column with data (when that is after `B`).
///
/// # Errors
///
/// [`FlowError`] when a sheet or a header is not there, or a header is in more than one place of
/// its row.
pub fn operations(workbook: &Workbook, flow: &Flow<'_>) -> Result<Vec<Operation>, FlowError> {
    let table = Reference::from(SheetRef {
        sheet: flow.table.to_owned(),
    });
    let header = Refs::from(RowsRef {
        sheet: flow.table.to_owned(),
        first: flow.header_row,
        count: 1,
    });
    let column_of = |text: &str| -> Result<Reference, FlowError> {
        let search = Search {
            text: text.to_owned(),
            matching: Matching::Whole,
            case_sensitive: true,
            by_row: false,
            syntax: sheetrs_ops::Syntax::Text,
            look_in: sheetrs_ops::SearchIn::Values,
            filtered_rows: false,
        };
        let mut found =
            Refs::take_part(Refs::find(header.clone(), search), Part::Columns).resolve(workbook)?;
        match found.len() {
            1 => Ok(found.remove(0)),
            0 => Err(FlowError::Header(format!("the header row has no {text:?}"))),
            _ => Err(FlowError::Header(format!(
                "the header row has {text:?} more than once"
            ))),
        }
    };
    let key = column_of(flow.key_header)?;
    let filter = column_of(flow.filter_header)?;
    let Reference::Columns(key_columns) = &key else {
        unreachable!("select of the columns gives columns")
    };
    let mut operations = Vec::new();

    let hidden = rows_to_hide(workbook, flow, &table, &filter)?;
    if !hidden.is_empty() {
        operations.push(Operation::Hide {
            target: Refs::of(hidden),
        });
    }

    operations.push(Operation::ToValues {
        target: key.clone().into(),
    });
    // From the first column after the ones that stay to the last column that holds data.
    let last_column = Refs::take_part(Refs::used(table.clone()), Part::LastColumn);
    if used_range(workbook, &table)?
        .is_some_and(|used| key_columns.first + 1 + flow.columns_kept <= used.last.col)
    {
        operations.push(Operation::ToValues {
            target: Refs::span(
                Refs::offset(key.clone(), 0, i64::from(1 + flow.columns_kept)),
                last_column,
            )
            .resolve(workbook)
            .map(Refs::of)?,
        });
    }
    if key_columns.first > 1 {
        operations.push(Operation::Delete {
            target: Refs::of(
                Refs::span(
                    ColumnsRef {
                        sheet: flow.table.to_owned(),
                        first: 1,
                        count: 1,
                    },
                    Refs::offset(key, 0, -1),
                )
                .resolve(workbook)?,
            ),
        });
    }
    for name in flow.other_sheets {
        let sheet = Reference::from(SheetRef {
            sheet: (*name).to_owned(),
        });
        let first_data =
            Refs::take_part(Refs::used(sheet.clone()), Part::FirstColumn).resolve(workbook)?;
        if let Some(Reference::Columns(first)) = first_data.first()
            && first.first > 1
        {
            operations.push(Operation::Delete {
                target: Refs::of(
                    Refs::span(
                        ColumnsRef {
                            sheet: (*name).to_owned(),
                            first: 1,
                            count: 1,
                        },
                        Refs::offset(first_data[0].clone(), 0, -1),
                    )
                    .resolve(workbook)?,
                ),
            });
        }
    }
    Ok(operations)
}

/// The rows whose cell of the filter column, below the header row, shows the text that hides them:
/// a search for that whole text in the cells of the column from the row after the headers to the
/// last row with data.
fn rows_to_hide(
    workbook: &Workbook,
    flow: &Flow<'_>,
    table: &Reference,
    filter: &Reference,
) -> Result<Vec<Reference>, FlowError> {
    let Reference::Columns(filter_columns) = filter else {
        unreachable!("select of the columns gives columns")
    };
    let Some(used) = used_range(workbook, table)?.filter(|used| flow.header_row < used.last.row)
    else {
        return Ok(Vec::new());
    };
    let cells = CellsRef {
        sheet: flow.table.to_owned(),
        first: CellPos {
            row: flow.header_row + 1,
            col: filter_columns.first,
        },
        last: CellPos {
            row: used.last.row,
            col: filter_columns.first,
        },
    };
    let search = Search {
        text: flow.hidden_text.to_owned(),
        matching: Matching::Whole,
        case_sensitive: false,
        by_row: false,
        syntax: sheetrs_ops::Syntax::Text,
        look_in: sheetrs_ops::SearchIn::Values,
        filtered_rows: false,
    };
    Ok(Refs::take_part(Refs::find(cells, search), Part::Rows).resolve(workbook)?)
}
