//! Operations that change the cells of a workbook, as `LibreOffice` changes them: the cells that
//! follow a deleted or inserted row or column move and the formulas that read them follow,
//! formulas become values, cells are emptied and texts are searched.

mod arrays;
mod clear;
mod delete;
mod execute;
mod find;
mod frame;
mod names;
mod plan;
mod reference;
mod rows;
mod texts;
mod values;

use sheetrs_core::{CellPos, LimitError, Workbook};

pub use execute::execute;
pub use find::{Matching, Needle, Search, find};
pub use plan::{PlanError, Rules, plan};
pub use reference::{CellsRef, ColumnsRef, NameRef, Reference, RowsRef, SheetRef};

/// What an operation changes.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Operation {
    /// Deletes `count` rows from `first` (from zero) in the sheet called `sheet`.
    DeleteRows {
        /// The name of the sheet.
        sheet: String,
        /// The first row deleted.
        first: u32,
        /// How many rows.
        count: u32,
    },
    /// Deletes `count` columns from `first` (from zero) in the sheet called `sheet`.
    DeleteColumns {
        /// The name of the sheet.
        sheet: String,
        /// The first column deleted.
        first: u32,
        /// How many columns.
        count: u32,
    },
    /// Inserts `count` empty rows before the row `first` (from zero) in the sheet called `sheet`.
    AddRows {
        /// The name of the sheet.
        sheet: String,
        /// The row that the new ones come before.
        first: u32,
        /// How many rows.
        count: u32,
    },
    /// Inserts `count` empty columns before the column `first` (from zero) in the sheet called
    /// `sheet`.
    AddColumns {
        /// The name of the sheet.
        sheet: String,
        /// The column that the new ones come before.
        first: u32,
        /// How many columns.
        count: u32,
    },
    /// Hides rows of the sheet called `sheet`, each run as its first row (from zero) and how many
    /// follow; the rows stay.
    HideRows {
        /// The name of the sheet.
        sheet: String,
        /// The runs of rows hidden.
        runs: Vec<(u32, u32)>,
    },
    /// Empties the numbers, dates, texts and formulas of the cells that `target` covers, and
    /// keeps the formats; nothing moves.
    Clear {
        /// What is emptied.
        target: Reference,
    },
    /// Removes a defined name, not the cells it points at.
    DeleteName {
        /// The name removed.
        target: NameRef,
    },
    /// Replaces the formulas of the rectangle from `first` to `last` by the values they cache.
    ToValues {
        /// The name of the sheet.
        sheet: String,
        /// The first cell of the rectangle.
        first: CellPos,
        /// The last cell of the rectangle.
        last: CellPos,
    },
}

/// Why an operation could not be applied.
#[derive(Debug)]
pub enum Error {
    /// The workbook has no sheet with that name.
    NoSuchSheet(String),
    /// The scope of the workbook has no name called that.
    NoSuchName(String),
    /// A deletion or an insertion cuts an array formula, which the operation does not change.
    ArrayFormula,
    /// A span of lines that does not fit the coordinates of a sheet, or an insertion of no lines
    /// or one that pushes a cell out of the sheet.
    OutOfRange,
    /// A shared formula whose text cannot be read, so it cannot be written out.
    SharedFormula,
    /// A formula the operation replaces by its value has no calculated result.
    NotCalculated,
    /// The operation does not read a defined name.
    UnsupportedReference,
    /// The result does not fit the tables of the workbook.
    Limit(LimitError),
    /// The formulas could not be calculated.
    Calculation(sheetrs_calc::Error),
    /// The operation at that place of the plan failed.
    Operation(usize, Box<Error>),
}

impl std::fmt::Display for Error {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::NoSuchSheet(name) => {
                write!(formatter, "the workbook has no sheet called {name:?}")
            }
            Self::NoSuchName(name) => write!(formatter, "there is no name called {name:?}"),
            Self::ArrayFormula => formatter.write_str("the change cuts an array formula"),
            Self::OutOfRange => formatter.write_str("the span of lines is out of range"),
            Self::SharedFormula => formatter.write_str("a shared formula cannot be read"),
            Self::NotCalculated => formatter.write_str("a formula has no calculated result"),
            Self::UnsupportedReference => {
                formatter.write_str("the operation does not read a defined name")
            }
            Self::Limit(error) => {
                write!(formatter, "the result does not fit the workbook: {error}")
            }
            Self::Calculation(error) => {
                write!(formatter, "the formulas were not calculated: {error}")
            }
            Self::Operation(index, cause) => write!(formatter, "operation {index}: {cause}"),
        }
    }
}

impl std::error::Error for Error {}

impl From<sheetrs_calc::Error> for Error {
    fn from(error: sheetrs_calc::Error) -> Self {
        Self::Calculation(error)
    }
}

impl From<LimitError> for Error {
    fn from(error: LimitError) -> Self {
        Self::Limit(error)
    }
}

/// Applies `operation` to `workbook`.
///
/// # Errors
///
/// [`Error`] when the sheet is not there, when a deletion or an insertion cuts an array formula
/// or does not fit the sheet, or when a formula to replace by its value is not calculated.
pub fn apply(workbook: &mut Workbook, operation: &Operation) -> Result<(), Error> {
    match operation {
        Operation::DeleteRows {
            sheet,
            first,
            count,
        } => delete::delete_span(workbook, sheet, delete::Axis::Rows, *first, *count),
        Operation::DeleteColumns {
            sheet,
            first,
            count,
        } => delete::delete_span(workbook, sheet, delete::Axis::Columns, *first, *count),
        Operation::AddRows {
            sheet,
            first,
            count,
        } => delete::insert_lines(workbook, sheet, delete::Axis::Rows, *first, *count),
        Operation::AddColumns {
            sheet,
            first,
            count,
        } => delete::insert_lines(workbook, sheet, delete::Axis::Columns, *first, *count),
        Operation::Clear { target } => clear::clear(workbook, target),
        Operation::DeleteName { target } => names::delete_name(workbook, target),
        Operation::HideRows { sheet, runs } => rows::hide_rows(workbook, sheet, runs),
        Operation::ToValues { sheet, first, last } => {
            values::to_values(workbook, sheet, *first, *last)
        }
    }
}
