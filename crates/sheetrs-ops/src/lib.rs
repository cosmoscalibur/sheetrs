//! Operations that change the cells of a workbook, as `LibreOffice` changes them: the cells that
//! follow a deleted or inserted row or column move and the formulas that read them follow,
//! formulas become values, cells are emptied, copied, cut and pasted, and texts are searched.

mod arrays;
mod axis;
mod clear;
mod clipboard;
mod columns;
mod execute;
mod find;
mod frame;
mod lines;
mod names;
mod plan;
mod planner;
mod reference;
mod replace;
mod rewrite;
mod rows;
mod selection;
mod sheets;
mod texts;
mod values;

use sheetrs_core::{CellPos, LimitError, Workbook};

pub use clipboard::{Clipboard, PasteOperation, PasteShift, PasteWhat};
pub use execute::{Stats, execute, execute_in, execute_in_order_in, execute_with};
pub use find::{Matching, Needle, Search, find};
pub use plan::{PlanError, Rules, plan};
pub use planner::{Plan, optimize};
pub use reference::{CellsRef, ColumnsRef, NameRef, Reference, RowsRef, SheetRef};
pub use replace::{SearchIn, find_replace};
pub use selection::Selection;

/// What an operation changes.
#[derive(Debug, Clone, PartialEq)]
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
    /// Deletes several runs of rows of the sheet called `sheet` at once, each as its first row
    /// (from zero) and how many follow, in the rows as they are before the operation, in order
    /// and apart from each other. It leaves what deleting the runs one by one from the last to
    /// the first leaves, with the formulas written again once.
    DeleteRowRuns {
        /// The name of the sheet.
        sheet: String,
        /// The runs of rows deleted.
        runs: Vec<(u32, u32)>,
    },
    /// Deletes several runs of columns of the sheet called `sheet` at once, as
    /// [`Operation::DeleteRowRuns`] does with rows.
    DeleteColumnRuns {
        /// The name of the sheet.
        sheet: String,
        /// The runs of columns deleted.
        runs: Vec<(u32, u32)>,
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
    /// Hides columns of the sheet called `sheet`, each run as its first column (from zero) and how
    /// many follow; the columns stay.
    HideColumns {
        /// The name of the sheet.
        sheet: String,
        /// The runs of columns hidden.
        runs: Vec<(u32, u32)>,
    },
    /// Adds references to the selection; nothing in the workbook changes.
    Select {
        /// The references added.
        references: Vec<Reference>,
    },
    /// Looks for a text and adds the cells found to the selection; nothing in the workbook
    /// changes.
    Find {
        /// Where to look when there is no `scope`.
        target: Reference,
        /// The text and how to match it.
        search: Search,
        /// The selections to look in, in the order they are visited.
        scope: Option<Vec<Reference>>,
    },
    /// Replaces a text in the cells of `target`, or of `scope`, as [`find_replace`] does.
    FindReplace {
        /// Where to look when there is no `scope`.
        target: Reference,
        /// The text and how to match it.
        search: Search,
        /// What takes the place of the text.
        replacement: String,
        /// The selections to look in, in the order they are visited.
        scope: Option<Vec<Reference>>,
        /// What is looked at in a formula.
        mode: SearchIn,
    },
    /// Empties what [`Operation::Clear`] empties in every reference of the selection.
    ClearSelected,
    /// Replaces the formulas of every reference of the selection by the values they cache.
    ToValuesSelected,
    /// Empties the numbers, dates, texts and formulas of the cells that `target` covers, and
    /// keeps the formats; nothing moves.
    Clear {
        /// What is emptied.
        target: Reference,
    },
    /// Defines a name for an expression, in the grammar of the workbook.
    AddName {
        /// The name defined.
        target: NameRef,
        /// What the name stands for, without a leading `=`.
        expression: String,
    },
    /// Removes a defined name, not the cells it points at.
    DeleteName {
        /// The name removed.
        target: NameRef,
    },
    /// Gives a defined name another name; what it stands for does not change.
    RenameName {
        /// The name that is renamed.
        target: NameRef,
        /// The name it gets.
        new_name: String,
    },
    /// Shows rows of the sheet called `sheet` that [`Operation::HideRows`] hid, each run as its
    /// first row (from zero) and how many follow.
    ShowRows {
        /// The name of the sheet.
        sheet: String,
        /// The runs of rows shown.
        runs: Vec<(u32, u32)>,
    },
    /// Shows columns of the sheet called `sheet` that [`Operation::HideColumns`] hid, each run as
    /// its first column (from zero) and how many follow.
    ShowColumns {
        /// The name of the sheet.
        sheet: String,
        /// The runs of columns shown.
        runs: Vec<(u32, u32)>,
    },
    /// Adds an empty sheet at `position` (from zero), or last when it is beyond the last.
    AddSheet {
        /// The name of the new sheet.
        name: String,
        /// Where the sheet goes.
        position: usize,
    },
    /// Adds a copy of the sheet called `sheet` at `position` (from zero), or last when it is
    /// beyond the last. The copy is called `name`, or, without one, as the sheet with `_` and the
    /// first number from 2 that makes the name new.
    DuplicateSheet {
        /// The name of the sheet that is copied.
        sheet: String,
        /// The name of the copy.
        name: Option<String>,
        /// Where the copy goes.
        position: usize,
    },
    /// Moves a sheet so that it ends at `position` (from zero), or last when it is beyond the
    /// last.
    MoveSheet {
        /// The name of the sheet.
        sheet: String,
        /// Where the sheet ends.
        position: usize,
    },
    /// Gives the sheet called `sheet` another name, and the references to it, in formulas and
    /// names, the new one.
    RenameSheet {
        /// The name of the sheet.
        sheet: String,
        /// The name it gets.
        name: String,
    },
    /// Deletes the sheet called `sheet`, found without regard to case, with the names scoped to
    /// it. What the formulas and the names read of it is `#REF!`, except that a run of sheets
    /// that has it at one end loses it. The workbook keeps at least one sheet.
    DeleteSheet {
        /// The name of the sheet.
        sheet: String,
    },
    /// Hides the sheet called `sheet`; the only sheet that is shown stays shown.
    HideSheet {
        /// The name of the sheet.
        sheet: String,
    },
    /// Shows the sheet called `sheet`, hidden or very hidden.
    ShowSheet {
        /// The name of the sheet.
        sheet: String,
    },
    /// Calculates the formulas that are stale, the volatile ones and those that read them, as
    /// opening a workbook does; `now` is the moment that `TODAY` and `NOW` give.
    Calculate {
        /// The moment of the calculation.
        now: sheetrs_calc::Clock,
    },
    /// Calculates every formula, as a forced calculation does.
    CalculateAll {
        /// The moment of the calculation.
        now: sheetrs_calc::Clock,
    },
    /// Puts a snapshot of the cells that `target` covers on the clipboard, with their values,
    /// formulas, styles, formatted texts and array formulas; nothing in the workbook changes.
    Copy {
        /// What is copied.
        target: Reference,
    },
    /// Puts a snapshot of the cells that `target` covers on the clipboard and empties them; the
    /// formulas that read them follow them when they are pasted in the same workbook.
    Cut {
        /// What is cut.
        target: Reference,
    },
    /// Writes what the clipboard holds with its first cell at the first cell of `target`, in any
    /// sheet and in any workbook; what is there is replaced. Nothing is written when the
    /// clipboard is empty.
    Paste {
        /// Where the first cell of what is pasted goes: the first cell of this reference.
        target: Reference,
    },
    /// Writes what the clipboard holds as [`Operation::Paste`] does, but only what `what` takes:
    /// the cells that it does not take keep what they hold. With `skip_empty` the empty cells of
    /// the clipboard leave alone the cells they cover. An `operation`, a `transpose` and a `shift`
    /// need a clipboard filled by a [`Operation::Copy`] in the same workbook; they are
    /// [`Error::UnsupportedPaste`] over a cut or a copy of another workbook.
    PasteSpecial {
        /// Where the first cell of what is pasted goes: the first cell of this reference.
        target: Reference,
        /// What is written.
        what: PasteWhat,
        /// Whether the empty cells of the clipboard are skipped. An operation ignores it.
        skip_empty: bool,
        /// How what is pasted combines with what the cell holds, when it does; with an operation
        /// `what` has to take strings, numbers and formulas.
        operation: Option<PasteOperation>,
        /// Whether rows and columns of what is pasted are exchanged.
        transpose: bool,
        /// Where the cells that the paste covers go, when they are pushed away instead of being
        /// replaced; the formulas of the workbook must not read the cells that move.
        shift: Option<PasteShift>,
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
    /// Replaces the formulas of several rectangles of the sheet called `sheet`, each from its
    /// first cell to its last, by the values they cache, all as they are before the operation:
    /// a formula of one rectangle that reads another is converted with the value it cached. A
    /// plan that converts several rectangles of a sheet one after the other leaves the same
    /// workbook as this operation does when no formula of a rectangle depends on the ones
    /// before it, and runs one calculation less.
    ToValuesRanges {
        /// The name of the sheet.
        sheet: String,
        /// The first and the last cell of each rectangle.
        ranges: Vec<(CellPos, CellPos)>,
    },
}

/// Why a name is not one that `LibreOffice` accepts for a defined name.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NameFault {
    /// It is empty.
    Empty,
    /// It starts with a digit.
    StartsWithDigit,
    /// It has a character other than letters, digits, `_` and `?`.
    Character(char),
    /// It reads as a cell reference, in A1 or R1C1.
    ReadsAsReference,
}

impl std::fmt::Display for NameFault {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Empty => formatter.write_str("it is empty"),
            Self::StartsWithDigit => formatter.write_str("it starts with a digit"),
            Self::Character(found) => write!(formatter, "it has the character {found:?}"),
            Self::ReadsAsReference => formatter.write_str("it reads as a cell reference"),
        }
    }
}

/// Why a name is not one that `LibreOffice` accepts for a sheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SheetNameFault {
    /// It is empty.
    Empty,
    /// It starts or ends with an apostrophe.
    EdgeApostrophe,
    /// It has one of `/ [ ] : ? * \`.
    Character(char),
}

impl std::fmt::Display for SheetNameFault {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Empty => formatter.write_str("it is empty"),
            Self::EdgeApostrophe => formatter.write_str("it starts or ends with an apostrophe"),
            Self::Character(found) => write!(formatter, "it has the character {found:?}"),
        }
    }
}

/// Why an operation could not be applied.
#[derive(Debug)]
pub enum Error {
    /// The workbook has no sheet with that name.
    NoSuchSheet(String),
    /// The name is not one that `LibreOffice` accepts for a defined name.
    InvalidName {
        /// The name.
        name: String,
        /// What is wrong with it.
        fault: NameFault,
    },
    /// The name is not one that `LibreOffice` accepts for a sheet.
    InvalidSheetName {
        /// The name.
        name: String,
        /// What is wrong with it.
        fault: SheetNameFault,
    },
    /// The workbook already has a sheet called that, without regard to case.
    SheetExists(String),
    /// The sheet is the only one of the workbook, which cannot be left without sheets.
    LastSheet,
    /// The scope of the name already has one called that, without regard to case.
    NameExists(String),
    /// The scope of the workbook has no name called that.
    NoSuchName(String),
    /// A deletion or an insertion cuts an array formula, which the operation does not change.
    ArrayFormula,
    /// A span of rows or columns that does not fit the coordinates of a sheet: it ends beyond the
    /// last row or column, or its end overflows.
    SpanBeyondSheet,
    /// An insertion of no rows or no columns.
    EmptyInsertion,
    /// An insertion that pushes a cell with a value out of the sheet.
    InsertionPushesCellsOut,
    /// A paste that does not fit the sheet from where it starts, or one whose formulas read cells
    /// that fall out of it.
    PasteOutOfRange,
    /// A shared formula whose text cannot be read, so it cannot be written out.
    SharedFormula,
    /// A formula the operation replaces by its value has no calculated result.
    NotCalculated,
    /// The selection names places that an operation after `Select` or `Find` changed (lines
    /// inserted or deleted, cells cut and pasted, a sheet renamed or deleted), so it no longer
    /// says what was selected; it is not adjusted, and it cannot be added to or acted on.
    StaleSelection,
    /// A special paste that is not modelled: one over or of an array formula, an operation that
    /// does not take strings, numbers and formulas, a cell with a boolean or an error under an
    /// operation, a number that cannot be written the same in every dialect, a transposed
    /// formula that reads a range with an absolute coordinate, a sheet or whole lines, a shift in
    /// a workbook with defined names or with a formula in the cells that move or reading them,
    /// and an operation, a transposition or a shift over a cut or a copy of another workbook.
    UnsupportedPaste,
    /// The operation does not read a defined name; the clipboard operations do not.
    UnsupportedReference,
    /// The defined name does not stand for exactly one reference to cells that are in the
    /// workbook: it is a formula, a constant, several areas, another name or a reference that is
    /// not there.
    NotARange(String),
    /// A formula that is pasted into another workbook reads a sheet or a defined name that the
    /// pasted cells do not carry with them.
    ExternalReference,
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
            Self::InvalidName { name, fault } => {
                write!(formatter, "{name:?} is not a valid name: {fault}")
            }
            Self::InvalidSheetName { name, fault } => {
                write!(formatter, "{name:?} is not a valid sheet name: {fault}")
            }
            Self::SheetExists(name) => {
                write!(formatter, "there is already a sheet called {name:?}")
            }
            Self::LastSheet => {
                formatter.write_str("the only sheet of the workbook cannot be deleted")
            }
            Self::NameExists(name) => write!(formatter, "there is already a name called {name:?}"),
            Self::NoSuchName(name) => write!(formatter, "there is no name called {name:?}"),
            Self::ArrayFormula => formatter.write_str("the change cuts an array formula"),
            Self::SpanBeyondSheet => formatter.write_str("the span of lines is beyond the sheet"),
            Self::EmptyInsertion => formatter.write_str("the insertion has no lines"),
            Self::InsertionPushesCellsOut => {
                formatter.write_str("the insertion pushes a cell out of the sheet")
            }
            Self::PasteOutOfRange => formatter.write_str("the paste does not fit the sheet"),
            Self::SharedFormula => formatter.write_str("a shared formula cannot be read"),
            Self::NotCalculated => formatter.write_str("a formula has no calculated result"),
            Self::StaleSelection => {
                formatter.write_str("the selection names places that a later operation changed")
            }
            Self::UnsupportedPaste => {
                formatter.write_str("the special paste is not modelled for these cells")
            }
            Self::UnsupportedReference => {
                formatter.write_str("the operation does not read a defined name")
            }
            Self::NotARange(name) => {
                write!(formatter, "the name {name:?} does not stand for one range")
            }
            Self::ExternalReference => formatter.write_str(
                "a pasted formula reads a sheet or a name that the other workbook does not carry",
            ),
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

/// Applies `operation` to `workbook`. `Copy`, `Cut` and `Paste` use [`Clipboard::global`], which
/// lives as long as the process and is shared with every other caller; concurrent callers use
/// [`apply_in`] with [`Clipboard::new`].
///
/// # Errors
///
/// [`Error`] when a sheet or a name is not there, when the only sheet is to be deleted, when a
/// deletion, an insertion or an emptying cuts an array formula, when an insertion does not fit the
/// sheet, when a formula to replace by its value is not calculated, when a name or a sheet name is not valid or already exists, when a
/// defined name that stands for the cells of an operation does not point at one range, or when a
/// clipboard operation is given a defined name.
pub fn apply(workbook: &mut Workbook, operation: &Operation) -> Result<(), Error> {
    apply_in(
        workbook,
        operation,
        &mut Selection::new(),
        &Clipboard::global(),
    )
}

/// Applies `operation` to `workbook`, with `selection` as the selection that `Select` and `Find`
/// add to and that the operations on a selection act on, and `clipboard` as the one that `Copy`
/// and `Cut` fill and `Paste` writes out. [`apply`] and [`execute`] use [`Clipboard::global`].
///
/// # Errors
///
/// The same as [`apply`].
pub fn apply_in(
    workbook: &mut Workbook,
    operation: &Operation,
    selection: &mut Selection,
    clipboard: &Clipboard,
) -> Result<(), Error> {
    match operation {
        Operation::Select { references } => selection.select(workbook, references),
        Operation::Find {
            target,
            search,
            scope,
        } => selection.find(workbook, target, search, scope.as_deref()),
        Operation::ClearSelected | Operation::ToValuesSelected => {
            // The action consumes the selection: the next use finds it stale.
            let done = if matches!(operation, Operation::ClearSelected) {
                selection.clear(workbook)
            } else {
                selection.to_values(workbook)
            };
            selection.invalidate();
            done
        }
        _ => {
            selection.invalidate();
            apply_other(workbook, operation, clipboard)
        }
    }
}

/// Applies the operations that are not on the selection.
fn apply_other(
    workbook: &mut Workbook,
    operation: &Operation,
    clipboard: &Clipboard,
) -> Result<(), Error> {
    match operation {
        Operation::Select { .. }
        | Operation::Find { .. }
        | Operation::ClearSelected
        | Operation::ToValuesSelected => Ok(()),
        Operation::DeleteRows {
            sheet,
            first,
            count,
        } => delete_runs(workbook, sheet, lines::Axis::Rows, &[(*first, *count)]),
        Operation::DeleteColumns {
            sheet,
            first,
            count,
        } => delete_runs(workbook, sheet, lines::Axis::Columns, &[(*first, *count)]),
        Operation::DeleteRowRuns { sheet, runs } => {
            delete_runs(workbook, sheet, lines::Axis::Rows, runs)
        }
        Operation::DeleteColumnRuns { sheet, runs } => {
            delete_runs(workbook, sheet, lines::Axis::Columns, runs)
        }
        Operation::FindReplace {
            target,
            search,
            replacement,
            scope,
            mode,
        } => find_replace(
            workbook,
            target,
            search,
            replacement,
            scope.as_deref(),
            *mode,
        )
        .map(|_| ()),
        Operation::AddRows { .. } | Operation::AddColumns { .. } => insert_op(workbook, operation),
        Operation::Clear { target } => clear::clear(workbook, target),
        Operation::Copy { .. }
        | Operation::Cut { .. }
        | Operation::Paste { .. }
        | Operation::PasteSpecial { .. } => apply_clipboard(workbook, operation, clipboard),
        Operation::AddName { .. }
        | Operation::DeleteName { .. }
        | Operation::RenameName { .. }
        | Operation::AddSheet { .. }
        | Operation::DuplicateSheet { .. }
        | Operation::MoveSheet { .. }
        | Operation::RenameSheet { .. }
        | Operation::DeleteSheet { .. }
        | Operation::HideSheet { .. }
        | Operation::ShowSheet { .. } => apply_book(workbook, operation, clipboard),
        Operation::HideRows { sheet, runs } => rows::hide_rows(workbook, sheet, runs),
        Operation::HideColumns { sheet, runs } => columns::hide_columns(workbook, sheet, runs),
        Operation::ShowColumns { sheet, runs } => columns::show_columns(workbook, sheet, runs),
        Operation::ShowRows { sheet, runs } => rows::show_rows(workbook, sheet, runs),
        Operation::Calculate { now } => calculate(workbook, *now, false),
        Operation::CalculateAll { now } => calculate(workbook, *now, true),
        Operation::ToValues { sheet, first, last } => {
            values::to_values(workbook, sheet, *first, *last)
        }
        Operation::ToValuesRanges { sheet, ranges } => {
            values::to_values_ranges(workbook, sheet, ranges)
        }
    }
}

/// Applies the operations on the clipboard.
fn apply_clipboard(
    workbook: &mut Workbook,
    operation: &Operation,
    clipboard: &Clipboard,
) -> Result<(), Error> {
    match operation {
        Operation::Copy { target } => clipboard::copy(workbook, clipboard, target),
        Operation::Cut { target } => clipboard::cut(workbook, clipboard, target),
        Operation::Paste { target } => clipboard::paste(workbook, clipboard, target),
        Operation::PasteSpecial {
            target,
            what,
            skip_empty,
            operation,
            transpose,
            shift,
        } => clipboard::paste_with(
            workbook,
            clipboard,
            target,
            Some(clipboard::Special {
                what: *what,
                skip_empty: *skip_empty,
                operation: *operation,
                transpose: *transpose,
                shift: *shift,
            }),
        ),
        _ => Ok(()),
    }
}

/// Applies the operations on defined names and on sheets.
fn apply_book(
    workbook: &mut Workbook,
    operation: &Operation,
    clipboard: &Clipboard,
) -> Result<(), Error> {
    match operation {
        Operation::AddName { target, expression } => names::add_name(workbook, target, expression),
        Operation::DeleteName { target } => names::delete_name(workbook, target),
        Operation::RenameName { target, new_name } => {
            names::rename_name(workbook, target, new_name)
        }
        Operation::AddSheet { name, position } => sheets::add_sheet(workbook, name, *position),
        Operation::DuplicateSheet {
            sheet,
            name,
            position,
        } => sheets::duplicate_sheet(workbook, sheet, name.as_deref(), *position),
        Operation::MoveSheet { sheet, position } => sheets::move_sheet(workbook, sheet, *position),
        Operation::RenameSheet { sheet, name } => {
            sheets::rename_sheet(workbook, clipboard, sheet, name)
        }
        Operation::DeleteSheet { sheet } => sheets::delete_sheet(workbook, clipboard, sheet),
        Operation::HideSheet { sheet } => sheets::hide_sheet(workbook, sheet),
        Operation::ShowSheet { sheet } => sheets::show_sheet(workbook, sheet),
        _ => Ok(()),
    }
}

/// Applies an insertion of rows or columns.
fn insert_op(workbook: &mut Workbook, operation: &Operation) -> Result<(), Error> {
    match operation {
        Operation::AddRows {
            sheet,
            first,
            count,
        } => lines::insert_lines(workbook, sheet, lines::Axis::Rows, *first, *count),
        Operation::AddColumns {
            sheet,
            first,
            count,
        } => lines::insert_lines(workbook, sheet, lines::Axis::Columns, *first, *count),
        _ => Ok(()),
    }
}

/// Deletes the runs of rows or columns.
fn delete_runs(
    workbook: &mut Workbook,
    sheet: &str,
    axis: lines::Axis,
    runs: &[(u32, u32)],
) -> Result<(), Error> {
    lines::delete_runs(workbook, sheet, axis, runs)?;
    Ok(())
}

/// Calculates the stale formulas of `workbook`, or all of them when `all` is set.
fn calculate(workbook: &mut Workbook, now: sheetrs_calc::Clock, all: bool) -> Result<(), Error> {
    sheetrs_calc::recalculate(workbook, sheetrs_calc::Options { now, all })?;
    Ok(())
}
