//! Operations that change the cells of a workbook, as `LibreOffice` changes them: the cells that
//! follow a deleted or inserted row or column move and the formulas that read them follow,
//! formulas become values, cells are emptied, copied, cut and pasted, and texts are searched.

mod areas;
mod arrays;
mod axis;
mod clear;
mod clipboard;
mod columns;
mod drawings;
mod execute;
mod find;
mod frame;
mod frame_cells;
mod full_fold;
mod headers;
mod line_sizes;
mod lines;
mod matcher;
mod names;
mod notes;
mod pipeline;
mod planner;
mod reference;
mod replace;
mod rewrite;
mod rows;
mod rules;
mod sheets;
mod tables;
mod targets;
mod texts;
mod typed_style;
mod values;

use sheetrs_core::{CellPos, LimitError, Workbook};

pub use clipboard::{Clipboard, PasteOperation, PasteShift, PasteWhat};
pub use execute::{Stats, execute, execute_in, execute_in_order_in, execute_with};
pub use find::{Matching, Search, SearchIn, Syntax, find};
#[doc(hidden)]
pub use notes::{attribute as xml_attribute, spans as xml_elements};
pub use pipeline::{Book, Selection, Selector, parse_address};
pub use planner::{Plan, optimize};
pub use reference::{
    CellsRef, ColumnsRef, NameRef, Part, Reference, Refs, RowsRef, SheetRef, offset, select, span,
    used_range,
};
pub use replace::find_replace;

/// What an operation changes.
#[derive(Debug, Clone, PartialEq)]
pub enum Operation {
    /// Deletes what `target` gives: the rows of a rows reference, the columns of a columns
    /// reference, the sheet of a sheet reference and the defined name of a name reference (not
    /// the cells it points at). The cells that follow deleted lines move and the formulas that
    /// read them follow. The references are those of the workbook before the operation, so
    /// several references of one sheet delete as one: the runs of lines that they name, joined,
    /// with the formulas written again once. Cells are [`Error::UnsupportedReference`].
    Delete {
        /// What is deleted.
        target: Refs,
    },
    /// Inserts empty lines before what `target` gives: as many rows as a rows reference
    /// covers before its first row, and as many columns as a columns reference covers before its
    /// first column. Any other reference is [`Error::UnsupportedReference`].
    Insert {
        /// Where the lines go, and how many.
        target: Refs,
    },
    /// Hides what `target` gives: the rows of a rows reference, the columns of a columns
    /// reference and the sheet of a sheet reference; the lines and the sheet stay. The only sheet
    /// that is shown stays shown. Cells and a defined name are [`Error::UnsupportedReference`].
    Hide {
        /// What is hidden.
        target: Refs,
    },
    /// Shows what [`Operation::Hide`] hid: the rows, the columns or the sheet that `target`
    /// gives, hidden or very hidden.
    Show {
        /// What is shown.
        target: Refs,
    },
    /// Replaces a text in the cells that `within` gives, as [`find_replace`] does.
    FindReplace {
        /// Where to look, in the order the references come.
        within: Refs,
        /// The text and how to match it.
        search: Search,
        /// What takes the place of the text.
        replacement: String,
    },
    /// Empties the numbers, dates, texts and formulas of the cells that the references of
    /// `target` cover, and keeps the formats; nothing moves. Everything is checked before
    /// anything changes. Does nothing when a reference cuts an array formula.
    Clear {
        /// What is emptied.
        target: Refs,
        /// Whether the notes of the cells go too, as the flag `ANNOTATION` of `clearContents`
        /// says.
        notes: bool,
    },
    /// Defines a name for an expression, in the grammar of the workbook.
    AddName {
        /// The name defined.
        target: NameRef,
        /// What the name stands for, without a leading `=`.
        expression: String,
    },
    /// Gives a defined name another name, whatever it is, taking the place of the name of its
    /// scope that has it; what it stands for does not change.
    RenameName {
        /// The name that is renamed.
        target: NameRef,
        /// The name it gets.
        new_name: String,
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
    /// first number from 2 that makes the name new. A `name` that is not valid or is taken is an
    /// error that leaves the copy under the name it gets without one.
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
    /// names, the new one. Does nothing when the name is not valid or another sheet has it.
    RenameSheet {
        /// The name of the sheet.
        sheet: String,
        /// The name it gets.
        name: String,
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
    ///
    /// Several references are the cells they cover together, as a selection of several areas is in
    /// `LibreOffice`: cells covered twice count once, and the references that touch are one area.
    /// Areas that cover the same rows go side by side, and areas that cover the same columns one
    /// under the other, as one block, each in the order of the sheet; the formulas and the array
    /// formulas of such a block are the values they calculated. Other areas are
    /// [`Error::ClipboardAreas`], as are areas of more than one sheet. In a single area, an array
    /// formula whose first cell is in it is taken whole and the cells of one that it cuts are left
    /// out, and whole columns or whole rows take their widths or heights with them.
    Copy {
        /// What is copied.
        target: Refs,
    },
    /// Puts a snapshot of the cells that `target` covers on the clipboard and empties them; the
    /// formulas that read them follow them when they are pasted in the same workbook. The
    /// references have to cover one area, or [`Error::ClipboardAreas`]; a cut that covers only a part
    /// of an array formula does nothing.
    Cut {
        /// What is cut.
        target: Refs,
    },
    /// Writes what the clipboard holds with its first cell at the first cell of `target`, in any
    /// sheet and in any workbook; what is there is replaced. Nothing is written when the
    /// clipboard is empty, or when the cells to write cut an array formula, those that a shift
    /// moves included.
    Paste {
        /// Where the first cell of what is pasted goes: the first cell of this reference, which
        /// has to be exactly one, or [`Error::NotOneReference`].
        target: Refs,
    },
    /// Writes what the clipboard holds as [`Operation::Paste`] does, but only what `what` takes:
    /// the cells that it does not take keep what they hold. With `skip_empty` the empty cells of
    /// the clipboard leave alone the cells they cover. An `operation`, a `transpose` and a `shift`
    /// need a clipboard filled by a [`Operation::Copy`] in the same workbook; they are
    /// [`Error::UnsupportedPaste`] over a cut or a copy of another workbook.
    PasteSpecial {
        /// Where the first cell of what is pasted goes: the first cell of this reference, which
        /// has to be exactly one, or [`Error::NotOneReference`].
        target: Refs,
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
    /// Replaces the formulas of the cells that the references of `target` cover by the values
    /// they cache, all as they are before the operation: a formula of one reference that reads
    /// another is converted with the value it cached. A plan that converts several references
    /// of a sheet one after the other leaves the same workbook as this operation does when no
    /// formula of one depends on the ones before it, and runs one calculation less. Does nothing
    /// when a reference cuts an array formula.
    ToValues {
        /// What is converted.
        target: Refs,
    },
}

/// The expression that gives the rows `runs` of `sheet`, each as its first row and how many follow.
pub(crate) fn row_runs(sheet: &str, runs: &[(u32, u32)]) -> Refs {
    Refs::of(
        runs.iter()
            .map(|(first, count)| {
                RowsRef {
                    sheet: sheet.to_owned(),
                    first: *first,
                    count: *count,
                }
                .into()
            })
            .collect(),
    )
}

/// The expression that gives the columns `runs` of `sheet`.
pub(crate) fn column_runs(sheet: &str, runs: &[(u32, u32)]) -> Refs {
    Refs::of(
        runs.iter()
            .map(|(first, count)| {
                ColumnsRef {
                    sheet: sheet.to_owned(),
                    first: *first,
                    count: *count,
                }
                .into()
            })
            .collect(),
    )
}

/// The operations on the references that name lines, a sheet or cells by what they cover, written
/// as the operation on the reference.
impl Operation {
    /// Deletes `count` rows from `first` (from zero) of `sheet`.
    #[must_use]
    pub fn delete_rows(sheet: &str, first: u32, count: u32) -> Self {
        Self::Delete {
            target: row_runs(sheet, &[(first, count)]),
        }
    }

    /// Deletes `count` columns from `first` (from zero) of `sheet`.
    #[must_use]
    pub fn delete_columns(sheet: &str, first: u32, count: u32) -> Self {
        Self::Delete {
            target: column_runs(sheet, &[(first, count)]),
        }
    }

    /// Deletes the runs of rows of `sheet`, each as its first row and how many follow, at once.
    #[must_use]
    pub fn delete_row_runs(sheet: &str, runs: &[(u32, u32)]) -> Self {
        Self::Delete {
            target: row_runs(sheet, runs),
        }
    }

    /// Deletes the runs of columns of `sheet`, each as its first column and how many follow, at
    /// once.
    #[must_use]
    pub fn delete_column_runs(sheet: &str, runs: &[(u32, u32)]) -> Self {
        Self::Delete {
            target: column_runs(sheet, runs),
        }
    }

    /// Inserts `count` empty rows before the row `first` (from zero) of `sheet`.
    #[must_use]
    pub fn add_rows(sheet: &str, first: u32, count: u32) -> Self {
        Self::Insert {
            target: row_runs(sheet, &[(first, count)]),
        }
    }

    /// Inserts `count` empty columns before the column `first` (from zero) of `sheet`.
    #[must_use]
    pub fn add_columns(sheet: &str, first: u32, count: u32) -> Self {
        Self::Insert {
            target: column_runs(sheet, &[(first, count)]),
        }
    }

    /// Hides the runs of rows of `sheet`, each as its first row (from zero) and how many follow.
    #[must_use]
    pub fn hide_rows(sheet: &str, runs: &[(u32, u32)]) -> Self {
        Self::Hide {
            target: row_runs(sheet, runs),
        }
    }

    /// Hides the runs of columns of `sheet`.
    #[must_use]
    pub fn hide_columns(sheet: &str, runs: &[(u32, u32)]) -> Self {
        Self::Hide {
            target: column_runs(sheet, runs),
        }
    }

    /// Shows the runs of rows of `sheet`.
    #[must_use]
    pub fn show_rows(sheet: &str, runs: &[(u32, u32)]) -> Self {
        Self::Show {
            target: row_runs(sheet, runs),
        }
    }

    /// Shows the runs of columns of `sheet`.
    #[must_use]
    pub fn show_columns(sheet: &str, runs: &[(u32, u32)]) -> Self {
        Self::Show {
            target: column_runs(sheet, runs),
        }
    }

    /// Deletes the sheet called `sheet`, found without regard to case, with the names scoped to
    /// it. What the formulas and the names read of it is `#REF!`, except that a run of sheets
    /// that has it at one end loses it. The workbook keeps at least one sheet.
    #[must_use]
    pub fn delete_sheet(sheet: &str) -> Self {
        Self::Delete {
            target: SheetRef {
                sheet: sheet.to_owned(),
            }
            .into(),
        }
    }

    /// Deletes the defined name `target`, not the cells it points at.
    #[must_use]
    pub fn delete_name(target: NameRef) -> Self {
        Self::Delete {
            target: target.into(),
        }
    }

    /// Hides the sheet called `sheet`; the only sheet that is shown stays shown.
    #[must_use]
    pub fn hide_sheet(sheet: &str) -> Self {
        Self::Hide {
            target: SheetRef {
                sheet: sheet.to_owned(),
            }
            .into(),
        }
    }

    /// Shows the sheet called `sheet`, hidden or very hidden.
    #[must_use]
    pub fn show_sheet(sheet: &str) -> Self {
        Self::Show {
            target: SheetRef {
                sheet: sheet.to_owned(),
            }
            .into(),
        }
    }

    /// Replaces the formulas of the rectangle from `first` to `last` of `sheet` by the values
    /// they cache.
    #[must_use]
    pub fn to_values(sheet: &str, first: CellPos, last: CellPos) -> Self {
        Self::to_values_ranges(sheet, &[(first, last)])
    }

    /// Replaces the formulas of several rectangles of `sheet`, each from its first cell to its
    /// last, by the values they cache.
    #[must_use]
    pub fn to_values_ranges(sheet: &str, ranges: &[(CellPos, CellPos)]) -> Self {
        Self::ToValues {
            target: Refs::of(
                ranges
                    .iter()
                    .map(|(first, last)| {
                        CellsRef {
                            sheet: sheet.to_owned(),
                            first: *first,
                            last: *last,
                        }
                        .into()
                    })
                    .collect(),
            ),
        }
    }
}

/// Why a name is not one that `LibreOffice` accepts for a defined name.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NameFault {
    /// It is empty.
    Empty,
    /// It starts with this character, an ASCII digit or `?`.
    Start(char),
    /// It has a character other than letters, digits, `_` and `?`.
    Character(char),
    /// It is a cell reference in A1, or starts with one in R1C1.
    ReadsAsReference,
}

impl std::fmt::Display for NameFault {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Empty => formatter.write_str("it is empty"),
            Self::Start(found) => write!(formatter, "it starts with {found:?}"),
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

/// Why the areas that `Copy` or `Cut` took cannot be one block on the clipboard. `LibreOffice` copies
/// several areas only when they cover the same rows or the same columns, and does not cut them.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AreasFault {
    /// The areas are in more than one sheet.
    Sheets,
    /// The areas neither cover the same rows nor the same columns.
    Misaligned,
    /// Several areas are cut: only copying them is possible.
    Cut,
}

impl std::fmt::Display for AreasFault {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(match self {
            Self::Sheets => "they are in more than one sheet",
            Self::Misaligned => "they neither cover the same rows nor the same columns",
            Self::Cut => "several areas cannot be cut",
        })
    }
}

/// Why an operation could not be applied.
#[derive(Debug)]
pub enum Error {
    /// A text that does not address cells, lines or a name.
    InvalidAddress(String),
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
    /// A special paste that is not modelled: one over or of an array formula, an operation that
    /// does not take strings, numbers and formulas, a cell with a boolean or an error under an
    /// operation, a number that cannot be written the same in every dialect, a transposed
    /// formula that reads a range with an absolute coordinate, a sheet or whole lines, a shift in
    /// a workbook with defined names or with a formula in the cells that move or reading them,
    /// and an operation, a transposition or a shift over a cut or a copy of another workbook.
    UnsupportedPaste,
    /// The operation does not take that kind of reference: `kind` is the kind of the reference
    /// (see [`Reference::kind`]) and `operation` the operation that was given it. The table of
    /// `docs/specs/ops/references.md` lists what each kind supports.
    UnsupportedReference {
        /// The operation.
        operation: &'static str,
        /// The kind of reference.
        kind: &'static str,
    },
    /// `span` joins references that are in different sheets.
    SpanAcrossSheets,
    /// A reference moved by `offset` leaves the sheet, or is columns moved down or rows moved
    /// sideways, which span all of the other lines.
    OffsetOutOfRange,
    /// The references that `Copy` or `Cut` took do not make one block on the clipboard.
    ClipboardAreas(AreasFault),
    /// The operation acts on one reference and the expression gave `found`.
    NotOneReference {
        /// The operation.
        operation: &'static str,
        /// How many references the expression gave.
        found: usize,
    },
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
            Self::InvalidAddress(address) => write!(formatter, "not an address: {address:?}"),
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
            Self::UnsupportedPaste => {
                formatter.write_str("the special paste is not modelled for these cells")
            }
            Self::UnsupportedReference { operation, kind } => {
                write!(formatter, "{operation} does not take a reference to {kind}")
            }
            Self::SpanAcrossSheets => {
                formatter.write_str("the span joins references of two sheets")
            }
            Self::OffsetOutOfRange => {
                formatter.write_str("the offset leaves the sheet or moves lines across their span")
            }
            Self::ClipboardAreas(fault) => {
                write!(formatter, "the clipboard cannot hold the areas: {fault}")
            }
            Self::NotOneReference { operation, found } => {
                write!(
                    formatter,
                    "{operation} takes one reference and was given {found}"
                )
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
/// deletion or an insertion cuts an array formula, when an insertion does not fit the
/// sheet, when a formula to replace by its value is not calculated, when the name of a new name or sheet is not valid or already exists, when a
/// defined name that stands for the cells of an operation does not point at one range, or when a
/// clipboard operation is given a defined name.
pub fn apply(workbook: &mut Workbook, operation: &Operation) -> Result<(), Error> {
    apply_in(workbook, operation, &Clipboard::global())
}

/// Applies `operation` to `workbook`, with `clipboard` as the one that `Copy` and `Cut` fill and
/// `Paste` writes out. [`apply`] and [`execute`] use [`Clipboard::global`].
///
/// # Errors
///
/// The same as [`apply`].
pub fn apply_in(
    workbook: &mut Workbook,
    operation: &Operation,
    clipboard: &Clipboard,
) -> Result<(), Error> {
    match operation {
        Operation::Delete { target } => {
            targets::delete(workbook, clipboard, &target.resolve(workbook)?)
        }
        Operation::Insert { target } => {
            targets::insert(workbook, clipboard, &target.resolve(workbook)?)
        }
        Operation::Hide { target } => targets::visibility(
            workbook,
            &target.resolve(workbook)?,
            targets::Visibility::Hide,
            &mut sheetrs_calc::Session::new(),
        ),
        Operation::Show { target } => targets::visibility(
            workbook,
            &target.resolve(workbook)?,
            targets::Visibility::Show,
            &mut sheetrs_calc::Session::new(),
        ),
        Operation::FindReplace {
            within,
            search,
            replacement,
        } => {
            let within = within.resolve(workbook)?;
            find_replace(
                workbook,
                &within,
                search,
                replacement,
                sheetrs_calc::Clock::Local,
            )
            .map(|_| ())
        }
        Operation::Clear { target, notes } => {
            targets::clear(workbook, &target.resolve(workbook)?, *notes)
        }
        Operation::ToValues { target } => targets::to_values(
            workbook,
            &target.resolve(workbook)?,
            &mut sheetrs_calc::Session::new(),
        )
        .map(|_| ()),
        Operation::Copy { .. }
        | Operation::Cut { .. }
        | Operation::Paste { .. }
        | Operation::PasteSpecial { .. } => apply_clipboard(workbook, operation, clipboard),
        Operation::AddName { .. }
        | Operation::RenameName { .. }
        | Operation::AddSheet { .. }
        | Operation::DuplicateSheet { .. }
        | Operation::MoveSheet { .. }
        | Operation::RenameSheet { .. } => apply_book(workbook, operation, clipboard),
        Operation::Calculate { now } => calculate(workbook, *now, false),
        Operation::CalculateAll { now } => calculate(workbook, *now, true),
    }
}

/// The one reference that a paste starts at.
fn one(operation: &'static str, references: Vec<Reference>) -> Result<Reference, Error> {
    match <[Reference; 1]>::try_from(references) {
        Ok([reference]) => Ok(reference),
        Err(found) => Err(Error::NotOneReference {
            operation,
            found: found.len(),
        }),
    }
}

/// Applies the operations on the clipboard.
fn apply_clipboard(
    workbook: &mut Workbook,
    operation: &Operation,
    clipboard: &Clipboard,
) -> Result<(), Error> {
    match operation {
        Operation::Copy { target } => {
            clipboard::copy(workbook, clipboard, &target.resolve(workbook)?)
        }
        Operation::Cut { target } => {
            clipboard::cut(workbook, clipboard, &target.resolve(workbook)?)
        }
        Operation::Paste { target } => {
            let target = one("paste", target.resolve(workbook)?)?;
            headers::follow(workbook, |workbook| {
                clipboard::paste(workbook, clipboard, &target)
            })
        }
        Operation::PasteSpecial {
            target,
            what,
            skip_empty,
            operation,
            transpose,
            shift,
        } => {
            let target = one("paste special", target.resolve(workbook)?)?;
            let special = clipboard::Special {
                what: *what,
                skip_empty: *skip_empty,
                operation: *operation,
                transpose: *transpose,
                shift: *shift,
            };
            headers::follow(workbook, |workbook| {
                clipboard::paste_with(workbook, clipboard, &target, Some(special))
            })
        }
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
        Operation::RenameName { target, new_name } => {
            names::rename_name(workbook, clipboard, target, new_name)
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
        _ => Ok(()),
    }
}

/// Calculates the stale formulas of `workbook`, or all of them when `all` is set.
fn calculate(workbook: &mut Workbook, now: sheetrs_calc::Clock, all: bool) -> Result<(), Error> {
    sheetrs_calc::recalculate(workbook, sheetrs_calc::Options { now, all })?;
    Ok(())
}
