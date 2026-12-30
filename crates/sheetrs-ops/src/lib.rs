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

pub use clipboard::{Clipboard, PasteOperation, PasteShift, PasteSpecial, PasteWhat};
pub use execute::{Stats, execute, execute_unplanned};
pub use find::{Matching, Search, SearchIn, Syntax, find};
pub use pipeline::{Book, Selection, Selector, parse_address};
#[doc(hidden)]
pub use planner::{Plan, optimize};
pub use reference::{
    CellsRef, ColumnsRef, NameRef, Part, Reference, Refs, RowsRef, SheetRef, offset, span,
    take_part, used_range,
};
pub use replace::find_replace;
pub use sheetrs_calc::Clock;

/// What [`Operation::Clear`] does with the notes of the cells it empties.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Notes {
    /// The notes stay.
    Keep,
    /// The notes go with the contents.
    Delete,
}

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
        /// What happens to the notes of the cells, as the flag `ANNOTATION` of `clearContents`
        /// says.
        notes: Notes,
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
        /// What is written, and how.
        options: PasteSpecial,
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

/// The expression that gives the rectangles `ranges` of `sheet`, each from its first cell to its
/// last.
pub(crate) fn cell_rectangles(sheet: &str, ranges: &[(CellPos, CellPos)]) -> Refs {
    Refs::of(
        ranges
            .iter()
            .map(|&(first, last)| {
                CellsRef {
                    sheet: sheet.to_owned(),
                    first,
                    last,
                }
                .into()
            })
            .collect(),
    )
}

/// One address, or several, as [`parse_address`] reads them: `"data!3:5"`, `["data!B", "data!D:E"]`.
pub trait Addresses {
    /// Each address.
    #[doc(hidden)]
    fn into_list(self) -> Vec<String>;
}

impl Addresses for &str {
    fn into_list(self) -> Vec<String> {
        vec![self.to_owned()]
    }
}

impl<const N: usize> Addresses for [&str; N] {
    fn into_list(self) -> Vec<String> {
        self.map(str::to_owned).into()
    }
}

impl Addresses for &[&str] {
    fn into_list(self) -> Vec<String> {
        self.iter().map(|&address| address.to_owned()).collect()
    }
}

impl Addresses for Vec<&str> {
    fn into_list(self) -> Vec<String> {
        self.as_slice().into_list()
    }
}

/// The operations on what addresses give, written as the operation on the reference. An address
/// counts rows and columns as the office writes them; [`RowsRef`], [`ColumnsRef`] and
/// [`CellsRef`] count from zero.
///
/// An address that cannot be read is [`Error::InvalidAddress`], as are whole columns where rows
/// are asked for and whole rows where columns are. Cells give the rows or columns they span
/// (`"S1!B3"` to [`Operation::delete_columns`] is column `B`). An address without `!` is a name of
/// the workbook, which is looked up when the operation runs: `"3:5"` alone is
/// [`Error::NoSuchName`] then.
impl Operation {
    /// Deletes the rows that `addresses` give, all at once.
    ///
    /// # Errors
    ///
    /// [`Error::InvalidAddress`].
    pub fn delete_rows(addresses: impl Addresses) -> Result<Self, Error> {
        Ok(Self::Delete {
            target: lines_of(addresses, Part::Rows)?,
        })
    }

    /// Deletes the columns that `addresses` give, all at once.
    ///
    /// # Errors
    ///
    /// [`Error::InvalidAddress`].
    pub fn delete_columns(addresses: impl Addresses) -> Result<Self, Error> {
        Ok(Self::Delete {
            target: lines_of(addresses, Part::Columns)?,
        })
    }

    /// Inserts, before the rows that each address gives, as many empty rows as they are.
    ///
    /// # Errors
    ///
    /// [`Error::InvalidAddress`].
    pub fn insert_rows(addresses: impl Addresses) -> Result<Self, Error> {
        Ok(Self::Insert {
            target: lines_of(addresses, Part::Rows)?,
        })
    }

    /// Inserts, before the columns that each address gives, as many empty columns as they are.
    ///
    /// # Errors
    ///
    /// [`Error::InvalidAddress`].
    pub fn insert_columns(addresses: impl Addresses) -> Result<Self, Error> {
        Ok(Self::Insert {
            target: lines_of(addresses, Part::Columns)?,
        })
    }

    /// Hides the rows that `addresses` give.
    ///
    /// # Errors
    ///
    /// [`Error::InvalidAddress`].
    pub fn hide_rows(addresses: impl Addresses) -> Result<Self, Error> {
        Ok(Self::Hide {
            target: lines_of(addresses, Part::Rows)?,
        })
    }

    /// Hides the columns that `addresses` give.
    ///
    /// # Errors
    ///
    /// [`Error::InvalidAddress`].
    pub fn hide_columns(addresses: impl Addresses) -> Result<Self, Error> {
        Ok(Self::Hide {
            target: lines_of(addresses, Part::Columns)?,
        })
    }

    /// Shows the rows that `addresses` give.
    ///
    /// # Errors
    ///
    /// [`Error::InvalidAddress`].
    pub fn show_rows(addresses: impl Addresses) -> Result<Self, Error> {
        Ok(Self::Show {
            target: lines_of(addresses, Part::Rows)?,
        })
    }

    /// Shows the columns that `addresses` give.
    ///
    /// # Errors
    ///
    /// [`Error::InvalidAddress`].
    pub fn show_columns(addresses: impl Addresses) -> Result<Self, Error> {
        Ok(Self::Show {
            target: lines_of(addresses, Part::Columns)?,
        })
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

    /// Replaces the formulas of the cells that `addresses` give by the values they cache.
    ///
    /// # Errors
    ///
    /// [`Error::InvalidAddress`].
    pub fn to_values(addresses: impl Addresses) -> Result<Self, Error> {
        let references = addresses
            .into_list()
            .iter()
            .map(|address| parse_address(address))
            .collect::<Result<_, _>>()?;
        Ok(Self::ToValues {
            target: Refs::of(references),
        })
    }
}

/// Whether `reference` is whole lines of the other kind than `part`, which span every line of the
/// kind asked for and so are refused where lines are asked for.
pub(crate) fn is_other_lines(reference: &Reference, part: Part) -> bool {
    match reference {
        Reference::Rows(_) => part == Part::Columns,
        Reference::Columns(_) => part == Part::Rows,
        _ => false,
    }
}

/// The rows or columns, as `part` says, of what `addresses` give.
fn lines_of(addresses: impl Addresses, part: Part) -> Result<Refs, Error> {
    let mut references = Vec::new();
    for address in addresses.into_list() {
        let reference = parse_address(&address)?;
        if is_other_lines(&reference, part) {
            return Err(Error::InvalidAddress(address));
        }
        references.push(reference);
    }
    let taken = Refs::take_part(Refs::of(references), part);
    // What an address says by itself is written as the lines it is; a name waits for the workbook.
    Ok(taken.literal().map_or(taken, Refs::of))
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

/// Applies `operation` alone, without calculating what it needs: the step that [`execute`] runs,
/// for the writers and the tests. `now` is the moment of the calculations that the operation
/// makes, and `clipboard` the one that `Copy` and `Cut` fill and `Paste` writes out.
///
/// # Errors
///
/// [`Error`] as [`execute`], not wrapped in [`Error::Operation`].
#[doc(hidden)]
pub fn apply(
    workbook: &mut Workbook,
    operation: &Operation,
    now: sheetrs_calc::Clock,
    clipboard: &Clipboard,
) -> Result<(), Error> {
    apply_step(workbook, operation, now, clipboard).map(|_| ())
}

/// [`apply`], giving whether the operation took effect: `false` when it is one that the office
/// ignores without an error.
pub(crate) fn apply_step(
    workbook: &mut Workbook,
    operation: &Operation,
    now: sheetrs_calc::Clock,
    clipboard: &Clipboard,
) -> Result<bool, Error> {
    match operation {
        Operation::Delete { target } => {
            targets::delete(workbook, clipboard, &target.resolve(workbook)?).map(|()| true)
        }
        Operation::Insert { target } => {
            targets::insert(workbook, clipboard, &target.resolve(workbook)?).map(|()| true)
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
            find_replace(workbook, &within, search, replacement, now).map(|_| true)
        }
        Operation::Clear { target, notes } => targets::clear(
            workbook,
            &target.resolve(workbook)?,
            *notes == Notes::Delete,
        ),
        Operation::ToValues { target } => targets::to_values(
            workbook,
            &target.resolve(workbook)?,
            &mut sheetrs_calc::Session::new(),
        )
        .map(|converted| converted.is_some()),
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
        Operation::Calculate { now } => calculate(workbook, *now, false).map(|()| true),
        Operation::CalculateAll { now } => calculate(workbook, *now, true).map(|()| true),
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
) -> Result<bool, Error> {
    match operation {
        Operation::Copy { target } => {
            clipboard::copy(workbook, clipboard, &target.resolve(workbook)?).map(|()| true)
        }
        Operation::Cut { target } => {
            clipboard::cut(workbook, clipboard, &target.resolve(workbook)?)
        }
        Operation::Paste { target } => {
            let target = one("paste", target.resolve(workbook)?)?;
            let filled = !clipboard.is_empty();
            headers::follow(workbook, |workbook| {
                clipboard::paste(workbook, clipboard, &target)
            })
            .map(|done| done && filled)
        }
        Operation::PasteSpecial { target, options } => {
            let target = one("paste special", target.resolve(workbook)?)?;
            let filled = !clipboard.is_empty();
            headers::follow(workbook, |workbook| {
                clipboard::paste_with(workbook, clipboard, &target, Some(*options))
            })
            .map(|done| done && filled)
        }
        _ => Ok(true),
    }
}

/// Applies the operations on defined names and on sheets.
fn apply_book(
    workbook: &mut Workbook,
    operation: &Operation,
    clipboard: &Clipboard,
) -> Result<bool, Error> {
    match operation {
        Operation::AddName { target, expression } => {
            names::add_name(workbook, target, expression).map(|()| true)
        }
        Operation::RenameName { target, new_name } => {
            names::rename_name(workbook, clipboard, target, new_name).map(|()| true)
        }
        Operation::AddSheet { name, position } => {
            sheets::add_sheet(workbook, name, *position).map(|()| true)
        }
        Operation::DuplicateSheet {
            sheet,
            name,
            position,
        } => sheets::duplicate_sheet(workbook, sheet, name.as_deref(), *position).map(|()| true),
        Operation::MoveSheet { sheet, position } => {
            sheets::move_sheet(workbook, sheet, *position).map(|()| true)
        }
        Operation::RenameSheet { sheet, name } => {
            sheets::rename_sheet(workbook, clipboard, sheet, name)
        }
        _ => Ok(true),
    }
}

/// Calculates the stale formulas of `workbook`, or all of them when `all` is set.
fn calculate(workbook: &mut Workbook, now: sheetrs_calc::Clock, all: bool) -> Result<(), Error> {
    sheetrs_calc::recalculate(workbook, sheetrs_calc::Options { now, all })?;
    Ok(())
}
