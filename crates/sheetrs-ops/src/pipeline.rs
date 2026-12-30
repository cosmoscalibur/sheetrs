//! Edits written as a chain: a [`Book`] accumulates operations and runs them as one plan.

use sheetrs_calc::Clock;
use sheetrs_core::{CellRef, MAX_COLS, MAX_ROWS, Workbook};

use crate::{
    CellsRef, Clipboard, ColumnsRef, Error, NameRef, Notes, Operation, Part, PasteSpecial,
    Reference, Refs, RowsRef, Search, SheetRef, Stats, execute, is_other_lines,
};

/// A workbook with the operations that wait to run on it, in the order they were asked for.
/// [`Book::apply`] runs them as [`execute`] does, so the planner fuses what it can.
///
/// ```
/// use sheetrs_core::{Value, Workbook};
/// use sheetrs_ops::{Book, Search};
///
/// let mut workbook = Workbook::new();
/// let mut sheet = workbook.sheet_builder("calc");
/// sheet.finish();
/// let (edited, _stats) = Book::new(workbook)
///     .select(("calc!H", Search::containing("total")))
///     .to_values()
///     .delete_columns("calc!H")
///     .select("calc!5")
///     .hide()
///     .apply(sheetrs_calc::Clock::Local)?;
/// assert!(edited.sheet("calc").is_some());
/// # Ok::<(), sheetrs_ops::Error>(())
/// ```
#[derive(Debug)]
#[must_use = "the operations run when `apply` is called"]
pub struct Book {
    workbook: Workbook,
    operations: Vec<Operation>,
    clipboard: Clipboard,
    /// The first address that could not be read, which [`Book::apply`] gives.
    failed: Option<Error>,
}

/// The references that an operation is about to act on, taken from a [`Book`].
#[derive(Debug)]
#[must_use = "a selection does nothing until it is given an operation"]
pub struct Selection {
    book: Book,
    target: Refs,
}

/// What [`Book::select`] points at.
#[derive(Debug)]
pub enum Selector {
    /// An address as [`parse_address`] reads it.
    Address(String),
    /// Any reference expression.
    Refs(Refs),
    /// The cells that a search finds in the cells of an address.
    Found(Search, String),
}

impl From<&str> for Selector {
    fn from(address: &str) -> Self {
        Self::Address(address.to_owned())
    }
}

impl From<Refs> for Selector {
    fn from(refs: Refs) -> Self {
        Self::Refs(refs)
    }
}

impl From<Reference> for Selector {
    fn from(reference: Reference) -> Self {
        Self::Refs(reference.into())
    }
}

impl From<(&str, Search)> for Selector {
    fn from((within, search): (&str, Search)) -> Self {
        Self::Found(search, within.to_owned())
    }
}

/// The sheet, if it writes one, and the rest of `address`.
fn split_address(address: &str) -> Result<(Option<String>, &str), Error> {
    let invalid = || Error::InvalidAddress(address.to_owned());
    let (sheet, body) = if let Some(quoted) = address.strip_prefix('\'') {
        let mut name = String::new();
        let mut chars = quoted.char_indices().peekable();
        loop {
            match chars.next().ok_or_else(invalid)? {
                (_, '\'') if chars.peek().is_some_and(|(_, next)| *next == '\'') => {
                    chars.next();
                    name.push('\'');
                }
                (at, '\'') => {
                    let body = quoted[at + 1..].strip_prefix('!').ok_or_else(invalid)?;
                    break (Some(name), body);
                }
                (_, other) => name.push(other),
            }
        }
    } else {
        match address.split_once('!') {
            Some((sheet, body)) => (Some(sheet.to_owned()), body),
            None => (None, address),
        }
    };
    if body.is_empty() || sheet.as_ref().is_some_and(String::is_empty) {
        return Err(invalid());
    }
    Ok((sheet, body))
}

/// The reference that `address` writes: `Sheet!A1` and `Sheet!A1:C3` are cells, `Sheet!H` and
/// `Sheet!B:D` columns, `Sheet!5` and `Sheet!2:4` rows, and any other text after `Sheet!` a name of
/// that sheet. A text without `!` is a name of the workbook. A sheet name that holds `!` or `'` is
/// written between `'`, with each `'` twice.
///
/// # Errors
///
/// [`Error::InvalidAddress`] for an empty text, an unfinished quote, lines out of the sheet, or a
/// range whose ends are of different kinds.
pub fn parse_address(address: &str) -> Result<Reference, Error> {
    let invalid = || Error::InvalidAddress(address.to_owned());
    let (sheet, body) = split_address(address)?;
    let Some(sheet) = sheet else {
        return Ok(NameRef {
            name: body.to_owned(),
            sheet: None,
        }
        .into());
    };
    let (from, to) = body.split_once(':').unwrap_or((body, body));
    match (line_of(from), line_of(to)) {
        (Some(Line::Cell(first)), Some(Line::Cell(last))) => {
            Ok(CellsRef { sheet, first, last }.into())
        }
        (Some(Line::Column(first)), Some(Line::Column(last))) if first <= last => Ok(ColumnsRef {
            sheet,
            first,
            count: last - first + 1,
        }
        .into()),
        (Some(Line::Row(first)), Some(Line::Row(last))) if first <= last => Ok(RowsRef {
            sheet,
            first,
            count: last - first + 1,
        }
        .into()),
        // A name does not start with a digit or `$`.
        (None, None)
            if !body.contains(':')
                && !body.starts_with(|c: char| c.is_ascii_digit() || c == '$') =>
        {
            Ok(NameRef {
                name: body.to_owned(),
                sheet: Some(sheet),
            }
            .into())
        }
        _ => Err(invalid()),
    }
}

/// One end of the body of an address.
enum Line {
    Cell(sheetrs_core::CellPos),
    Column(u32),
    Row(u32),
}

fn line_of(text: &str) -> Option<Line> {
    let bare = text.strip_prefix('$').unwrap_or(text);
    if !bare.is_empty() && bare.bytes().all(|byte| byte.is_ascii_digit()) {
        let row: u32 = bare.parse().ok()?;
        return (1..=MAX_ROWS).contains(&row).then(|| Line::Row(row - 1));
    }
    if (1..=3).contains(&bare.len()) && bare.bytes().all(|byte| byte.is_ascii_alphabetic()) {
        let number = bare.bytes().fold(0_u32, |number, letter| {
            number * 26 + u32::from(letter.to_ascii_uppercase() - b'A') + 1
        });
        return (number <= MAX_COLS).then(|| Line::Column(number - 1));
    }
    let reference = CellRef::from_a1(text).ok()?;
    Some(Line::Cell(sheetrs_core::CellPos {
        row: reference.row.index,
        col: reference.col.index,
    }))
}

impl Book {
    /// `workbook` with no operation waiting and a clipboard of its own.
    pub fn new(workbook: Workbook) -> Self {
        Self {
            workbook,
            operations: Vec::new(),
            clipboard: Clipboard::new(),
            failed: None,
        }
    }

    /// Uses `clipboard` for `copy`, `cut` and `paste`, so that what another [`Book`] copied can be
    /// pasted here.
    pub fn with_clipboard(mut self, clipboard: Clipboard) -> Self {
        self.clipboard = clipboard;
        self
    }

    /// The operations waiting to run.
    #[must_use]
    pub fn operations(&self) -> &[Operation] {
        &self.operations
    }

    /// Runs the waiting operations, calculating what needs it, and gives the workbook and what the
    /// run did, [the operations that changed nothing](Stats::unchanged) among it. `now` is the
    /// moment that `TODAY` and `NOW` give.
    ///
    /// # Errors
    ///
    /// The first address that could not be read, and otherwise the same as [`execute`], where
    /// the operation is named by its place among [`Book::operations`].
    pub fn apply(self, now: Clock) -> Result<(Workbook, Stats), Error> {
        let Self {
            mut workbook,
            operations,
            clipboard,
            failed,
        } = self;
        if let Some(error) = failed {
            return Err(error);
        }
        let stats = execute(&mut workbook, &operations, now, &clipboard)?;
        Ok((workbook, stats))
    }

    /// What the next operation acts on: an address (`"data!5"`, `"inputs"`), a reference
    /// expression, or `(address, search)` for the cells that a search finds.
    pub fn select(mut self, target: impl Into<Selector>) -> Selection {
        let target = match target.into() {
            Selector::Address(address) => self.address(&address),
            Selector::Refs(refs) => refs,
            Selector::Found(search, within) => Refs::find(self.address(&within), search),
        };
        Selection { book: self, target }
    }

    /// The references of `address`; an address that cannot be read is kept for [`Book::apply`] and
    /// gives no reference.
    fn address(&mut self, address: &str) -> Refs {
        match parse_address(address) {
            Ok(reference) => reference.into(),
            Err(error) => {
                self.failed.get_or_insert(error);
                Refs::Many(Vec::new())
            }
        }
    }

    fn push(mut self, operation: Operation) -> Self {
        self.operations.push(operation);
        self
    }

    /// Deletes the columns that `address` gives.
    pub fn delete_columns(self, address: &str) -> Self {
        self.select_part(address, Part::Columns).delete()
    }

    /// Deletes the rows that `address` gives.
    pub fn delete_rows(self, address: &str) -> Self {
        self.select_part(address, Part::Rows).delete()
    }

    /// Inserts empty columns before the columns that `address` gives, as many as they are.
    pub fn insert_columns(self, address: &str) -> Self {
        self.select_part(address, Part::Columns).insert()
    }

    /// Inserts empty rows before the rows that `address` gives, as many as they are.
    pub fn insert_rows(self, address: &str) -> Self {
        self.select_part(address, Part::Rows).insert()
    }

    /// The columns or rows of `address`. Whole lines of the other kind span every line of the
    /// kind asked for, so such an address is refused.
    fn select_part(mut self, address: &str, part: Part) -> Selection {
        if parse_address(address).is_ok_and(|found| is_other_lines(&found, part)) {
            self.failed
                .get_or_insert(Error::InvalidAddress(address.to_owned()));
        }
        let mut selection = self.select(address);
        selection.target = Refs::take_part(selection.target, part);
        selection
    }

    /// Adds an empty sheet called `name` at `position`, from zero.
    pub fn add_sheet(self, name: &str, position: usize) -> Self {
        self.push(Operation::AddSheet {
            name: name.to_owned(),
            position,
        })
    }

    /// Deletes the sheet called `name`.
    pub fn delete_sheet(self, name: &str) -> Self {
        self.push(Operation::Delete {
            target: SheetRef {
                sheet: name.to_owned(),
            }
            .into(),
        })
    }

    /// Renames the sheet called `sheet`.
    pub fn rename_sheet(self, sheet: &str, name: &str) -> Self {
        self.push(Operation::RenameSheet {
            sheet: sheet.to_owned(),
            name: name.to_owned(),
        })
    }

    /// Hides the sheet called `name`.
    pub fn hide_sheet(self, name: &str) -> Self {
        self.push(Operation::hide_sheet(name))
    }

    /// Shows the sheet called `name`, hidden or very hidden.
    pub fn show_sheet(self, name: &str) -> Self {
        self.push(Operation::show_sheet(name))
    }

    /// Adds a copy of the sheet called `sheet` at `position`, from zero, called `name` or, without
    /// one, as [`Operation::DuplicateSheet`] says.
    pub fn duplicate_sheet(self, sheet: &str, name: Option<&str>, position: usize) -> Self {
        self.push(Operation::DuplicateSheet {
            sheet: sheet.to_owned(),
            name: name.map(str::to_owned),
            position,
        })
    }

    /// Moves the sheet called `sheet` to `position`, from zero.
    pub fn move_sheet(self, sheet: &str, position: usize) -> Self {
        self.push(Operation::MoveSheet {
            sheet: sheet.to_owned(),
            position,
        })
    }

    /// Defines the name that `name` addresses (`"total"`, or `"data!total"` for a name of a
    /// sheet) for `expression`.
    pub fn add_name(mut self, name: &str, expression: &str) -> Self {
        if let Some(target) = self.read_name(name) {
            self.operations.push(Operation::AddName {
                target,
                expression: expression.to_owned(),
            });
        }
        self
    }

    /// Gives the defined name that `name` addresses the name `new_name`.
    pub fn rename_name(mut self, name: &str, new_name: &str) -> Self {
        if let Some(target) = self.read_name(name) {
            self.operations.push(Operation::RenameName {
                target,
                new_name: new_name.to_owned(),
            });
        }
        self
    }

    /// Reads `address` as that of a defined name, whose text may look like that of a column
    /// (`data!tax`); an address that cannot be read is kept for [`Book::apply`].
    fn read_name(&mut self, address: &str) -> Option<NameRef> {
        match split_address(address) {
            Ok((sheet, name)) => Some(NameRef {
                name: name.to_owned(),
                sheet,
            }),
            Err(error) => {
                self.failed.get_or_insert(error);
                None
            }
        }
    }

    /// Calculates every formula, with the moment `now`.
    pub fn calculate_all(self, now: Clock) -> Self {
        self.push(Operation::CalculateAll { now })
    }

    /// Calculates the formulas that are due, with the moment `now`.
    pub fn calculate(self, now: Clock) -> Self {
        self.push(Operation::Calculate { now })
    }
}

impl Selection {
    fn run(self, operation: impl FnOnce(Refs) -> Operation) -> Book {
        self.book.push(operation(self.target))
    }

    /// The part `part` of what is selected.
    pub fn take_part(mut self, part: Part) -> Self {
        self.target = Refs::take_part(self.target, part);
        self
    }

    /// What is selected, moved `rows` down and `columns` to the right.
    pub fn offset(mut self, rows: i64, columns: i64) -> Self {
        self.target = Refs::offset(self.target, rows, columns);
        self
    }

    /// The used range of the sheets of what is selected.
    pub fn used(mut self) -> Self {
        self.target = Refs::used(self.target);
        self
    }

    /// The cells that hold `search` in what is selected.
    pub fn find(mut self, search: Search) -> Self {
        self.target = Refs::find(self.target, search);
        self
    }

    /// Replaces the formulas of the selection by their values.
    pub fn to_values(self) -> Book {
        self.run(|target| Operation::ToValues { target })
    }

    /// Deletes the lines, the sheet or the name that is selected.
    pub fn delete(self) -> Book {
        self.run(|target| Operation::Delete { target })
    }

    /// Inserts empty lines before the lines selected, as many as they are.
    pub fn insert(self) -> Book {
        self.run(|target| Operation::Insert { target })
    }

    /// Hides the lines or the sheet selected.
    pub fn hide(self) -> Book {
        self.run(|target| Operation::Hide { target })
    }

    /// Shows the lines or the sheet selected.
    pub fn show(self) -> Book {
        self.run(|target| Operation::Show { target })
    }

    /// Replaces what `search` finds in the selection by `replacement`.
    pub fn replace(self, search: Search, replacement: &str) -> Book {
        let replacement = replacement.to_owned();
        self.run(|within| Operation::FindReplace {
            within,
            search,
            replacement,
        })
    }

    /// Empties the contents of the selection, keeping its formats; `notes` says what happens to
    /// its notes.
    pub fn clear(self, notes: Notes) -> Book {
        self.run(|target| Operation::Clear { target, notes })
    }

    /// Copies the selection to the clipboard.
    pub fn copy(self) -> Book {
        self.run(|target| Operation::Copy { target })
    }

    /// Cuts the selection to the clipboard.
    pub fn cut(self) -> Book {
        self.run(|target| Operation::Cut { target })
    }

    /// Pastes the clipboard at the selection.
    pub fn paste(self) -> Book {
        self.run(|target| Operation::Paste { target })
    }

    /// Pastes what `options` takes of the clipboard, as the Paste Special dialog does.
    pub fn paste_special(self, options: PasteSpecial) -> Book {
        self.run(|target| Operation::PasteSpecial { target, options })
    }
}
