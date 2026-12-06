//! Reader of delimited text files into the sheetrs model, and writer of a sheet as one.
//!
//! A file is read as `LibreOffice` imports it with the text filter: the options below are the
//! ones of that filter. The file holds one sheet, which the caller names, because a name is not
//! part of the text.
//!
//! Dates, times, percentages, currencies and booleans are text, as the filter leaves them when
//! its option to detect special numbers is off, and numbers when it is on; ISO 8601 dates and
//! date-times are numbers in either case.

mod charset;
mod date;
mod error;
mod field;
mod special;
mod write;

use std::borrow::Cow;
use std::io::Read;
use std::ops::ControlFlow;

use sheetrs_core::{CellPos, FormulaRef, MAX_COLS, MAX_ROWS, ValueRef, Workbook};

pub use charset::Charset;
pub use error::Error;
pub use write::{Contents, FormulaCells, TextQuotes, WriteOptions, write};

/// What the filter makes of a field that is quoted.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum QuotedFields {
    /// A quoted field that looks like a number is a number.
    Detected,
    /// A quoted field is text.
    Text,
}

/// What the filter makes of the dates, times, percentages, currencies, booleans and numbers with
/// a group separator that are not plain decimals.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SpecialNumbers {
    /// They are text.
    Text,
    /// They are numbers, as the language English (United States) writes them.
    Detected,
}

/// What the filter makes of a field that starts with `=`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FormulaFields {
    /// It is text.
    Text,
    /// It is a formula, to be recalculated.
    Evaluated,
}

/// What the filter does with the spaces around a field.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Spaces {
    /// They stay.
    Kept,
    /// They are dropped from fields that are not quoted.
    Trimmed,
}

/// The options of the import.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Options {
    /// The character that ends a field.
    pub separator: char,
    /// The character that quotes a field; `None` for no quoting.
    pub delimiter: Option<char>,
    pub quoted_fields: QuotedFields,
    pub special_numbers: SpecialNumbers,
    pub formula_fields: FormulaFields,
    pub spaces: Spaces,
    /// The year of the moment of the import, which a date without a year takes when special
    /// numbers are detected; with `None` such a date is text.
    pub current_year: Option<i64>,
    /// The character set of the bytes of the file.
    pub charset: Charset,
    /// The language of the filter: the separators of numbers, the order of dates, the symbol of
    /// the currency. The default is English (United States).
    pub locale: sheetrs_core::Locale,
}

impl Options {
    /// Commas between fields, double quotes around them, and nothing else special.
    #[must_use]
    pub fn comma_separated() -> Self {
        Self {
            separator: ',',
            delimiter: Some('"'),
            quoted_fields: QuotedFields::Detected,
            special_numbers: SpecialNumbers::Text,
            formula_fields: FormulaFields::Text,
            spaces: Spaces::Kept,
            current_year: None,
            charset: Charset::Utf8,
            locale: sheetrs_core::Locale::en_us(),
        }
    }
}

/// Reads a delimited text file of text in the character set of the options into a workbook of one sheet called `sheet_name`.
///
/// Bytes that are not valid in the character set are read as the replacement character. The whole input is held in
/// memory while it is read.
///
/// # Errors
///
/// [`Error::Io`] when the input cannot be read, and [`Error::TooLarge`] when the text holds more
/// strings than the cell store can address.
pub fn read<R: Read>(
    mut source: R,
    sheet_name: &str,
    options: &Options,
) -> Result<Workbook, Error> {
    let mut bytes = Vec::new();
    source.read_to_end(&mut bytes)?;
    let lossy = charset::decode(&bytes, options.charset);
    let text: Cow<'_, str> = if lossy.contains('\0') {
        Cow::Owned(lossy.replace('\0', ""))
    } else {
        lossy
    };
    let text = text.strip_prefix('\u{feff}').unwrap_or(&text);

    let mut workbook = Workbook::new();
    workbook.set_formula_grammar(sheetrs_core::FormulaGrammar::Native);
    let mut sheet = workbook.sheet_builder(sheet_name);
    let mut failure = None;
    field::fields(text, options, |row, col, field| {
        // Rows only grow, so nothing after the last row is read.
        if row >= MAX_ROWS {
            return ControlFlow::Break(());
        }
        if col >= MAX_COLS {
            return ControlFlow::Continue(());
        }
        let pos = CellPos { row, col };
        let outcome = match field::cell(&field, options) {
            field::Content::Empty => Ok(()),
            field::Content::Number(number) => {
                sheet.load_view(pos, &ValueRef::Number(number), None, false, None)
            }
            field::Content::Text(text) => {
                sheet.load_view(pos, &ValueRef::Text(text), None, false, None)
            }
            field::Content::Formula(text) => sheet.load_view(
                pos,
                &ValueRef::Empty,
                Some(FormulaRef::Text(text)),
                true,
                None,
            ),
        };
        match outcome {
            Ok(()) => ControlFlow::Continue(()),
            Err(error) => {
                failure = Some(error);
                ControlFlow::Break(())
            }
        }
    });
    if let Some(error) = failure {
        return Err(error.into());
    }
    sheet.finish();
    Ok(workbook)
}
