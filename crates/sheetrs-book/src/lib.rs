//! A workbook as bytes, which the bindings open, save and read: the format is the one that the
//! content has.

mod session;

use std::io::Cursor;

pub use session::Session;

use sheetrs_core::{CellPos, ValueRef, Workbook};
use sheetrs_ops::{CellsRef, Reference, parse_address, span, used_range};

/// The format of a file.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Format {
    /// An XLSX package, with macros or without.
    Xlsx,
    /// An ODS package.
    Ods,
    /// Delimited text.
    Csv,
}

impl Format {
    /// The format of files with `extension`, without the point and in either case.
    #[must_use]
    pub fn of_extension(extension: &str) -> Option<Self> {
        match extension.to_ascii_lowercase().as_str() {
            "xlsx" | "xlsm" => Some(Self::Xlsx),
            "ods" => Some(Self::Ods),
            "csv" => Some(Self::Csv),
            _ => None,
        }
    }

    /// The extension that files of the format have.
    #[must_use]
    pub fn extension(self) -> &'static str {
        match self {
            Self::Xlsx => "xlsx",
            Self::Ods => "ods",
            Self::Csv => "csv",
        }
    }

    /// The format that `bytes` have: a ZIP package is ODS when it starts with the entry that
    /// names its type and XLSX otherwise, and anything else is delimited text.
    ///
    /// # Errors
    ///
    /// [`Error::Unrecognized`] for a compound file (`.xls`, or an encrypted package), XML, HTML,
    /// PDF and gzip.
    pub fn of(bytes: &[u8]) -> Result<Self, Error> {
        const COMPOUND: &[u8] = &[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
        const ODS: &[u8] = b"mimetypeapplication/vnd.oasis.opendocument.spreadsheet";
        const OTHERS: &[&[u8]] = &[b"<?xml", b"<html", b"<!doctype", b"%pdf", &[0x1F, 0x8B]];
        let text = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes);
        let other = OTHERS.iter().any(|start| {
            text.get(..start.len())
                .is_some_and(|head| head.eq_ignore_ascii_case(start))
        });
        if other || bytes.starts_with(COMPOUND) {
            return Err(Error::Unrecognized);
        }
        if !bytes.starts_with(b"PK\x03\x04") {
            return Ok(Self::Csv);
        }
        // The name of the first entry of a ZIP starts at byte 30, and a stored entry follows it.
        Ok(
            if bytes.get(30..).is_some_and(|entry| entry.starts_with(ODS)) {
                Self::Ods
            } else {
                Self::Xlsx
            },
        )
    }
}

/// The value of a cell.
#[derive(Debug, Clone, PartialEq)]
pub enum Value {
    /// No value.
    Empty,
    /// A number; dates are numbers too.
    Number(f64),
    /// A boolean.
    Bool(bool),
    /// Text.
    Text(String),
    /// An error value, as files write it (`#DIV/0!`).
    Error(String),
}

/// The most cells that [`values`] gives in one call, which keeps what it allocates bounded.
pub const MAX_VALUES: u64 = 10_000_000;

/// What keeps a workbook from being opened, saved or read.
#[derive(Debug, thiserror::Error)]
pub enum Error {
    /// A read of a workbook whose operations have not run.
    #[error("operations are waiting: run them before reading")]
    PendingOperations,
    /// A run of operations failed, and the workbook it was changing is gone.
    #[error("a run of operations failed on this book: open it again")]
    Failed,
    /// The instant that was given is no date of the workbook.
    #[error("the moment is not a date of the workbook")]
    Moment,
    /// The bytes are a file of a format that is not read.
    #[error("the file is not XLSX, ODS or delimited text")]
    Unrecognized,
    /// Delimited text holds one sheet.
    #[error("delimited text holds one sheet and the workbook has {0}")]
    SheetsInText(usize),
    /// The address names more cells than are read at once.
    #[error("the address names {0} cells, more than the {MAX_VALUES} that are read at once")]
    TooManyCells(u64),
    /// The XLSX package cannot be read or written.
    #[error(transparent)]
    Xlsx(#[from] sheetrs_xlsx::Error),
    /// The ODS package cannot be read or written.
    #[error(transparent)]
    Ods(#[from] sheetrs_ods::Error),
    /// The delimited text cannot be read or written.
    #[error(transparent)]
    Csv(#[from] sheetrs_csv::Error),
    /// The address cannot be read, or names what the workbook does not have.
    #[error(transparent)]
    Address(#[from] sheetrs_ops::Error),
}

/// Reads the workbook in `bytes`, comma separated when it is delimited text, whose only sheet is
/// then `csv_sheet`.
///
/// # Errors
///
/// [`Error::Unrecognized`], or the error of the reader of the format.
pub fn read(bytes: &[u8], csv_sheet: &str) -> Result<(Workbook, Format), Error> {
    let format = Format::of(bytes)?;
    let source = Cursor::new(bytes);
    let workbook = match format {
        Format::Xlsx => sheetrs_xlsx::read(source)?,
        Format::Ods => sheetrs_ods::read(source)?,
        Format::Csv => {
            sheetrs_csv::read(source, csv_sheet, &sheetrs_csv::Options::comma_separated())?
        }
    };
    Ok((workbook, format))
}

/// The bytes of `workbook` in `format`.
///
/// # Errors
///
/// [`Error::SheetsInText`], or the error of the writer of the format.
pub fn write(workbook: &Workbook, format: Format) -> Result<Vec<u8>, Error> {
    let mut bytes = Cursor::new(Vec::new());
    match format {
        Format::Xlsx => sheetrs_xlsx::write(workbook, &mut bytes)?,
        Format::Ods => sheetrs_ods::write(workbook, &mut bytes)?,
        Format::Csv if workbook.sheets().len() > 1 => {
            return Err(Error::SheetsInText(workbook.sheets().len()));
        }
        Format::Csv => sheetrs_csv::write(
            workbook,
            0,
            &sheetrs_csv::WriteOptions::default(),
            &mut bytes,
        )?,
    }
    Ok(bytes.into_inner())
}

/// The values of the cells that `address` names, by rows. Whole rows and whole columns give what
/// the used range of the sheet holds of them.
///
/// # Errors
///
/// [`Error::Address`] when the address cannot be read or names what the workbook does not have,
/// and [`Error::TooManyCells`] when it names more than [`MAX_VALUES`].
pub fn values(workbook: &Workbook, address: &str) -> Result<Vec<Vec<Value>>, Error> {
    let reference = parse_address(address)?;
    let Some(area) = area_of(workbook, &reference)? else {
        return Ok(Vec::new());
    };
    let view = workbook
        .sheet(&area.sheet)
        .ok_or_else(|| sheetrs_ops::Error::NoSuchSheet(area.sheet.clone()))?;
    let count = u64::from(area.last.row - area.first.row + 1)
        * u64::from(area.last.col - area.first.col + 1);
    if count > MAX_VALUES {
        return Err(Error::TooManyCells(count));
    }
    Ok((area.first.row..=area.last.row)
        .map(|row| {
            (area.first.col..=area.last.col)
                .map(|col| match view.get(CellPos { row, col }) {
                    None => Value::Empty,
                    Some(cell) => match cell.value {
                        ValueRef::Empty => Value::Empty,
                        ValueRef::Number(number) => Value::Number(number),
                        ValueRef::Bool(flag) => Value::Bool(flag),
                        ValueRef::Text(text) => Value::Text(text.to_owned()),
                        ValueRef::Error(kind) => Value::Error(kind.as_text().to_owned()),
                    },
                })
                .collect()
        })
        .collect())
}

/// The rectangle of cells of `reference`; `None` when it holds no used cell.
fn area_of(workbook: &Workbook, reference: &Reference) -> Result<Option<CellsRef>, Error> {
    Ok(match reference {
        // The corners of a range may be written in either order.
        Reference::Cells(cells) => Some(CellsRef {
            sheet: cells.sheet.clone(),
            first: CellPos {
                row: cells.first.row.min(cells.last.row),
                col: cells.first.col.min(cells.last.col),
            },
            last: CellPos {
                row: cells.first.row.max(cells.last.row),
                col: cells.first.col.max(cells.last.col),
            },
        }),
        Reference::Name(_) => match span(workbook, reference, reference)? {
            Reference::Cells(cells) => Some(cells),
            _ => None,
        },
        Reference::Sheet(_) => used_range(workbook, reference)?,
        Reference::Rows(rows) => used_range(workbook, reference)?.and_then(|used| {
            let first = used.first.row.max(rows.first);
            let last = used.last.row.min(rows.first + rows.count - 1);
            (first <= last).then_some(CellsRef {
                first: CellPos {
                    row: first,
                    ..used.first
                },
                last: CellPos {
                    row: last,
                    ..used.last
                },
                ..used
            })
        }),
        Reference::Columns(columns) => used_range(workbook, reference)?.and_then(|used| {
            let first = used.first.col.max(columns.first);
            let last = used.last.col.min(columns.first + columns.count - 1);
            (first <= last).then_some(CellsRef {
                first: CellPos {
                    col: first,
                    ..used.first
                },
                last: CellPos {
                    col: last,
                    ..used.last
                },
                ..used
            })
        }),
    })
}
