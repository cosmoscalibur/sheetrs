//! Operations written by positions from zero, and the single step of `sheetrs_ops` with a
//! clipboard that the steps of one test thread share.

use std::ops::Range;

use sheetrs_core::{CellPos, Workbook};
use sheetrs_ops::{
    CellsRef, Clipboard, Clock, ColumnsRef, Error, Operation, Reference, Refs, RowsRef,
};

thread_local! {
    static CLIPBOARD: Clipboard = Clipboard::new();
}

/// Applies `operation` alone, with the clipboard of the thread.
///
/// # Errors
///
/// As [`sheetrs_ops::apply`].
pub fn apply(workbook: &mut Workbook, operation: &Operation) -> Result<(), Error> {
    CLIPBOARD.with(|clipboard| sheetrs_ops::apply(workbook, operation, Clock::Local, clipboard))
}

/// Rows or columns, from zero: a range (`2..5` is the third to the fifth), or several.
pub trait Lines {
    /// Each range as its first line and how many lines it has.
    fn runs(&self) -> Vec<(u32, u32)>;
}

impl Lines for [Range<u32>] {
    fn runs(&self) -> Vec<(u32, u32)> {
        self.iter()
            .map(|range| (range.start, range.end.saturating_sub(range.start)))
            .collect()
    }
}

impl Lines for Range<u32> {
    fn runs(&self) -> Vec<(u32, u32)> {
        std::slice::from_ref(self).runs()
    }
}

impl<const N: usize> Lines for [Range<u32>; N] {
    fn runs(&self) -> Vec<(u32, u32)> {
        self.as_slice().runs()
    }
}

impl Lines for Vec<Range<u32>> {
    fn runs(&self) -> Vec<(u32, u32)> {
        self.as_slice().runs()
    }
}

impl<T: Lines + ?Sized> Lines for &T {
    fn runs(&self) -> Vec<(u32, u32)> {
        (**self).runs()
    }
}

fn rows(sheet: &str, lines: impl Lines) -> Refs {
    Refs::of(
        lines
            .runs()
            .into_iter()
            .map(|(first, count)| {
                Reference::from(RowsRef {
                    sheet: sheet.to_owned(),
                    first,
                    count,
                })
            })
            .collect(),
    )
}

fn columns(sheet: &str, lines: impl Lines) -> Refs {
    Refs::of(
        lines
            .runs()
            .into_iter()
            .map(|(first, count)| {
                Reference::from(ColumnsRef {
                    sheet: sheet.to_owned(),
                    first,
                    count,
                })
            })
            .collect(),
    )
}

/// [`Operation::Delete`] of rows.
#[must_use]
pub fn delete_rows(sheet: &str, lines: impl Lines) -> Operation {
    Operation::Delete {
        target: rows(sheet, lines),
    }
}

/// [`Operation::Delete`] of columns.
#[must_use]
pub fn delete_columns(sheet: &str, lines: impl Lines) -> Operation {
    Operation::Delete {
        target: columns(sheet, lines),
    }
}

/// [`Operation::Insert`] of rows.
#[must_use]
pub fn insert_rows(sheet: &str, lines: impl Lines) -> Operation {
    Operation::Insert {
        target: rows(sheet, lines),
    }
}

/// [`Operation::Insert`] of columns.
#[must_use]
pub fn insert_columns(sheet: &str, lines: impl Lines) -> Operation {
    Operation::Insert {
        target: columns(sheet, lines),
    }
}

/// [`Operation::Hide`] of rows.
#[must_use]
pub fn hide_rows(sheet: &str, lines: impl Lines) -> Operation {
    Operation::Hide {
        target: rows(sheet, lines),
    }
}

/// [`Operation::Hide`] of columns.
#[must_use]
pub fn hide_columns(sheet: &str, lines: impl Lines) -> Operation {
    Operation::Hide {
        target: columns(sheet, lines),
    }
}

/// [`Operation::Show`] of rows.
#[must_use]
pub fn show_rows(sheet: &str, lines: impl Lines) -> Operation {
    Operation::Show {
        target: rows(sheet, lines),
    }
}

/// [`Operation::Show`] of columns.
#[must_use]
pub fn show_columns(sheet: &str, lines: impl Lines) -> Operation {
    Operation::Show {
        target: columns(sheet, lines),
    }
}

/// [`Operation::ToValues`] of the rectangle from `first` to `last`.
#[must_use]
pub fn to_values(sheet: &str, first: CellPos, last: CellPos) -> Operation {
    to_values_ranges(sheet, &[(first, last)])
}

/// [`Operation::ToValues`] of several rectangles, each from its first cell to its last.
#[must_use]
pub fn to_values_ranges(sheet: &str, ranges: &[(CellPos, CellPos)]) -> Operation {
    Operation::ToValues {
        target: Refs::of(
            ranges
                .iter()
                .map(|&(first, last)| {
                    Reference::from(CellsRef {
                        sheet: sheet.to_owned(),
                        first,
                        last,
                    })
                })
                .collect(),
        ),
    }
}
