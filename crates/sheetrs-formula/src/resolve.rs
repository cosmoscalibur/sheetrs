//! What a reference and a name stand for in a workbook.

use sheetrs_core::{MAX_COLS, MAX_ROWS};

use crate::ast::{Area, Reference};

/// The cells a reference covers, as positions: the sheets, rows and columns from the first to the
/// last, whichever way the reference was written.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Resolved {
    /// The first and last sheet, by their place in the workbook.
    pub sheets: (usize, usize),
    /// The first and last row, from zero.
    pub rows: (u32, u32),
    /// The first and last column, from zero.
    pub columns: (u32, u32),
}

/// Whether two names are the same once lowercased. Two ASCII names compare without building the
/// lowercase text, which is what lowercasing gives them.
pub(crate) fn same_lowercase(a: &str, b: &str) -> bool {
    if a.is_ascii() && b.is_ascii() {
        a.eq_ignore_ascii_case(b)
    } else {
        a.to_lowercase() == b.to_lowercase()
    }
}

fn position(sheets: &[&str], name: &str) -> Option<usize> {
    sheets.iter().position(|sheet| same_lowercase(sheet, name))
}

fn ordered(a: u32, b: u32) -> (u32, u32) {
    (a.min(b), a.max(b))
}

/// The cells of `reference` in a workbook whose sheets are called `sheets`, in order, for a
/// formula that is in the sheet `current`. `None` when a sheet it names is not there: the
/// reference is then the error of a reference that is not there.
#[must_use]
pub fn resolve(reference: &Reference, sheets: &[&str], current: usize) -> Option<Resolved> {
    let sheet_range = match &reference.sheets {
        None => (current, current),
        Some(named) => {
            let first = position(sheets, &named.first)?;
            let last = match &named.last {
                Some(last) => position(sheets, last)?,
                None => first,
            };
            (first.min(last), first.max(last))
        }
    };
    let (rows, columns) = match reference.area {
        Area::Cell(cell) => (
            (cell.row.index, cell.row.index),
            (cell.col.index, cell.col.index),
        ),
        Area::Range(first, last) => (
            ordered(first.row.index, last.row.index),
            ordered(first.col.index, last.col.index),
        ),
        Area::Columns(first, last) => ((0, MAX_ROWS - 1), ordered(first.index, last.index)),
        Area::Rows(first, last) => (ordered(first.index, last.index), (0, MAX_COLS - 1)),
    };
    Some(Resolved {
        sheets: sheet_range,
        rows,
        columns,
    })
}

/// The name that a formula in the sheet `current` means by `name`: one of the sheet when there
/// is one, and one of the workbook otherwise. `defined` lists the names as (name, sheet), and
/// the result is the place of the name in it. Names do not mind case.
#[must_use]
pub fn find_name(name: &str, current: usize, defined: &[(&str, Option<usize>)]) -> Option<usize> {
    let matching = |scope: Option<usize>| {
        defined
            .iter()
            .position(|(other, sheet)| *sheet == scope && same_lowercase(other, name))
    };
    matching(Some(current)).or_else(|| matching(None))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{Context, Dialect, ast::Kind, parse};

    fn reference(text: &str) -> Reference {
        match parse(text, Dialect::Ooxml, Context::default()).map(|e| e.kind) {
            Ok(Kind::Reference(reference)) => reference,
            other => panic!("not a reference: {other:?}"),
        }
    }

    #[test]
    fn references_name_positions_any_spelling() {
        let sheets = ["S1", "Hoja 2", "S3"];
        let found = resolve(&reference("B3:A1"), &sheets, 1).expect("in the workbook");
        assert_eq!(found.sheets, (1, 1));
        assert_eq!((found.rows, found.columns), ((0, 2), (0, 1)));
        let found = resolve(&reference("S3:'hoja 2'!A:A"), &sheets, 0).expect("in the workbook");
        assert_eq!(found.sheets, (1, 2));
        assert_eq!(found.rows, (0, MAX_ROWS - 1));
        assert_eq!(resolve(&reference("Nope!A1"), &sheets, 0), None);
    }

    #[test]
    fn sheet_name_beats_workbook_name() {
        let defined = [("Total", None), ("TOTAL", Some(1)), ("Other", Some(2))];
        assert_eq!(find_name("total", 1, &defined), Some(1));
        assert_eq!(find_name("total", 0, &defined), Some(0));
        assert_eq!(find_name("other", 0, &defined), None);
    }
}
