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

fn position(sheets: &[&str], name: &str) -> Option<usize> {
    sheets
        .iter()
        .position(|sheet| sheetrs_core::is_same_name(sheet, name))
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
    find_name_among(name, current, &defined.iter().copied())
}

/// [`find_name`] over names that are not gathered in a list.
pub(crate) fn find_name_among<'a>(
    name: &str,
    current: usize,
    defined: &(impl Iterator<Item = (&'a str, Option<usize>)> + Clone),
) -> Option<usize> {
    let matching = |scope: Option<usize>| {
        defined
            .clone()
            .position(|(other, sheet)| sheet == scope && sheetrs_core::is_same_name(other, name))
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
    fn the_corners_of_a_reference_are_put_in_order() {
        let sheets = ["S1", "Hoja 2", "S3"];
        let found = resolve(&reference("B3:A1"), &sheets, 1).expect("in the workbook");
        assert_eq!((found.rows, found.columns), ((0, 2), (0, 1)));
    }

    #[test]
    fn a_reference_without_a_sheet_resolves_to_the_sheet_of_its_formula() {
        let sheets = ["S1", "Hoja 2", "S3"];
        let found = resolve(&reference("B3:A1"), &sheets, 1).expect("in the workbook");
        assert_eq!(found.sheets, (1, 1));
    }

    #[test]
    fn a_range_of_sheets_resolves_its_ends_whatever_their_case() {
        let sheets = ["S1", "Hoja 2", "S3"];
        let found = resolve(&reference("S3:'hoja 2'!A1:C3"), &sheets, 0).expect("in the workbook");
        assert_eq!(found.sheets, (1, 2));
    }

    #[test]
    fn a_range_of_sheets_resolves_its_cells_whatever_the_case_of_its_ends() {
        let sheets = ["S1", "Hoja 2", "S3"];
        let found = resolve(&reference("S3:'hoja 2'!A1:C3"), &sheets, 0).expect("in the workbook");
        assert_eq!(found.rows, (0, 2));
    }

    #[test]
    fn a_reference_to_a_column_resolves_to_all_its_rows() {
        let sheets = ["S1", "Hoja 2", "S3"];
        let found = resolve(&reference("'hoja 2'!A:A"), &sheets, 0).expect("in the workbook");
        assert_eq!(found.rows, (0, MAX_ROWS - 1));
    }

    #[test]
    fn a_reference_to_a_column_of_a_sheet_resolves_to_that_sheet() {
        let sheets = ["S1", "Hoja 2", "S3"];
        let found = resolve(&reference("'hoja 2'!A:A"), &sheets, 0).expect("in the workbook");
        assert_eq!(found.sheets, (1, 1));
    }

    #[test]
    fn a_reference_to_a_sheet_that_does_not_exist_does_not_resolve() {
        let sheets = ["S1", "Hoja 2", "S3"];
        assert_eq!(resolve(&reference("Nope!A1"), &sheets, 0), None);
    }

    #[test]
    fn a_name_of_the_sheet_beats_a_name_of_the_workbook() {
        let defined = [("Total", None), ("TOTAL", Some(1)), ("Other", Some(2))];
        assert_eq!(find_name("total", 1, &defined), Some(1));
    }

    #[test]
    fn a_name_of_the_workbook_is_found_from_a_sheet_that_has_none_of_its_own() {
        let defined = [("Total", None), ("TOTAL", Some(1)), ("Other", Some(2))];
        assert_eq!(find_name("total", 0, &defined), Some(0));
    }

    #[test]
    fn a_name_of_another_sheet_is_not_found() {
        let defined = [("Total", None), ("TOTAL", Some(1)), ("Other", Some(2))];
        assert_eq!(find_name("other", 0, &defined), None);
    }
}
