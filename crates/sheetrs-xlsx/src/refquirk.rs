//! Which `#REF!` that a sheet loads alone is the error of a reference.
//!
//! `LibreOffice` reads a formula that is exactly `#REF!` as a name that is not found, except
//! when the formula before it in its column is exactly the name of a sheet of the workbook, `!`
//! and `#REF!`: then it reads it as the error of a reference, and so does it with each `#REF!`
//! that follows while no other formula comes between. Cells without formula do not interrupt the
//! run, and the run does not go from one column to the next or from one sheet to the next.

use sheetrs_core::{CellPos, FormulaRef, Workbook};

use crate::Error;

/// The text that the reader leaves of a formula that is exactly the error alone: the capitals
/// that [`settle`] decides on.
pub(crate) const ALONE: &str = "#REF!";

/// Whether `text` is the name of an existing sheet, `!` and the error.
fn after_sheet(text: &str, names: &[String]) -> bool {
    let Some(split) = text.len().checked_sub(ALONE.len() + 1) else {
        return false;
    };
    let (Some(sheet), Some(tail)) = (text.get(..split), text.get(split..)) else {
        return false;
    };
    if !tail
        .strip_prefix('!')
        .is_some_and(|error| error.eq_ignore_ascii_case(ALONE))
    {
        return false;
    }
    let name = match sheet
        .strip_prefix('\'')
        .and_then(|rest| rest.strip_suffix('\''))
    {
        Some(quoted) => quoted.replace("''", "'"),
        None => sheet.to_owned(),
    };
    names.iter().any(|known| known.eq_ignore_ascii_case(&name))
}

/// Gives the formulas that are exactly `#REF!` the spelling that says how `LibreOffice` reads
/// them: `#REF!` where it is the error of a reference and `#ref!` where it is a name that is not
/// found.
///
/// # Errors
///
/// [`Error`] when a text does not fit the tables of the workbook.
pub(crate) fn settle(workbook: &mut Workbook) -> Result<(), Error> {
    let names: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    for index in 0..names.len() {
        let mut found = false;
        let mut formulas: Vec<(CellPos, Class, bool)> = Vec::new();
        {
            let Some(view) = workbook.sheets().nth(index) else {
                continue;
            };
            for (pos, cell) in view.cells_by_column() {
                found |= matches!(cell.formula, Some(FormulaRef::Text(text)) if text == ALONE);
                let class = match cell.formula {
                    Some(FormulaRef::Text(text)) if text == ALONE => Class::Alone,
                    Some(FormulaRef::Text(text)) if after_sheet(text, &names) => Class::Sheet,
                    Some(_) => Class::Other,
                    None => continue,
                };
                formulas.push((pos, class, cell.stale));
            }
        }
        if !found {
            continue;
        }
        formulas.sort_by_key(|(pos, _, _)| (pos.col, pos.row));
        let (mut run, mut column) = (false, 0);
        for (pos, class, stale) in formulas {
            if pos.col != column {
                (run, column) = (false, pos.col);
            }
            match class {
                Class::Sheet => run = true,
                Class::Alone if run => {}
                Class::Alone => {
                    workbook
                        .set_formula_text(index, pos, "#ref!", stale)
                        .map_err(|error| Error::malformed("xl/worksheets", error.to_string()))?;
                }
                Class::Other => run = false,
            }
        }
    }
    Ok(())
}

#[derive(Clone, Copy)]
enum Class {
    /// Exactly the error, alone.
    Alone,
    /// A sheet of the workbook, `!` and the error.
    Sheet,
    /// Any other formula.
    Other,
}
