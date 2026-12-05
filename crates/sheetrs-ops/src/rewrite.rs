//! Giving the formulas of a workbook the text they get from an operation, and marking them to
//! calculate again, wherever they are.

use sheetrs_core::{CellPos, FormulaRef, Workbook};
use sheetrs_formula::ast::Expr;
use sheetrs_formula::{Context, parse_as_loaded};

use crate::Error;
use crate::texts::{Reader, body, dialect, text_of};

/// What becomes of a formula: its expression, and whether its result is calculated again.
pub(crate) struct Change {
    pub expression: Expr,
    pub stale: bool,
}

/// A formula that is written again: where it is and what it becomes.
struct Pending {
    sheet: usize,
    pos: CellPos,
    text: String,
    stale: bool,
}

/// Applies `change` to every formula of the workbook whose text `wanted` accepts and that can be
/// read with `context` (the names and the sheets the texts were written with), `change` being given
/// the expression and whether the cell is stale. The shared formulas of
/// a sheet that has a change are written out one by one. Nothing changes when a shared formula
/// that may be one of them cannot be read, or when a text does not fit the tables.
pub(crate) fn rewrite_formulas(
    workbook: &mut Workbook,
    context: Context<'_>,
    wanted: &dyn Fn(&str) -> bool,
    change: &dyn Fn(&Expr, bool) -> Option<Change>,
) -> Result<(), Error> {
    let dialect = dialect(workbook);
    let mut writes: Vec<Pending> = Vec::new();
    let mut unshared = Vec::new();
    for (index, view) in workbook.sheets().enumerate() {
        let mut reader = Reader::new(dialect, context);
        let mut changes: Vec<Pending> = Vec::new();
        let mut members: Vec<Pending> = Vec::new();
        let mut unreadable = false;
        for (pos, cell) in view.cells_by_column() {
            let Some(formula) = cell.formula else {
                continue;
            };
            let Some((text, shared)) = reader.text_in(&view, pos, formula) else {
                unreadable |= matches!(formula, FormulaRef::Shared { .. });
                continue;
            };
            let outcome = wanted(&text)
                .then(|| body(dialect, &text))
                .flatten()
                .and_then(|source| parse_as_loaded(source, dialect, context).ok())
                .and_then(|expression| change(&expression, cell.stale));
            match outcome {
                Some(Change { expression, stale }) => changes.push(Pending {
                    sheet: index,
                    pos,
                    text: text_of(dialect, &expression),
                    stale,
                }),
                None if shared => members.push(Pending {
                    sheet: index,
                    pos,
                    text: text.into_owned(),
                    stale: cell.stale,
                }),
                None => {}
            }
        }
        if !changes.is_empty() {
            if unreadable {
                return Err(Error::SharedFormula);
            }
            unshared.push(index);
            writes.extend(members);
            writes.extend(changes);
        }
    }
    if writes.is_empty() {
        return Ok(());
    }
    let backup = workbook.clone();
    let written = writes
        .iter()
        .try_for_each(|write| {
            workbook
                .set_formula_text(write.sheet, write.pos, &write.text, write.stale)
                .map(|_| ())
        })
        .and_then(|()| {
            unshared
                .iter()
                .try_for_each(|index| workbook.drop_shared_groups(*index))
        });
    if let Err(error) = written {
        workbook.restore(backup);
        return Err(error.into());
    }
    Ok(())
}
