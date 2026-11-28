//! Replacing a text in the cells that some references cover.

use std::collections::HashSet;

use sheetrs_core::{CellPos, Value, ValueRef, Workbook};
use sheetrs_formula::Context;

use crate::reference::regions;
use crate::texts::{Reader, body, dialect, unshare};
use crate::{Error, Matching, Reference, Search};

/// What a replacement looks at in a cell that holds a formula.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SearchIn {
    /// The text of the formula, which stays a formula; a number is looked at as its text.
    Formulas,
    /// The result a formula shows, and a match turns the formula into a constant.
    Values,
}

/// What one cell becomes.
enum Edit {
    /// A formula with the text it is given, which is calculated again.
    Formula(String),
    /// A constant, where `had_formula` tells that the cell held a formula.
    Constant { value: Value, had_formula: bool },
}

/// The edits of the cells of one sheet.
struct SheetEdits {
    index: usize,
    has_groups: bool,
    edits: Vec<(CellPos, Edit)>,
}

/// Replaces `search.text` by `replacement` in the cells covered by `within`, and returns how many
/// cells changed.
///
/// A cell that matches is replaced whole when [`Search::matching`] is [`Matching::Whole`] and in
/// every occurrence otherwise. The text that results is read as it would be typed: a plain
/// decimal number is a number, an empty text empties the cell and any other text is text. A
/// number is looked at as its text with 15 significant digits. Cells of an array formula do not
/// change. The formulas that read a cell that changed are marked to calculate again. Everything is checked
/// before anything changes, so an error leaves the workbook holding what it held (its shared
/// formulas may have been written out as the text they stand for, which is the same content).
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when a reference names a sheet that is not there, for a defined name
/// [`Error::NoSuchName`] when it is not defined and [`Error::NotARange`] when it does not point at
/// a range, [`Error::SharedFormula`] when a shared formula cannot be read and
/// [`Error::NotCalculated`] when a formula that [`SearchIn::Values`] looks at has no calculated
/// result.
pub fn find_replace(
    workbook: &mut Workbook,
    within: &[Reference],
    search: &Search,
    replacement: &str,
    mode: SearchIn,
) -> Result<usize, Error> {
    let regions = regions(workbook, within)?;
    if search.text.is_empty() {
        return Ok(0);
    }
    let sheets = collect(workbook, &regions, search, replacement, mode)?;
    let mut cells: Vec<(usize, CellPos, CellPos)> = Vec::new();
    let changed = if mode == SearchIn::Values && cascades(workbook, &regions, &sheets) {
        replace_cell_by_cell(workbook, &regions, search, replacement, &mut cells)?
    } else {
        apply(workbook, sheets, &mut cells)?
    };
    // The formulas that read a cell that changed calculate again, and no others.
    for (sheet, pos) in sheetrs_calc::Session::new().formulas_that_read_any(workbook, &cells) {
        workbook.mark_formula_stale(sheet, pos)?;
    }
    Ok(changed)
}

/// Writes the edits and gives the cells that changed, and how many.
fn apply(
    workbook: &mut Workbook,
    sheets: Vec<SheetEdits>,
    cells: &mut Vec<(usize, CellPos, CellPos)>,
) -> Result<usize, Error> {
    let mut changed = 0;
    for SheetEdits {
        index,
        has_groups,
        edits,
    } in sheets
    {
        let formulas = edits.iter().any(|(_, edit)| match edit {
            Edit::Formula(_) => true,
            Edit::Constant { had_formula, .. } => *had_formula,
        });
        if formulas && has_groups {
            // The cells that stay must not depend on the text of one that changes.
            unshare(workbook, index)?;
        }
        for (pos, edit) in edits {
            match edit {
                Edit::Formula(text) => {
                    workbook.set_formula_text(index, pos, &text, true)?;
                }
                Edit::Constant { value, had_formula } => {
                    if had_formula {
                        workbook.clear_formula(index, pos)?;
                    }
                    workbook.set_result(index, pos, &value)?;
                }
            }
            cells.push((index, pos, pos));
            changed += 1;
        }
    }
    Ok(changed)
}

/// Whether a replacement of `sheets` changes the result that a formula of the regions shows, so
/// that what the formula matched when the search began is not what the search finds there.
fn cascades(
    workbook: &Workbook,
    regions: &[(String, CellPos, CellPos)],
    sheets: &[SheetEdits],
) -> bool {
    let mut frontier: Vec<(usize, CellPos, CellPos)> = sheets
        .iter()
        .flat_map(|edited| {
            edited
                .edits
                .iter()
                .map(|(pos, _)| (edited.index, *pos, *pos))
        })
        .collect();
    let mut reached: HashSet<(usize, CellPos)> = HashSet::new();
    let mut session = sheetrs_calc::Session::new();
    while !frontier.is_empty() {
        let readers = session.formulas_that_read_any(workbook, &frontier);
        frontier = Vec::new();
        for (sheet, pos) in readers {
            if reached.insert((sheet, pos)) {
                frontier.push((sheet, pos, pos));
            }
        }
    }
    reached.iter().any(|(sheet, pos)| {
        regions.iter().any(|(name, first, last)| {
            workbook.find_sheet_position(name) == Some(*sheet)
                && (first.row..=last.row).contains(&pos.row)
                && (first.col..=last.col).contains(&pos.col)
        })
    })
}

/// Replaces the cells one at a time, in the order the oracle visits them, and calculates the
/// formulas that read each cell it changes before it looks at the next, as the office does with
/// automatic calculation on. A failure puts the workbook back as it was.
fn replace_cell_by_cell(
    workbook: &mut Workbook,
    regions: &[(String, CellPos, CellPos)],
    search: &Search,
    replacement: &str,
    cells: &mut Vec<(usize, CellPos, CellPos)>,
) -> Result<usize, Error> {
    let backup = workbook.clone();
    let stale_before = stale_formulas(workbook);
    let mut session = sheetrs_calc::Session::new();
    let done = (|| {
        let mut visited: HashSet<(String, CellPos)> = HashSet::new();
        let mut changed = 0;
        for (sheet, first, last) in regions {
            let positions: Vec<CellPos> = workbook
                .sheet(sheet)
                .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?
                .cells_in(*first, *last)
                .map(|(pos, _)| pos)
                .collect();
            for pos in positions {
                if !visited.insert((sheet.clone(), pos)) {
                    continue;
                }
                let one = [(sheet.clone(), pos, pos)];
                let edits = collect(workbook, &one, search, replacement, SearchIn::Values)?;
                let before = cells.len();
                changed += apply(workbook, edits, cells)?;
                if cells.len() > before {
                    recalculate_readers(workbook, &mut session, &cells[before..])?;
                }
            }
        }
        Ok(changed)
    })();
    match done {
        Ok(changed) => {
            // What was calculated on the way gave the next cell something to look at, with a
            // clock that is not the one of the calculation that follows; the formulas that were
            // waiting for a calculation wait for it again.
            for (sheet, pos) in stale_before {
                workbook.mark_formula_stale(sheet, pos)?;
            }
            Ok(changed)
        }
        Err(error) => {
            workbook.restore(backup);
            Err(error)
        }
    }
}

/// The formulas of the workbook that wait for a calculation.
fn stale_formulas(workbook: &Workbook) -> Vec<(usize, CellPos)> {
    workbook
        .sheets()
        .enumerate()
        .flat_map(|(index, view)| {
            view.cells_by_column()
                .filter(|(_, cell)| cell.formula.is_some() && cell.stale)
                .map(|(pos, _)| (index, pos))
                .collect::<Vec<_>>()
        })
        .collect()
}

/// Calculates the formulas that read `cells`, and those that read them in turn.
fn recalculate_readers(
    workbook: &mut Workbook,
    session: &mut sheetrs_calc::Session,
    cells: &[(usize, CellPos, CellPos)],
) -> Result<(), Error> {
    let readers = session.formulas_that_read_any(workbook, cells);
    if readers.is_empty() {
        return Ok(());
    }
    for (sheet, pos) in readers {
        workbook.mark_formula_stale(sheet, pos)?;
    }
    let options = sheetrs_calc::Options {
        now: sheetrs_calc::Clock::Fixed(0.0),
        all: false,
    };
    session.recalculate(workbook, options)?;
    Ok(())
}

/// The edits that the replacement makes, found without changing anything.
fn collect(
    workbook: &Workbook,
    regions: &[(String, CellPos, CellPos)],
    search: &Search,
    replacement: &str,
    mode: SearchIn,
) -> Result<Vec<SheetEdits>, Error> {
    let dialect = dialect(workbook);
    let names: Vec<String> = workbook
        .names()
        .iter()
        .map(|name| name.name.clone())
        .collect();
    let name_refs: Vec<&str> = names.iter().map(String::as_str).collect();
    let sheet_refs: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &name_refs,
        sheets: Some(&sheet_refs),
    };
    let mut seen: HashSet<(&str, CellPos)> = HashSet::new();
    let mut sheets: Vec<SheetEdits> = Vec::new();
    for (sheet, first, last) in regions {
        let index = workbook
            .find_sheet_position(sheet)
            .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?;
        let Some(view) = workbook.sheet(sheet) else {
            return Err(Error::NoSuchSheet(sheet.clone()));
        };
        let arrays = view.array_areas();
        let in_array = |pos: CellPos| {
            arrays.iter().any(|(a, b)| {
                (a.row..=b.row).contains(&pos.row) && (a.col..=b.col).contains(&pos.col)
            })
        };
        let mut reader = Reader::new(dialect, context);
        let mut edits: Vec<(CellPos, Edit)> = Vec::new();
        for (pos, cell) in view.cells_in(*first, *last) {
            if in_array(pos) || !seen.insert((sheet.as_str(), pos)) {
                continue;
            }
            let has_formula = cell.formula.is_some();
            let formula_text = match (mode, cell.formula) {
                (SearchIn::Formulas, Some(formula)) => Some(
                    reader
                        .text(&view, pos, formula)
                        .ok_or(Error::SharedFormula)?
                        .0,
                ),
                _ => None,
            };
            let edit = if let Some(text) = formula_text {
                let (prefix, inner) = match body(dialect, &text) {
                    Some(inner) if inner.len() != text.len() => {
                        (&text[..text.len() - inner.len()], inner)
                    }
                    _ => ("", text.as_str()),
                };
                replace_in(inner, replacement, search)
                    .map(|replaced| Edit::Formula(format!("{prefix}{replaced}")))
            } else {
                let shown = match cell.value {
                    ValueRef::Text(text) => text.to_owned(),
                    ValueRef::Number(_) => {
                        let Some(shown) = sheetrs_formula::edit_text(
                            workbook.number_format_of(index, pos),
                            &cell.value,
                            workbook.locale(),
                        ) else {
                            continue;
                        };
                        shown
                    }
                    _ => continue,
                };
                if has_formula && cell.stale {
                    return Err(Error::NotCalculated);
                }
                replace_in(&shown, replacement, search).map(|replaced| Edit::Constant {
                    value: sheetrs_formula::typed_input(
                        &replaced,
                        workbook.locale(),
                        workbook.date_system(),
                        0.0,
                    ),
                    had_formula: has_formula,
                })
            };
            if let Some(edit) = edit {
                edits.push((pos, edit));
            }
        }
        if !edits.is_empty() {
            sheets.push(SheetEdits {
                index,
                has_groups: view.has_shared_groups(),
                edits,
            });
        }
    }
    Ok(sheets)
}

/// The text after the replacement, or `None` when `search` does not match it.
fn replace_in(text: &str, replacement: &str, search: &Search) -> Option<String> {
    let same = |a: char, b: char| {
        a == b || (!search.case_sensitive && a.to_lowercase().eq(b.to_lowercase()))
    };
    let needle: Vec<char> = search.text.chars().collect();
    let chars: Vec<char> = text.chars().collect();
    let at = |start: usize| {
        chars.len() >= start + needle.len()
            && needle
                .iter()
                .enumerate()
                .all(|(offset, n)| same(chars[start + offset], *n))
    };
    match search.matching {
        Matching::Whole => (chars.len() == needle.len() && at(0)).then(|| replacement.to_owned()),
        Matching::Contains => {
            let mut out = String::new();
            let mut start = 0;
            let mut found = false;
            while start < chars.len() {
                if at(start) {
                    out.push_str(replacement);
                    start += needle.len();
                    found = true;
                } else {
                    out.push(chars[start]);
                    start += 1;
                }
            }
            found.then_some(out)
        }
    }
}
