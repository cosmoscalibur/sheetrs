//! Replacing a text in the cells that some references cover.

use std::collections::HashSet;

use sheetrs_core::{CellPos, Value, ValueRef, Workbook};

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
    let mut changed = 0;
    let mut cells: Vec<(usize, CellPos, CellPos)> = Vec::new();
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
    // The formulas that read a cell that changed calculate again, and no others.
    for (sheet, pos) in sheetrs_calc::Session::new().formulas_that_read_any(workbook, &cells) {
        workbook.mark_formula_stale(sheet, pos)?;
    }
    Ok(changed)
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
        let mut reader = Reader::new(dialect, &name_refs);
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
                    value: typed(&replaced),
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

/// The value that typing `text` into a cell with the default format gives: a plain decimal number
/// is a number (`inf` and `nan` are text), nothing is an empty cell and the rest is text.
fn typed(text: &str) -> Value {
    if text.is_empty() {
        return Value::Empty;
    }
    let trimmed = text.trim();
    let plain = trimmed
        .chars()
        .all(|c| c.is_ascii_digit() || matches!(c, '.' | 'e' | 'E' | '+' | '-'));
    match trimmed.parse::<f64>() {
        Ok(number) if plain && number.is_finite() => Value::Number(number + 0.0),
        _ => Value::Text(text.into()),
    }
}
