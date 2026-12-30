//! Acting on the references that an expression gives. The kind of each reference decides what an
//! operation does with it, or that it does not take it: `docs/specs/ops/references.md` has the
//! table.

use sheetrs_calc::Session;
use sheetrs_core::Workbook;

use crate::clipboard;
use crate::lines::{self, Axis};
use crate::reference::located;
use crate::{
    Clipboard, Error, NameRef, Reference, arrays, clear, columns, names, rows, sheets, values,
};

/// Whether hiding or showing is done.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Visibility {
    Hide,
    Show,
}

impl Visibility {
    fn name(self) -> &'static str {
        match self {
            Self::Hide => "hide",
            Self::Show => "show",
        }
    }
}

/// The sheet and the axis of some runs of lines.
type Key = (String, Axis);

/// What the references of a line or sheet operation name: the runs of lines of each sheet and
/// axis, in the order each first appears, and the sheets.
struct Named {
    lines: Vec<(Key, Vec<(u32, u32)>)>,
    names: Vec<NameRef>,
    sheets: Vec<String>,
}

/// Confirms that the sheet called `name`, compared exactly, is in `workbook`.
fn exact(workbook: &Workbook, name: &str) -> Result<(), Error> {
    workbook
        .sheet(name)
        .map(|_| ())
        .ok_or_else(|| Error::NoSuchSheet(name.to_owned()))
}

/// Groups `references`, which have to be of the kinds `sheets` and `lines` allow, and whose sheets have
/// to be in `workbook`. Nothing is done: an unsupported kind is refused before anything changes.
fn name(
    workbook: &Workbook,
    references: &[Reference],
    operation: &'static str,
    take_sheets: bool,
    take_names: bool,
) -> Result<Named, Error> {
    let mut named = Named {
        lines: Vec::new(),
        names: Vec::new(),
        sheets: Vec::new(),
    };
    for reference in references {
        let (key, run) = match reference {
            Reference::Rows(found) => {
                exact(workbook, &found.sheet)?;
                (
                    (found.sheet.clone(), Axis::Rows),
                    (found.first, found.count),
                )
            }
            Reference::Columns(found) => {
                exact(workbook, &found.sheet)?;
                (
                    (found.sheet.clone(), Axis::Columns),
                    (found.first, found.count),
                )
            }
            Reference::Sheet(found) if take_sheets => {
                // A sheet is found without regard to case, as the operations on sheets do.
                let lowered = found.sheet.to_lowercase();
                if !workbook
                    .sheets()
                    .any(|view| view.name().to_lowercase() == lowered)
                {
                    return Err(Error::NoSuchSheet(found.sheet.clone()));
                }
                named.sheets.push(found.sheet.clone());
                continue;
            }
            Reference::Name(found) if take_names => {
                named.names.push(found.clone());
                continue;
            }
            other => {
                return Err(Error::UnsupportedReference {
                    operation,
                    kind: other.kind(),
                });
            }
        };
        match named.lines.iter_mut().find(|(found, _)| *found == key) {
            Some((_, runs)) => runs.push(run),
            None => named.lines.push((key, vec![run])),
        }
    }
    Ok(named)
}

/// Moves the notes and the tables of the sheet called `sheet` as the lines `steps` move its cells.
fn move_parts(
    workbook: &mut Workbook,
    sheet: &str,
    axis: Axis,
    steps: &[(bool, u32, u32)],
) -> Result<(), Error> {
    if let Some(index) = workbook.find_sheet_position(sheet) {
        crate::notes::after_lines_changed(workbook, index, axis, steps);
        crate::drawings::after_lines_changed(workbook, index, axis, steps);
        crate::tables::after_lines_changed(workbook, index, axis, steps)?;
    }
    Ok(())
}

/// Deletes what `references` name: the runs of rows and of columns of each sheet at once, as
/// they are before the operation, then the names and then the sheets.
pub(crate) fn delete(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    references: &[Reference],
) -> Result<(), Error> {
    let named = name(workbook, references, "delete", true, true)?;
    let intact = clipboard::pending_cut(workbook, clipboard);
    // The names go before the sheets, since deleting a sheet takes the names scoped to it. What
    // was deleted before a failure stays deleted, so a cut stays followed in either case.
    let deleted = (|| {
        for ((sheet, axis), runs) in &named.lines {
            let deleted = lines::delete_runs(workbook, sheet, *axis, runs)?;
            let steps: Vec<(bool, u32, u32)> = deleted
                .iter()
                .rev()
                .map(|&(first, count)| (false, first, count))
                .collect();
            move_parts(workbook, sheet, *axis, &steps)?;
        }
        for found in &named.names {
            names::delete_name(workbook, clipboard, found)?;
        }
        Ok::<(), Error>(())
    })();
    clipboard::after_lines_changed(workbook, clipboard, intact);
    deleted?;
    for sheet in &named.sheets {
        sheets::delete_sheet(workbook, clipboard, sheet)?;
    }
    Ok(())
}

/// Inserts the lines that the rows and columns references of `references` cover, each before its
/// first line; those of one sheet and axis from the last to the first, so that each names the
/// lines as they were before the operation.
pub(crate) fn insert(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    references: &[Reference],
) -> Result<(), Error> {
    let mut named = name(workbook, references, "insert", false, false)?;
    let intact = clipboard::pending_cut(workbook, clipboard);
    // Each run is checked as it is inserted, so several need the workbook to go back to when a
    // later one is refused.
    let several = named
        .lines
        .iter()
        .map(|(_, runs)| runs.len())
        .sum::<usize>()
        > 1;
    let before = several.then(|| workbook.clone());
    let inserted = (|| {
        for ((sheet, axis), runs) in &mut named.lines {
            runs.sort_unstable_by(|a, b| b.cmp(a));
            for (first, count) in runs.iter() {
                lines::insert_lines(workbook, sheet, *axis, *first, *count)?;
                move_parts(workbook, sheet, *axis, &[(true, *first, *count)])?;
            }
        }
        Ok::<(), Error>(())
    })();
    if let (Err(_), Some(before)) = (&inserted, before) {
        *workbook = before;
    }
    clipboard::after_lines_changed(workbook, clipboard, intact);
    inserted
}

/// Hides or shows what `references` name: rows, columns and sheets. `session` finds the
/// formulas that depend on which rows are hidden.
pub(crate) fn visibility(
    workbook: &mut Workbook,
    references: &[Reference],
    what: Visibility,
    session: &mut Session,
) -> Result<bool, Error> {
    let named = name(workbook, references, what.name(), true, false)?;
    for ((sheet, axis), runs) in &named.lines {
        match (axis, what) {
            (Axis::Rows, Visibility::Hide) => rows::hide_rows_in(workbook, sheet, runs, session)?,
            (Axis::Rows, Visibility::Show) => rows::show_rows_in(workbook, sheet, runs, session)?,
            (Axis::Columns, Visibility::Hide) => columns::hide_columns(workbook, sheet, runs)?,
            (Axis::Columns, Visibility::Show) => columns::show_columns(workbook, sheet, runs)?,
        }
    }
    // Ignored is an operation that changed nothing: a refused sheet does not count as one when
    // the operation changes lines or other sheets.
    let mut changes = !named.lines.is_empty();
    let mut refused = false;
    for sheet in &named.sheets {
        match what {
            Visibility::Hide => {
                let hidden = sheets::hide_sheet(workbook, sheet)?;
                changes |= hidden;
                refused |= !hidden;
            }
            Visibility::Show => {
                sheets::show_sheet(workbook, sheet)?;
                changes = true;
            }
        }
    }
    Ok(changes || !refused)
}

/// Empties the cells that `references` cover, after checking all of them, so that one that
/// fails leaves the workbook holding what it held (its shared formulas may have been written out
/// as the text they stand for, which is the same content).
pub(crate) fn clear(
    workbook: &mut Workbook,
    references: &[Reference],
    notes: bool,
) -> Result<bool, Error> {
    let cleared = arrays::ignore_array_cut(clear_all(workbook, references, notes))?;
    Ok(cleared.is_some())
}

fn clear_all(workbook: &mut Workbook, references: &[Reference], notes: bool) -> Result<(), Error> {
    let prepared = references
        .iter()
        .map(|reference| clear::prepare(workbook, reference))
        .collect::<Result<Vec<_>, _>>()?;
    for one in prepared.into_iter().flatten() {
        clear::run(workbook, one, notes)?;
    }
    Ok(())
}

/// Replaces the formulas of the cells that `references` cover by the values they cache, all as
/// they are before the operation and all checked before any changes. Gives whether any formula
/// became a value, which flags the formulas that read it, and `None` when the conversion is
/// refused.
pub(crate) fn to_values(
    workbook: &mut Workbook,
    references: &[Reference],
    session: &mut Session,
) -> Result<Option<bool>, Error> {
    arrays::ignore_array_cut(convert_all(workbook, references, session))
}

fn convert_all(
    workbook: &mut Workbook,
    references: &[Reference],
    session: &mut Session,
) -> Result<bool, Error> {
    let mut prepared = Vec::new();
    for reference in references {
        if let Some((sheet, first, last)) = located(workbook, reference)? {
            prepared.push(values::prepare(workbook, &sheet, first, last)?);
        }
    }
    let mut converted = false;
    for one in prepared {
        converted |= values::run(workbook, one, session)?;
    }
    Ok(converted)
}
