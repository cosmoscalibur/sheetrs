//! Hiding and showing rows, in the attributes of the rows of the sheet, and the formulas that
//! depend on which rows are hidden.

use sheetrs_calc::Session;
use sheetrs_core::{LineAttrs, LineVisibility, MAX_ROWS, Workbook};

use crate::Error;
use crate::columns::hidden_pieces;

/// Hides the rows of `runs`, each as its first row and how many follow; the heights and other
/// attributes that the rows have stay.
pub(crate) fn hide_rows(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
) -> Result<(), Error> {
    hide_rows_in(workbook, sheet, runs, &mut Session::new())
}

/// Like [`hide_rows`], finding the formulas that depend on hidden rows through `session`.
pub(crate) fn hide_rows_in(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
    session: &mut Session,
) -> Result<(), Error> {
    set_hidden(workbook, sheet, runs, true, session)
}

/// Shows the rows of `runs`, each as its first row and how many follow; a row that is not hidden
/// stays as it is.
pub(crate) fn show_rows(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
) -> Result<(), Error> {
    show_rows_in(workbook, sheet, runs, &mut Session::new())
}

/// Like [`show_rows`], finding the formulas that depend on hidden rows through `session`.
pub(crate) fn show_rows_in(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
    session: &mut Session,
) -> Result<(), Error> {
    set_hidden(workbook, sheet, runs, false, session)
}

fn set_hidden(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
    hidden: bool,
    session: &mut Session,
) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let mut ranges = Vec::new();
    for (first, count) in runs.iter().filter(|(_, count)| *count > 0) {
        let end = first
            .checked_add(*count)
            .filter(|end| *end <= MAX_ROWS)
            .ok_or(Error::SpanBeyondSheet)?;
        ranges.push((*first, end - 1));
    }
    let before = (
        runs_with(workbook, index, LineVisibility::Hidden),
        runs_with(workbook, index, LineVisibility::Filtered),
    );
    for (first, last) in ranges {
        toggle(workbook, index, first, last, hidden)?;
    }
    let dependents = session.formulas_that_read_rows(
        workbook,
        runs_with(workbook, index, LineVisibility::Hidden) != before.0,
        runs_with(workbook, index, LineVisibility::Filtered) != before.1,
    );
    for (sheet, pos) in dependents {
        workbook.mark_formula_stale(sheet, pos)?;
    }
    Ok(())
}

/// The rows of the sheet at `index` that have the visibility `visibility`, as runs of
/// consecutive rows, first and last.
fn runs_with(workbook: &Workbook, index: usize, visibility: LineVisibility) -> Vec<(u32, u32)> {
    let mut runs: Vec<(u32, u32)> = Vec::new();
    for (first, last, _) in workbook
        .sheets()
        .nth(index)
        .into_iter()
        .flat_map(|view| view.row_attrs())
        .filter(|(_, _, attrs)| attrs.visibility == visibility)
    {
        match runs.last_mut() {
            Some((_, end)) if end.checked_add(1) == Some(first) => *end = last,
            _ => runs.push((first, last)),
        }
    }
    runs
}

/// Hides or shows the rows `first..=last`: each stretch that has attributes keeps them with the
/// new state, and, to hide, the rows that have none get attributes of their own.
fn toggle(
    workbook: &mut Workbook,
    index: usize,
    first: u32,
    last: u32,
    hidden: bool,
) -> Result<(), Error> {
    let existing: Vec<(u32, u32, LineAttrs)> = workbook
        .sheets()
        .nth(index)
        .map(|view| {
            view.row_attrs()
                .filter(|(low, high, _)| *high >= first && *low <= last)
                .map(|(low, high, attrs)| (low, high, attrs.clone()))
                .collect()
        })
        .unwrap_or_default();
    let pieces = hidden_pieces(existing, first, last, hidden);
    for (low, high, attrs) in pieces {
        workbook.replace_row_attrs(index, low, high, &attrs)?;
    }
    Ok(())
}
