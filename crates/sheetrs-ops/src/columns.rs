//! Hiding and showing columns, in the attributes of the columns of the sheet.

use sheetrs_core::{LineAttrs, LineVisibility, MAX_COLS, Workbook};

use crate::Error;

/// Hides the columns of `runs`, each as its first column and how many follow; the widths and
/// styles that the columns have stay.
pub(crate) fn hide_columns(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
) -> Result<(), Error> {
    set_hidden(workbook, sheet, runs, true)
}

/// Shows the columns of `runs`, each as its first column and how many follow; a column that is
/// not hidden stays as it is.
pub(crate) fn show_columns(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
) -> Result<(), Error> {
    set_hidden(workbook, sheet, runs, false)
}

fn set_hidden(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
    hidden: bool,
) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let mut ranges = Vec::new();
    for (first, count) in runs.iter().filter(|(_, count)| *count > 0) {
        let end = first
            .checked_add(*count)
            .filter(|end| *end <= MAX_COLS)
            .ok_or(Error::SpanBeyondSheet)?;
        ranges.push((*first, end - 1));
    }
    for (first, last) in ranges {
        toggle(workbook, index, first, last, hidden)?;
    }
    Ok(())
}

/// Hides or shows the columns `first..=last`: each stretch that has attributes keeps them with
/// the new state, and, to hide, the columns that have none get attributes of their own.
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
            view.column_attrs()
                .filter(|(low, high, _)| *high >= first && *low <= last)
                .map(|(low, high, attrs)| (low, high, attrs.clone()))
                .collect()
        })
        .unwrap_or_default();
    let pieces = hidden_pieces(existing, first, last, hidden);
    for (low, high, attrs) in pieces {
        workbook.replace_column_attrs(index, low, high, &attrs)?;
    }
    Ok(())
}

/// The stretches of the lines `first..=last` with the attributes they have once hidden or shown:
/// those of `existing`, which are the stretches that have attributes inside them, and, to hide,
/// the lines in between, which get attributes of their own.
pub(crate) fn hidden_pieces(
    existing: Vec<(u32, u32, LineAttrs)>,
    first: u32,
    last: u32,
    hidden: bool,
) -> Vec<(u32, u32, LineAttrs)> {
    let mut pieces = Vec::new();
    let mut next = first;
    for (low, high, attrs) in existing {
        let (low, high) = (low.max(first), high.min(last));
        if hidden && low > next {
            pieces.push((next, low - 1, LineAttrs::default()));
        }
        pieces.push((low, high, attrs));
        next = high + 1;
    }
    if hidden && next <= last {
        pieces.push((next, last, LineAttrs::default()));
    }
    for (_, _, attrs) in &mut pieces {
        attrs.visibility = if hidden {
            attrs.visibility.hidden_by_hand()
        } else {
            LineVisibility::Shown
        };
    }
    pieces
}
