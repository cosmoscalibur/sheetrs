//! The widths of the columns and the heights of the rows that a copy of whole columns or whole
//! rows takes with it, as the office carries them: the size of each line and whether it was set by
//! hand. A copy of cells carries none, and a cut leaves the sizes where it found them.

use sheetrs_core::{CellPos, LineAttrs, MAX_COLS, MAX_ROWS, SheetView, Size, Workbook};

use crate::Error;

/// A run of lines, counted from the first line copied (`first` and `last`), with the size they had
/// and whether it was set by hand. Only the runs that have a size are kept: the visibility of a line
/// is not carried.
#[derive(Debug, Clone)]
struct Run {
    first: u32,
    last: u32,
    size: Option<Size>,
    custom: bool,
}

/// The sizes of the lines that a copy took: the columns when it took every row of them, the rows
/// when it took every column of them.
#[derive(Debug, Clone, Default)]
pub(crate) struct Sizes {
    columns: Option<Vec<Run>>,
    rows: Option<Vec<Run>>,
}

#[derive(Clone, Copy)]
enum Axis {
    Columns,
    Rows,
}

impl Axis {
    fn last(self) -> u32 {
        match self {
            Self::Columns => MAX_COLS - 1,
            Self::Rows => MAX_ROWS - 1,
        }
    }

    /// The runs of the lines of the sheet that have attributes and touch `first..=last`.
    fn runs(self, view: &SheetView<'_>, first: u32, last: u32) -> Vec<(u32, u32, LineAttrs)> {
        let touching = |(low, high): &(u32, u32)| *high >= first && *low <= last;
        match self {
            Self::Columns => view
                .column_attrs()
                .filter(|(low, high, _)| touching(&(*low, *high)))
                .map(|(low, high, attrs)| (low, high, attrs.clone()))
                .collect(),
            Self::Rows => view
                .row_attrs_between(first, last)
                .map(|(low, high, attrs)| (low, high, attrs.clone()))
                .collect(),
        }
    }

    fn replace(
        self,
        workbook: &mut Workbook,
        sheet: usize,
        (first, last): (u32, u32),
        attrs: &LineAttrs,
    ) -> Result<(), Error> {
        match self {
            Self::Columns => workbook.replace_column_attrs(sheet, first, last, attrs)?,
            Self::Rows => workbook.replace_row_attrs(sheet, first, last, attrs)?,
        }
        Ok(())
    }
}

/// The sizes of the lines of the rectangle from `first` to `last` when it is made of whole lines.
pub(crate) fn taken(view: &SheetView<'_>, first: CellPos, last: CellPos) -> Sizes {
    let runs =
        |axis: Axis, (low, high): (u32, u32)| sized_runs(axis.runs(view, low, high), low, high);
    Sizes {
        columns: (first.row == 0 && last.row == Axis::Rows.last())
            .then(|| runs(Axis::Columns, (first.col, last.col))),
        rows: (first.col == 0 && last.col == Axis::Columns.last())
            .then(|| runs(Axis::Rows, (first.row, last.row))),
    }
}

/// The runs of `attrs` inside `low..=high` that have a size, counted from `low`.
fn sized_runs(attrs: Vec<(u32, u32, LineAttrs)>, low: u32, high: u32) -> Vec<Run> {
    attrs
        .into_iter()
        .filter(|(_, _, attrs)| attrs.size.is_some())
        .map(|(from, to, attrs)| Run {
            first: from.max(low) - low,
            last: to.min(high) - low,
            size: attrs.size,
            custom: attrs.custom,
        })
        .collect()
}

/// Gives the lines that start at `corner` in the sheet `dest` the sizes that `sizes` holds: every
/// line of the span has the size of the copied one, the default size when that had none.
pub(crate) fn put(
    workbook: &mut Workbook,
    dest: usize,
    corner: CellPos,
    (width, height): (u32, u32),
    sizes: &Sizes,
) -> Result<(), Error> {
    if let Some(runs) = &sizes.columns {
        put_axis(workbook, dest, Axis::Columns, (corner.col, width), runs)?;
    }
    if let Some(runs) = &sizes.rows {
        put_axis(workbook, dest, Axis::Rows, (corner.row, height), runs)?;
    }
    Ok(())
}

fn put_axis(
    workbook: &mut Workbook,
    dest: usize,
    axis: Axis,
    (start, count): (u32, u32),
    runs: &[Run],
) -> Result<(), Error> {
    let end = start + count - 1;
    let existing = runs_at(workbook, dest, axis, (start, end))?;
    // The lines of the span lose the size they had, and keep every other attribute.
    for (low, high, attrs) in &existing {
        let kept = LineAttrs {
            size: None,
            custom: false,
            ..attrs.clone()
        };
        axis.replace(workbook, dest, (*low.max(&start), *high.min(&end)), &kept)?;
    }
    for run in runs {
        let (low, high) = (start + run.first, (start + run.last).min(end));
        let mut next = low;
        while next <= high {
            // The attributes at `next`, and where they stop.
            let found = runs_at(workbook, dest, axis, (next, next))?
                .into_iter()
                .next();
            let (stop, base) = match found {
                Some((_, run_high, attrs)) => (run_high, attrs),
                None => (next, LineAttrs::default()),
            };
            let stop = stop.min(high);
            let attrs = LineAttrs {
                size: run.size,
                custom: run.custom,
                ..base
            };
            axis.replace(workbook, dest, (next, stop), &attrs)?;
            next = stop + 1;
        }
    }
    Ok(())
}

/// The runs of the lines that have attributes, in the sheet at index `dest`, that touch `first..=last`.
fn runs_at(
    workbook: &Workbook,
    dest: usize,
    axis: Axis,
    (first, last): (u32, u32),
) -> Result<Vec<(u32, u32, LineAttrs)>, Error> {
    let view = workbook
        .sheets()
        .nth(dest)
        .ok_or_else(|| Error::NoSuchSheet(dest.to_string()))?;
    Ok(axis.runs(&view, first, last))
}
