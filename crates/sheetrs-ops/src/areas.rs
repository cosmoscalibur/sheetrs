//! The areas of a multiple selection, as `LibreOffice` reads them: the cells the rectangles mark,
//! cut into the fewest rectangles, and how those rectangles join into one block.

use sheetrs_core::CellPos;

use crate::AreasFault;

/// A rectangle of cells: the first and the last, both in it.
pub(crate) type Rectangle = (CellPos, CellPos);

/// How the areas of a selection lie in the block that the clipboard holds.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Layout {
    /// One rectangle: an ordinary copy.
    Single(Rectangle),
    /// Areas that cover the same rows, side by side in the order of their columns.
    Beside(Vec<Rectangle>),
    /// Areas that cover the same columns, one under the other in the order of their rows.
    Below(Vec<Rectangle>),
}

/// A piece of the cells that are covered: the columns from the first to the last, and the runs of
/// rows, each from its first to its last row, that cover them.
type Piece = (u32, u32, Vec<(u32, u32)>);

/// The cells that `rectangles` cover, as disjoint rectangles: cells that are covered twice count
/// once, and rectangles that touch join. Sorted by their first column and then by their first row.
pub(crate) fn union(rectangles: &[Rectangle]) -> Vec<Rectangle> {
    let mut cuts: Vec<u32> = rectangles
        .iter()
        .flat_map(|(first, last)| [first.col, last.col + 1])
        .collect();
    cuts.sort_unstable();
    cuts.dedup();
    // The columns between two cuts are covered by the same rectangles.
    let mut pieces: Vec<Piece> = Vec::new();
    for pair in cuts.windows(2) {
        let (from, to) = (pair[0], pair[1] - 1);
        let mut rows: Vec<(u32, u32)> = rectangles
            .iter()
            .filter(|(first, last)| first.col <= from && to <= last.col)
            .map(|(first, last)| (first.row, last.row))
            .collect();
        if rows.is_empty() {
            continue;
        }
        rows.sort_unstable();
        let mut joined: Vec<(u32, u32)> = Vec::new();
        for (low, high) in rows {
            match joined.last_mut() {
                Some((_, last)) if low <= last.saturating_add(1) => *last = (*last).max(high),
                _ => joined.push((low, high)),
            }
        }
        match pieces.last_mut() {
            Some((_, end, runs)) if *end + 1 == from && *runs == joined => *end = to,
            _ => pieces.push((from, to, joined)),
        }
    }
    pieces
        .into_iter()
        .flat_map(|(from, to, runs)| {
            runs.into_iter().map(move |(low, high)| {
                (
                    CellPos {
                        row: low,
                        col: from,
                    },
                    CellPos { row: high, col: to },
                )
            })
        })
        .collect()
}

/// How the cells of `rectangles` lie in one block, or why they cannot.
///
/// # Errors
///
/// [`AreasFault::Misaligned`] when there are several areas and they neither cover the same rows
/// nor the same columns.
pub(crate) fn layout(rectangles: &[Rectangle]) -> Result<Option<Layout>, AreasFault> {
    let mut areas = union(rectangles);
    match areas.len() {
        0 => return Ok(None),
        1 => return Ok(Some(Layout::Single(areas[0]))),
        _ => {}
    }
    let (first, last) = areas[0];
    if areas
        .iter()
        .all(|(a, b)| a.row == first.row && b.row == last.row)
    {
        areas.sort_unstable_by_key(|(a, _)| a.col);
        return Ok(Some(Layout::Beside(areas)));
    }
    if areas
        .iter()
        .all(|(a, b)| a.col == first.col && b.col == last.col)
    {
        areas.sort_unstable_by_key(|(a, _)| a.row);
        return Ok(Some(Layout::Below(areas)));
    }
    Err(AreasFault::Misaligned)
}
