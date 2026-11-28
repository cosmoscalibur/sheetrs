//! Cells that touch one another, as the rules that report a place and not a cell see them.

use std::collections::{BTreeMap, HashSet};

use sheetrs_core::{AxisRef, CellPos, CellRef};

use crate::{RuleId, Scope, Severity, Violation};

/// The first and the last cell of the box that holds each group of `cells` that touch by a side, in the order of
/// the first cell of each group in `cells`.
pub(crate) fn boxes(cells: &[CellPos]) -> Vec<(CellPos, CellPos)> {
    let present: HashSet<CellPos> = cells.iter().copied().collect();
    let mut seen: HashSet<CellPos> = HashSet::new();
    let mut found = Vec::new();
    for start in cells {
        if !seen.insert(*start) {
            continue;
        }
        let (mut first, mut last) = (*start, *start);
        let mut pending = vec![*start];
        while let Some(cell) = pending.pop() {
            first = CellPos {
                row: first.row.min(cell.row),
                col: first.col.min(cell.col),
            };
            last = CellPos {
                row: last.row.max(cell.row),
                col: last.col.max(cell.col),
            };
            let around = [
                cell.row
                    .checked_sub(1)
                    .map(|row| CellPos { row, col: cell.col }),
                cell.row
                    .checked_add(1)
                    .map(|row| CellPos { row, col: cell.col }),
                cell.col
                    .checked_sub(1)
                    .map(|col| CellPos { row: cell.row, col }),
                cell.col
                    .checked_add(1)
                    .map(|col| CellPos { row: cell.row, col }),
            ];
            for next in around.into_iter().flatten() {
                if present.contains(&next) && seen.insert(next) {
                    pending.push(next);
                }
            }
        }
        found.push((first, last));
    }
    found
}

/// A cell as a reference of the sheet, as `B3`.
pub(crate) fn cell_text(cell: CellPos) -> String {
    let axis = |index| AxisRef {
        index,
        absolute: false,
    };
    CellRef {
        row: axis(cell.row),
        col: axis(cell.col),
    }
    .to_a1()
}

/// The place of a box as a reference: `A1` for one cell and `A1:B2` for more.
pub(crate) fn text(first: CellPos, last: CellPos) -> String {
    if first == last {
        cell_text(first)
    } else {
        format!("{}:{}", cell_text(first), cell_text(last))
    }
}

/// Reports, for each sheet, the boxes of the groups of `cells` that touch.
pub(crate) fn report(
    found: &mut Vec<Violation>,
    rule: RuleId,
    severity: Severity,
    cells: &[(usize, CellPos)],
    message: impl Fn(&str) -> String,
) {
    let mut by_sheet: BTreeMap<usize, Vec<CellPos>> = BTreeMap::new();
    for (sheet, pos) in cells {
        by_sheet.entry(*sheet).or_default().push(*pos);
    }
    for (sheet, own) in by_sheet {
        for (first, last) in boxes(&own) {
            found.push(Violation {
                rule,
                scope: Scope::Sheet(sheet),
                severity,
                message: message(&text(first, last)),
            });
        }
    }
}

/// The first and the last cell of the box that holds each group of `areas` (rectangles given by their first and last
/// cell) that overlap or touch by a side, in the order of the first area of each group. The cells of the areas are
/// not enumerated.
pub(crate) fn area_boxes(areas: &[(CellPos, CellPos)]) -> Vec<(CellPos, CellPos)> {
    let touch = |a: &(CellPos, CellPos), b: &(CellPos, CellPos)| {
        let rows_meet =
            a.0.row <= b.1.row.saturating_add(1) && b.0.row <= a.1.row.saturating_add(1);
        let cols_meet =
            a.0.col <= b.1.col.saturating_add(1) && b.0.col <= a.1.col.saturating_add(1);
        let rows_overlap = a.0.row <= b.1.row && b.0.row <= a.1.row;
        let cols_overlap = a.0.col <= b.1.col && b.0.col <= a.1.col;
        (rows_overlap && cols_meet) || (cols_overlap && rows_meet)
    };
    let mut component: Vec<usize> = (0..areas.len()).collect();
    for from in 0..areas.len() {
        for to in 0..from {
            if touch(&areas[from], &areas[to]) {
                let (keep, join) = (component[to], component[from]);
                for entry in &mut component {
                    if *entry == join {
                        *entry = keep;
                    }
                }
            }
        }
    }
    let mut found: Vec<(usize, (CellPos, CellPos))> = Vec::new();
    for (index, area) in areas.iter().enumerate() {
        match found.iter_mut().find(|(id, _)| *id == component[index]) {
            Some((_, (first, last))) => {
                *first = CellPos {
                    row: first.row.min(area.0.row),
                    col: first.col.min(area.0.col),
                };
                *last = CellPos {
                    row: last.row.max(area.1.row),
                    col: last.col.max(area.1.col),
                };
            }
            None => found.push((component[index], *area)),
        }
    }
    found.into_iter().map(|(_, area)| area).collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn at(row: u32, col: u32) -> CellPos {
        CellPos { row, col }
    }

    #[test]
    fn cells_that_touch_by_a_side_are_one_group() {
        let cells = [at(0, 0), at(0, 1), at(1, 1), at(5, 5), at(1, 0)];
        assert_eq!(boxes(&cells), [(at(0, 0), at(1, 1)), (at(5, 5), at(5, 5))]);
    }

    #[test]
    fn a_corner_does_not_join() {
        assert_eq!(
            boxes(&[at(0, 0), at(1, 1)]),
            [(at(0, 0), at(0, 0)), (at(1, 1), at(1, 1))]
        );
    }

    #[test]
    fn areas_that_touch_are_one_box_without_listing_their_cells() {
        let areas = [
            (at(0, 0), at(1, 0)),
            (at(2, 0), at(2, 1)),
            (at(0, 5), at(4_000_000, 16_000)),
            (at(10, 0), at(10, 0)),
        ];
        assert_eq!(
            area_boxes(&areas),
            [
                (at(0, 0), at(2, 1)),
                (at(0, 5), at(4_000_000, 16_000)),
                (at(10, 0), at(10, 0)),
            ]
        );
    }

    #[test]
    fn a_box_is_written_as_a_reference() {
        assert_eq!(text(at(0, 0), at(0, 0)), "A1");
        assert_eq!(text(at(0, 0), at(2, 1)), "A1:B3");
    }
}
