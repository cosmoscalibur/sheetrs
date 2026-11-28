//! Cells that touch one another, as the rules that report a place and not a cell see them.

use std::collections::HashSet;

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
                Some(CellPos {
                    row: cell.row + 1,
                    col: cell.col,
                }),
                cell.col
                    .checked_sub(1)
                    .map(|col| CellPos { row: cell.row, col }),
                Some(CellPos {
                    row: cell.row,
                    col: cell.col + 1,
                }),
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
    let mut sheets: Vec<usize> = cells.iter().map(|(sheet, _)| *sheet).collect();
    sheets.dedup();
    sheets.sort_unstable();
    sheets.dedup();
    for sheet in sheets {
        let own: Vec<CellPos> = cells
            .iter()
            .filter(|(of, _)| *of == sheet)
            .map(|(_, pos)| *pos)
            .collect();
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
    fn a_box_is_written_as_a_reference() {
        assert_eq!(text(at(0, 0), at(0, 0)), "A1");
        assert_eq!(text(at(0, 0), at(2, 1)), "A1:B3");
    }
}
