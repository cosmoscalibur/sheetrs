//! A set of cells as the union of rectangles, for asking whether a cell is in it.

use std::collections::BTreeMap;

use sheetrs_core::CellPos;

/// A rectangle wider than this many columns is kept as a rectangle and not column by column.
const NARROW: u32 = 64;

#[derive(Debug, Default, Clone)]
struct SheetCells {
    /// Merged intervals of rows by column, for the narrow rectangles.
    columns: BTreeMap<u32, Vec<(u32, u32)>>,
    /// Rows and columns of the wide rectangles.
    wide: Vec<((u32, u32), (u32, u32))>,
    /// Whether the sheet stays even with no cell in it.
    pinned: bool,
}

/// The union of rectangles of cells, by sheet.
#[derive(Debug, Default, Clone)]
pub struct CellSet {
    sheets: Vec<SheetCells>,
}

impl CellSet {
    /// An empty set.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Adds the rectangle of `rows` and `columns` (first and last of each) in the sheets from
    /// `sheets.0` to `sheets.1`.
    pub fn add(&mut self, sheets: (usize, usize), rows: (u32, u32), columns: (u32, u32)) {
        if self.sheets.len() <= sheets.1 {
            self.sheets.resize_with(sheets.1 + 1, SheetCells::default);
        }
        for sheet in &mut self.sheets[sheets.0..=sheets.1] {
            if columns.1 - columns.0 >= NARROW {
                sheet.wide.push((rows, columns));
            } else {
                for column in columns.0..=columns.1 {
                    sheet.columns.entry(column).or_default().push(rows);
                }
            }
        }
    }

    /// Makes the sheets from the first to `last` stay, whether a cell of them is in the set or not.
    pub fn pin_through(&mut self, last: usize) {
        if self.sheets.len() <= last {
            self.sheets.resize_with(last + 1, SheetCells::default);
        }
        for sheet in &mut self.sheets[..=last] {
            sheet.pinned = true;
        }
    }

    /// Whether the sheet has a rectangle in the set or is pinned.
    #[must_use]
    pub fn uses(&self, sheet: usize) -> bool {
        self.sheets.get(sheet).is_some_and(|cells| {
            cells.pinned || !cells.columns.is_empty() || !cells.wide.is_empty()
        })
    }

    /// Merges the intervals added so far, so that a query is a search.
    pub fn seal(&mut self) {
        for sheet in &mut self.sheets {
            for intervals in sheet.columns.values_mut() {
                intervals.sort_unstable();
                let mut merged: Vec<(u32, u32)> = Vec::with_capacity(intervals.len());
                for &(first, last) in intervals.iter() {
                    match merged.last_mut() {
                        Some(previous) if first <= previous.1.saturating_add(1) => {
                            previous.1 = previous.1.max(last);
                        }
                        _ => merged.push((first, last)),
                    }
                }
                *intervals = merged;
            }
        }
    }

    /// Whether the cell is in the set. The set has to be sealed.
    #[must_use]
    pub fn contains(&self, sheet: usize, pos: CellPos) -> bool {
        let Some(cells) = self.sheets.get(sheet) else {
            return false;
        };
        if let Some(intervals) = cells.columns.get(&pos.col) {
            let after = intervals.partition_point(|(first, _)| *first <= pos.row);
            if after > 0 && intervals[after - 1].1 >= pos.row {
                return true;
            }
        }
        cells.wide.iter().any(|(rows, columns)| {
            (rows.0..=rows.1).contains(&pos.row) && (columns.0..=columns.1).contains(&pos.col)
        })
    }

    /// Whether some cell from `first` to `last` of the sheet is in the set. The set has to be
    /// sealed.
    #[must_use]
    pub fn touches(&self, sheet: usize, first: CellPos, last: CellPos) -> bool {
        let Some(cells) = self.sheets.get(sheet) else {
            return false;
        };
        let overlaps = |rows: (u32, u32)| rows.0 <= last.row && first.row <= rows.1;
        cells
            .columns
            .range(first.col..=last.col)
            .any(|(_, intervals)| intervals.iter().any(|rows| overlaps(*rows)))
            || cells.wide.iter().any(|(rows, columns)| {
                overlaps(*rows) && columns.0 <= last.col && first.col <= columns.1
            })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn at(row: u32, col: u32) -> CellPos {
        CellPos { row, col }
    }

    /// The set of the rectangles of the test, merged: rows 0 to 4 of the columns 1 and 2 and rows 5 to 9 of the
    /// column 1 in the sheet 0, and the columns 0 to 200 of the row 0 in the sheet 1.
    fn merged() -> CellSet {
        let mut set = CellSet::new();
        set.add((0, 0), (0, 4), (1, 2));
        set.add((0, 0), (5, 9), (1, 1));
        set.add((1, 1), (0, 0), (0, 200));
        set.seal();
        set
    }

    #[test]
    fn rectangles_added_to_a_set_hold_each_cell_of_their_union() {
        let set = merged();
        assert!(set.contains(0, at(7, 1)));
        assert!(set.contains(0, at(3, 2)));
        assert!(set.contains(1, at(0, 150)));
    }

    #[test]
    fn rectangles_added_to_a_set_hold_no_cell_outside_their_union() {
        let set = merged();
        assert!(!set.contains(0, at(7, 2)));
        assert!(!set.contains(0, at(10, 1)));
        assert!(!set.contains(1, at(1, 150)));
    }

    #[test]
    fn a_range_touches_a_set_that_has_a_cell_in_it() {
        let set = merged();
        assert!(set.touches(0, at(8, 0), at(20, 1)));
        assert!(set.touches(1, at(0, 100), at(5, 300)));
    }

    #[test]
    fn a_range_does_not_touch_a_set_that_has_no_cell_in_it() {
        assert!(!merged().touches(0, at(8, 2), at(20, 3)));
    }

    #[test]
    fn a_sheet_without_rectangles_has_no_cell_in_the_set() {
        assert!(!merged().contains(2, at(0, 0)));
    }
}
