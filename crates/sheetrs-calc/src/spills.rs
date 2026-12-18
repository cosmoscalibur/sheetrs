//! The areas of the arrays of one sheet, indexed so that the questions a calculation asks of each
//! dynamic array (its area, whether a cell is in the spill of another) cost the same however many
//! arrays the sheet has.

use std::collections::{HashMap, HashSet};

use sheetrs_core::{CellPos, FormulaRef, SheetView};

/// The rows that a dynamic array spills over in one column, and the formula that fills them.
struct Span<'a> {
    first: CellPos,
    last_row: u32,
    formula: FormulaRef<'a>,
}

/// The spills of the dynamic arrays of a sheet as they are while the sheet is not written.
pub(crate) struct SpillIndex<'a> {
    dynamic: HashSet<CellPos>,
    areas: HashMap<CellPos, (CellPos, CellPos)>,
    /// By column, the spans ordered by their first row, each with the greatest last row up to it.
    columns: HashMap<u32, Vec<(Span<'a>, u32)>>,
}

/// The areas of the arrays of a sheet by their first cell; of two arrays that start in the same cell, the first one
/// filled.
pub(crate) fn areas_by_first(view: &SheetView<'_>) -> HashMap<CellPos, (CellPos, CellPos)> {
    let mut areas = HashMap::new();
    for (first, last) in view.array_areas() {
        areas.entry(*first).or_insert((*first, *last));
    }
    areas
}

impl<'a> SpillIndex<'a> {
    pub(crate) fn of(view: &SheetView<'a>) -> Self {
        let dynamic: HashSet<CellPos> = view.dynamic_arrays().iter().copied().collect();
        let areas = areas_by_first(view);
        let mut columns: HashMap<u32, Vec<(Span<'a>, u32)>> = HashMap::new();
        for first in view.dynamic_arrays() {
            let Some((_, last)) = areas.get(first) else {
                continue;
            };
            let Some(formula) = view.get(*first).and_then(|cell| cell.formula) else {
                continue;
            };
            for col in first.col..=last.col {
                columns.entry(col).or_default().push((
                    Span {
                        first: *first,
                        last_row: last.row,
                        formula,
                    },
                    0,
                ));
            }
        }
        for spans in columns.values_mut() {
            spans.sort_by_key(|(span, _)| span.first.row);
            let mut reach = 0;
            for (span, greatest) in spans.iter_mut() {
                reach = reach.max(span.last_row);
                *greatest = reach;
            }
        }
        Self {
            dynamic,
            areas,
            columns,
        }
    }

    /// Whether the array that starts at `pos` is dynamic.
    pub(crate) fn is_dynamic(&self, pos: CellPos) -> bool {
        self.dynamic.contains(&pos)
    }

    /// The last cell of the area of the array that starts at `first`.
    pub(crate) fn last_of(&self, first: CellPos) -> Option<CellPos> {
        self.areas.get(&first).map(|(_, last)| *last)
    }

    /// Whether `pos`, which holds `formula`, is a cell of the spill of a dynamic array other than the one
    /// that starts at `pos`, and that array holds the same formula.
    pub(crate) fn is_spilled(&self, pos: CellPos, formula: FormulaRef<'_>) -> bool {
        let Some(spans) = self.columns.get(&pos.col) else {
            return false;
        };
        let reaching = spans.partition_point(|(span, _)| span.first.row <= pos.row);
        spans[..reaching]
            .iter()
            .rev()
            .take_while(|(_, greatest)| *greatest >= pos.row)
            .any(|(span, _)| {
                span.first != pos && span.formula == formula && span.last_row >= pos.row
            })
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::Workbook;

    use super::*;

    fn at(row: u32, col: u32) -> CellPos {
        CellPos { row, col }
    }

    /// `SEQUENCE(3)` filled in A1:A3, A6:B6 and D2.
    fn spilling() -> Workbook {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        for (first, last) in [
            (at(0, 0), at(2, 0)),
            (at(5, 0), at(5, 1)),
            (at(1, 3), at(1, 3)),
        ] {
            sheet.fill_array(first, last, "SEQUENCE(3)").expect("fits");
            sheet.mark_dynamic_array(first);
        }
        sheet.finish();
        workbook
    }

    #[test]
    fn only_the_first_cell_of_a_dynamic_array_is_dynamic() {
        let workbook = spilling();
        let index = SpillIndex::of(&workbook.sheets().next().expect("one sheet"));
        assert!(index.is_dynamic(at(0, 0)));
        assert!(!index.is_dynamic(at(1, 0)));
    }

    #[test]
    fn the_last_cell_of_a_dynamic_array_is_the_one_of_its_extent() {
        let workbook = spilling();
        let index = SpillIndex::of(&workbook.sheets().next().expect("one sheet"));
        assert_eq!(index.last_of(at(5, 0)), Some(at(5, 1)));
    }

    #[test]
    fn the_cells_after_the_first_one_of_a_dynamic_array_are_spilled() {
        let workbook = spilling();
        let view = workbook.sheets().next().expect("one sheet");
        let index = SpillIndex::of(&view);
        let formula = |pos| view.get(pos).and_then(|cell| cell.formula).expect("filled");
        assert!(index.is_spilled(at(1, 0), formula(at(1, 0))));
        assert!(index.is_spilled(at(2, 0), formula(at(2, 0))));
        assert!(index.is_spilled(at(5, 1), formula(at(5, 1))));
    }

    #[test]
    fn the_first_cell_of_a_dynamic_array_is_not_spilled() {
        let workbook = spilling();
        let view = workbook.sheets().next().expect("one sheet");
        let index = SpillIndex::of(&view);
        let formula = |pos| view.get(pos).and_then(|cell| cell.formula).expect("filled");
        assert!(!index.is_spilled(at(0, 0), formula(at(0, 0))));
        assert!(!index.is_spilled(at(1, 3), formula(at(1, 3))));
    }

    #[test]
    fn a_cell_with_the_formula_of_another_array_is_not_spilled_by_it() {
        let workbook = spilling();
        let view = workbook.sheets().next().expect("one sheet");
        let index = SpillIndex::of(&view);
        let formula = |pos| view.get(pos).and_then(|cell| cell.formula).expect("filled");
        assert!(!index.is_spilled(at(3, 0), formula(at(0, 0))));
    }
}
