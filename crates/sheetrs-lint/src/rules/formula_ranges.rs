//! The checks of `PerfectXL` over formula ranges, the strips of cells that hold the same formula in relative
//! notation: a range interrupted by other cells, a range that reads empty cells and a range that reads less than the
//! block of cells next to what it reads.

use sheetrs_core::{CellPos, SheetView, ValueRef, Workbook};

use crate::groups::report_areas;
use crate::ranges::{Formulas, Key, find_key};
use crate::{Config, FormulaCell, Rule, RuleId, Severity, Violation};

fn read_sheet_names(workbook: &Workbook) -> Vec<String> {
    workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect()
}

/// What stands in the place of a formula in a range.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Interruption {
    Formula,
    Empty,
    Data,
}

impl Interruption {
    fn of(view: &SheetView<'_>, pos: CellPos) -> Self {
        match view.get(pos) {
            Some(cell) if cell.formula.is_some() => Self::Formula,
            Some(cell) if !matches!(cell.value, ValueRef::Empty) => Self::Data,
            _ => Self::Empty,
        }
    }

    fn rule(self) -> RuleId {
        match self {
            Self::Formula => "perfectxl/formula-interrupted-by-other-formula",
            Self::Empty => "perfectxl/formula-interrupted-by-empty-cells",
            Self::Data => "perfectxl/formula-interrupted-by-data",
        }
    }

    fn severity(self) -> Severity {
        match self {
            Self::Empty => Severity::Weakness,
            Self::Formula | Self::Data => Severity::Risk,
        }
    }

    fn what(self) -> &'static str {
        match self {
            Self::Formula => "other formulas",
            Self::Empty => "empty cells",
            Self::Data => "data",
        }
    }
}

/// The share of a formula range, from its first to its last formula, that the cells that interrupt it may cover at
/// most, as the denominator of a fraction (one fifth).
const MOST_INTERRUPTED: usize = 5;

/// The ranges of one formula along one line (a column or a row): the indices along the line where the formula is,
/// grouped into ranges whose interruptions cover at most a fifth of the range. Each range is given as its runs of
/// consecutive indices, and only ranges with an interruption are given.
fn join_interrupted(indices: &[u32]) -> Vec<Vec<(u32, u32)>> {
    let mut segments: Vec<(u32, u32)> = Vec::new();
    for index in indices {
        match segments.last_mut() {
            Some((_, last)) if *last + 1 == *index => *last = *index,
            _ => segments.push((*index, *index)),
        }
    }
    let mut found = Vec::new();
    let mut chain: Vec<(u32, u32)> = Vec::new();
    let mut count = 0_usize;
    for segment in segments {
        let length = (segment.1 - segment.0 + 1) as usize;
        if let Some((start, _)) = chain.first() {
            let span = (segment.1 - start + 1) as usize;
            if (span - count - length) * MOST_INTERRUPTED <= span {
                chain.push(segment);
                count += length;
                continue;
            }
            if chain.len() > 1 {
                found.push(std::mem::take(&mut chain));
            }
        }
        chain = vec![segment];
        count = length;
    }
    if chain.len() > 1 {
        found.push(chain);
    }
    found
}

/// `perfectxl/formula-interrupted-by-other-formula`, `perfectxl/formula-interrupted-by-empty-cells` and
/// `perfectxl/formula-interrupted-by-data`: a formula range whose strip is broken by a cell that holds another formula
/// (a risk), nothing (a weakness) or a constant (a risk), when the cells that break it cover a fifth of the range or
/// less. A range runs along a column or a row and is broken only along it; both are read for every formula. An empty
/// cell between the runs of a row that has the formula above it and not below, or below it and not above, is the top
/// or bottom edge of a block of the formula and does not break the row. The breaking cells of one kind that touch are
/// one violation of the sheet, with their box.
#[derive(Default)]
pub struct FormulaInterrupted {
    formulas: Formulas,
}

/// The cells that break a formula range, with the sheet and the kind of each.
type Breaks = Vec<(Interruption, (usize, (CellPos, CellPos)))>;

impl FormulaInterrupted {
    /// Adds to `found` the cells between the runs of `chain`, the runs of the formula `key` along a line; `place` gives
    /// the cell of an index of the line, which is a row when `along_row`.
    fn collect_breaks(
        (sheet, view): (usize, &SheetView<'_>),
        keys: &[(CellPos, Key)],
        key: Key,
        chain: &[(u32, u32)],
        (place, along_row): (impl Fn(u32) -> CellPos, bool),
        found: &mut Breaks,
    ) {
        for pair in chain.windows(2) {
            for index in pair[0].1 + 1..pair[1].0 {
                let pos = place(index);
                let kind = Interruption::of(view, pos);
                if along_row && kind == Interruption::Empty {
                    let above = pos
                        .row
                        .checked_sub(1)
                        .and_then(|row| find_key(keys, CellPos { row, col: pos.col }))
                        == Some(key);
                    let below = find_key(
                        keys,
                        CellPos {
                            row: pos.row + 1,
                            col: pos.col,
                        },
                    ) == Some(key);
                    if above != below {
                        continue;
                    }
                }
                found.push((kind, (sheet, (pos, pos))));
            }
        }
    }
}

impl Rule for FormulaInterrupted {
    fn id(&self) -> RuleId {
        Interruption::Formula.rule()
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, _: &mut Vec<Violation>) {
        self.formulas.start(&read_sheet_names(workbook));
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        self.formulas.record(formula);
    }

    fn finish(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let keys = std::mem::take(&mut self.formulas.keys);
        self.formulas.clear();
        let mut breaks = Breaks::new();
        for ((sheet, view), keys) in workbook.sheets().enumerate().zip(&keys) {
            for along_row in [false, true] {
                let mut lines: Vec<(u32, Key, u32)> = keys
                    .iter()
                    .map(|(pos, key)| {
                        if along_row {
                            (pos.row, *key, pos.col)
                        } else {
                            (pos.col, *key, pos.row)
                        }
                    })
                    .collect();
                lines.sort_unstable();
                for group in lines.chunk_by(|a, b| a.0 == b.0 && a.1 == b.1) {
                    let (line, key) = (group[0].0, group[0].1);
                    let indices: Vec<u32> = group.iter().map(|entry| entry.2).collect();
                    let place = |index| {
                        if along_row {
                            CellPos {
                                row: line,
                                col: index,
                            }
                        } else {
                            CellPos {
                                row: index,
                                col: line,
                            }
                        }
                    };
                    for chain in join_interrupted(&indices) {
                        Self::collect_breaks(
                            (sheet, &view),
                            keys,
                            key,
                            &chain,
                            (place, along_row),
                            &mut breaks,
                        );
                    }
                }
            }
        }
        for kind in [
            Interruption::Formula,
            Interruption::Empty,
            Interruption::Data,
        ] {
            let mut cells: Vec<_> = breaks
                .iter()
                .filter(|(own, _)| *own == kind)
                .map(|(_, cell)| *cell)
                .collect();
            // A hole in a block of one formula breaks both its column and its row.
            cells.sort_unstable();
            cells.dedup();
            report_areas(found, kind.rule(), kind.severity(), &cells, |place| {
                format!(
                    "Formula ranges interrupted by {} in range: {place}",
                    kind.what()
                )
            });
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, Formula, Value};

    use super::*;
    use crate::Linter;

    /// What a cell of the test holds.
    enum Fill {
        Formula(String),
        Number,
        Text,
    }

    /// A cell of the sheet `Data`: its row, its column, what it holds and its style (0 for none).
    type Placed = (u32, u32, Fill, u32);

    fn formula(row: u32, col: u32, text: impl Into<String>) -> Placed {
        (row, col, Fill::Formula(text.into()), 0)
    }

    fn number(row: u32, col: u32) -> Placed {
        (row, col, Fill::Number, 0)
    }

    fn found(cells: &[Placed], rules: &[&str]) -> Vec<(RuleId, Severity, String)> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        for (row, col, fill, style) in cells {
            let pos = CellPos {
                row: *row,
                col: *col,
            };
            let (value, formula) = match fill {
                Fill::Formula(text) => (Value::Number(0.0), Some(Formula::Text(text.clone()))),
                Fill::Number => (Value::Number(1.0), None),
                Fill::Text => (Value::Text("x".into()), None),
            };
            sheet
                .set(
                    pos,
                    &Cell {
                        value,
                        formula,
                        stale: false,
                    },
                )
                .expect("cell");
            if *style != 0 {
                sheet.set_cell_style(pos, *style);
            }
        }
        sheet.finish();
        Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| rules.contains(&violation.rule))
            .map(|violation| {
                (
                    violation.rule,
                    violation.severity,
                    violation.message.clone(),
                )
            })
            .collect()
    }

    const INTERRUPTED: [&str; 3] = [
        "perfectxl/formula-interrupted-by-other-formula",
        "perfectxl/formula-interrupted-by-empty-cells",
        "perfectxl/formula-interrupted-by-data",
    ];

    #[test]
    fn a_column_of_one_formula_is_interrupted_by_a_formula_data_or_an_empty_cell() {
        let mut cells = Vec::new();
        for row in 0..10 {
            for (col, factor) in [(1, 2), (2, 3), (3, 4), (4, 5)] {
                let breaks = match col {
                    1 => row == 5,
                    2 => row == 3,
                    3 => row == 2,
                    _ => (4..7).contains(&row),
                };
                if !breaks {
                    cells.push(formula(row, col, format!("A{}*{factor}", row + 1)));
                }
            }
        }
        cells.push(formula(5, 1, "A6+1"));
        cells.push((3, 2, Fill::Text, 0));
        cells.extend((4..7).map(|row| number(row, 4)));
        assert_eq!(
            found(&cells, &INTERRUPTED),
            [
                (
                    INTERRUPTED[0],
                    Severity::Risk,
                    "Formula ranges interrupted by other formulas in range: B6".to_owned()
                ),
                (
                    INTERRUPTED[1],
                    Severity::Weakness,
                    "Formula ranges interrupted by empty cells in range: D3".to_owned()
                ),
                (
                    INTERRUPTED[2],
                    Severity::Risk,
                    "Formula ranges interrupted by data in range: C4".to_owned()
                ),
            ]
        );
    }

    #[test]
    fn an_empty_cell_on_the_top_edge_of_a_block_is_not_an_interruption_and_holes_that_touch_are_one()
     {
        let holes = [(0, 2), (1, 3), (5, 4), (5, 5), (5, 6)];
        let mut cells = Vec::new();
        for row in 0..10 {
            for col in 1..11 {
                if !holes.contains(&(row, col)) {
                    let left = char::from(b'A' + u8::try_from(col - 1).expect("column"));
                    cells.push(formula(row, col, format!("{left}{}+1", row + 1)));
                }
            }
        }
        let empty = |place: &str| {
            (
                INTERRUPTED[1],
                Severity::Weakness,
                format!("Formula ranges interrupted by empty cells in range: {place}"),
            )
        };
        assert_eq!(found(&cells, &INTERRUPTED), [empty("D2"), empty("E6:G6")]);
    }

    #[test]
    fn runs_are_joined_while_the_cells_between_cover_a_fifth_or_less() {
        assert_eq!(join_interrupted(&[0, 1, 2, 3, 5]), [vec![(0, 3), (5, 5)]]);
        assert_eq!(join_interrupted(&[0, 1, 2, 4]), [vec![(0, 2), (4, 4)]]);
        assert_eq!(join_interrupted(&[0, 1, 3]), Vec::<Vec<(u32, u32)>>::new());
    }
}
