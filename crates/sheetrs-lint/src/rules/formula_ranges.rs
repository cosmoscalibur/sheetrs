//! The checks of `PerfectXL` over formula ranges, the strips of cells that hold the same formula in relative
//! notation: a range interrupted by other cells, a range that reads empty cells and a range that reads less than the
//! block of cells next to what it reads.

use std::collections::HashMap;

use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS, SheetView, ValueRef, Workbook};

use crate::groups::{report_areas, text};
use crate::ranges::{Formulas, Key, Rect, Shape, find_key, find_runs};
use crate::{Config, FormulaCell, Rule, RuleId, Scope, Severity, Violation};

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

    fn ids(&self) -> Vec<RuleId> {
        vec![
            "perfectxl/formula-interrupted-by-other-formula",
            "perfectxl/formula-interrupted-by-empty-cells",
            "perfectxl/formula-interrupted-by-data",
        ]
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, _: &mut Vec<Violation>) {
        self.formulas.start(read_sheet_names(workbook));
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        self.formulas.record(formula, false);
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

/// The most empty cells of a rectangle that [`find_empty`] lists: past two, the severity no longer depends on which.
const MOST_LISTED: u64 = 2;

fn is_filled(view: &SheetView<'_>, pos: CellPos) -> bool {
    view.get(pos)
        .is_some_and(|cell| cell.formula.is_some() || !matches!(cell.value, ValueRef::Empty))
}

/// The empty cells of `rect`: how many, and which when they are [`MOST_LISTED`] or fewer. With `trimmed`, the empty
/// cells after the last row and the last column that hold something are not counted, as the end of a range written
/// larger than its data.
fn find_empty(
    views: &[SheetView<'_>],
    (sheet, first, last): Rect,
    trimmed: bool,
) -> (u64, Vec<CellPos>) {
    let view = &views[sheet];
    let (mut filled, mut bottom, mut right) = (0_u64, first.row, first.col);
    for (pos, cell) in view.cells_in(first, last) {
        if cell.formula.is_some() || !matches!(cell.value, ValueRef::Empty) {
            filled += 1;
            bottom = bottom.max(pos.row);
            right = right.max(pos.col);
        }
    }
    let (bottom, right) = if trimmed {
        if filled == 0 {
            return (0, Vec::new());
        }
        (bottom, right)
    } else {
        (last.row, last.col)
    };
    let count = (u64::from(bottom - first.row) + 1) * (u64::from(right - first.col) + 1) - filled;
    if count == 0 || count > MOST_LISTED {
        return (count, Vec::new());
    }
    // The area is at most `MOST_LISTED` cells more than the filled cells that the loop above already walked.
    let mut cells = Vec::new();
    for col in first.col..=right {
        for row in first.row..=bottom {
            let pos = CellPos { row, col };
            if !is_filled(view, pos) {
                cells.push(pos);
            }
        }
    }
    (count, cells)
}

/// The place of `rect` as a reference from the sheet `own`: with the name of its sheet when it is another.
fn write_place(views: &[SheetView<'_>], own: usize, (sheet, first, last): Rect) -> String {
    if sheet == own {
        text(first, last)
    } else {
        format!(
            "{}!{}",
            sheetrs_formula::sheet_name(views[sheet].name()),
            text(first, last)
        )
    }
}

/// `perfectxl/reference-to-empty-cell`: a formula range that reads empty cells. The references of a range are read
/// together: a reference to one cell in a range of a column reads the strip of cells that the range moves it over
/// (`B1` in `A1:A100` reads `B1:B100`), and a range written in the formula is not counted past the last row and column
/// that hold something; a cell read twice counts once. One empty cell is a risk and more are an observation; a
/// formula that is a reference and nothing else is always an observation. The formula cells that touch and have one
/// severity are one violation of the sheet, with their box.
#[derive(Default)]
pub struct ReferenceToEmpty {
    formulas: Formulas,
}

impl Rule for ReferenceToEmpty {
    fn id(&self) -> RuleId {
        "perfectxl/reference-to-empty-cell"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, _: &mut Vec<Violation>) {
        self.formulas.start(read_sheet_names(workbook));
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        self.formulas.record(formula, true);
    }

    fn finish(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let formulas = std::mem::take(&mut self.formulas);
        let views: Vec<SheetView<'_>> = workbook.sheets().collect();
        let mut counted: HashMap<(Rect, bool), (u64, Vec<CellPos>)> = HashMap::new();
        let (mut one, mut several) = (Vec::new(), Vec::new());
        for (sheet, keys) in formulas.keys.iter().enumerate() {
            for run in find_runs(keys) {
                let Some(template) = formulas.templates.get(&run.key) else {
                    continue;
                };
                let mut read: Vec<(Rect, bool)> = Vec::new();
                for reference in &template.references {
                    let Some(rect) = reference.over(sheet, &run) else {
                        continue;
                    };
                    let area = (rect, reference.shape != Shape::Cell);
                    if !read.contains(&area) {
                        read.push(area);
                    }
                }
                let mut distinct: Vec<(usize, CellPos)> = Vec::new();
                let mut many = false;
                for (rect, trimmed) in read {
                    let (count, cells) = counted
                        .entry((rect, trimmed))
                        .or_insert_with(|| find_empty(&views, rect, trimmed));
                    many |= *count > MOST_LISTED;
                    for cell in cells {
                        if !distinct.contains(&(rect.0, *cell)) {
                            distinct.push((rect.0, *cell));
                        }
                    }
                }
                let area = (sheet, (run.first, run.last));
                match (many, distinct.len()) {
                    (false, 0) => {}
                    (false, 1) if !template.only_reference => one.push(area),
                    _ => several.push(area),
                }
            }
        }
        report_areas(found, self.id(), Severity::Risk, &one, |place| {
            format!("Formulas that refer to one empty cell in range: {place}")
        });
        report_areas(found, self.id(), Severity::Observation, &several, |place| {
            format!("Formulas that refer to empty cells in range: {place}")
        });
    }
}

/// What the cells of a reference hold, when they all hold the same: a formula in relative notation, or a constant of
/// one type.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Content {
    Formula(Key),
    Number,
    Text,
    Bool,
    Error,
}

impl Content {
    fn of(
        keys: &[(CellPos, Key)],
        pos: CellPos,
        value: &ValueRef<'_>,
        formula: bool,
    ) -> Option<Self> {
        if formula {
            return find_key(keys, pos).map(Self::Formula);
        }
        match value {
            ValueRef::Empty => None,
            ValueRef::Number(_) => Some(Self::Number),
            ValueRef::Text(_) => Some(Self::Text),
            ValueRef::Bool(_) => Some(Self::Bool),
            ValueRef::Error(_) => Some(Self::Error),
        }
    }
}

/// A run of touching cells of a line (a column or a row) that hold one content, the constants in one style: its first
/// and last index along the line, and the content.
type Segment = (u32, u32, Content);

/// The segments of the column `line` of a sheet, or of the row `line` when `along_row`, in order.
fn split_segments(
    view: &SheetView<'_>,
    keys: &[(CellPos, Key)],
    line: u32,
    along_row: bool,
) -> Vec<Segment> {
    let (first, last) = if along_row {
        (
            CellPos { row: line, col: 0 },
            CellPos {
                row: line,
                col: MAX_COLS - 1,
            },
        )
    } else {
        (
            CellPos { row: 0, col: line },
            CellPos {
                row: MAX_ROWS - 1,
                col: line,
            },
        )
    };
    let mut found: Vec<(u32, u32, Content, Option<u32>)> = Vec::new();
    for (pos, cell) in view.cells_in(first, last) {
        let Some(content) = Content::of(keys, pos, &cell.value, cell.formula.is_some()) else {
            continue;
        };
        let style = match content {
            Content::Formula(_) => None,
            _ => view.style_at(pos),
        };
        let index = if along_row { pos.col } else { pos.row };
        match found.last_mut() {
            Some((_, end, open, own)) if *end + 1 == index && *open == content && *own == style => {
                *end = index;
            }
            _ => found.push((index, index, content, style)),
        }
    }
    found
        .into_iter()
        .map(|(start, end, content, _)| (start, end, content))
        .collect()
}

/// The segments of each line that a run of the rule has read, by sheet, whether the line is a row, and line.
type Lines = HashMap<(usize, bool, u32), Vec<Segment>>;

/// The block that the range `rect` belongs to along its length (its rows when it has as many rows as columns or
/// more, else its columns): the range when every line of it lies in one segment of one content, widened along its
/// length by as much as all those segments go on past it. `None` when the range is mixed or the block is the range.
fn find_block(
    views: &[SheetView<'_>],
    keys: &[Vec<(CellPos, Key)>],
    lines: &mut Lines,
    (sheet, first, last): Rect,
) -> Option<(CellPos, CellPos)> {
    let along_row = last.col - first.col > last.row - first.row;
    let (across, start, end) = if along_row {
        (first.row..=last.row, first.col, last.col)
    } else {
        (first.col..=last.col, first.row, last.row)
    };
    let mut content = None;
    let (mut back, mut on) = (u32::MAX, u32::MAX);
    for line in across {
        let segments = lines
            .entry((sheet, along_row, line))
            .or_insert_with(|| split_segments(&views[sheet], &keys[sheet], line, along_row));
        let &(from, to, here) =
            segments.get(segments.partition_point(|segment| segment.1 < start))?;
        if from > start || to < end || *content.get_or_insert(here) != here {
            return None;
        }
        back = back.min(start - from);
        on = on.min(to - end);
    }
    (back + on > 0).then(|| {
        if along_row {
            (
                CellPos {
                    row: first.row,
                    col: first.col - back,
                },
                CellPos {
                    row: last.row,
                    col: last.col + on,
                },
            )
        } else {
            (
                CellPos {
                    row: first.row - back,
                    col: first.col,
                },
                CellPos {
                    row: last.row + on,
                    col: last.col,
                },
            )
        }
    })
}

/// `perfectxl/longer-cell-reference-expected`: a range written in a formula whose cells all hold one content (the same
/// formula, or constants of one type and, along each line, one style) while the cells next to it along its length
/// hold the same, so that the range looks shorter than the block it belongs to. A range of mixed contents is not
/// looked at, nor a window whose two ends move with the cell. A risk, and a weakness when the range covers less than
/// half of the block. The references of a formula range are read together, as in `perfectxl/reference-to-empty-cell`.
/// One violation of the sheet for each distinct range that a formula range reads.
#[derive(Default)]
pub struct LongerReference {
    formulas: Formulas,
}

impl Rule for LongerReference {
    fn id(&self) -> RuleId {
        "perfectxl/longer-cell-reference-expected"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, _: &mut Vec<Violation>) {
        self.formulas.start(read_sheet_names(workbook));
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        self.formulas.record(formula, true);
    }

    fn finish(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let formulas = std::mem::take(&mut self.formulas);
        let views: Vec<SheetView<'_>> = workbook.sheets().collect();
        let mut blocks: HashMap<Rect, Option<(CellPos, CellPos)>> = HashMap::new();
        let mut lines = Lines::new();
        let size =
            |a: CellPos, b: CellPos| u64::from(b.row - a.row + 1) * u64::from(b.col - a.col + 1);
        for (sheet, keys) in formulas.keys.iter().enumerate() {
            for run in find_runs(keys) {
                let Some(template) = formulas.templates.get(&run.key) else {
                    continue;
                };
                let mut read: Vec<Rect> = Vec::new();
                for reference in &template.references {
                    if reference.shape != Shape::Range {
                        continue;
                    }
                    let (Some(rect), Some(from), Some(to)) = (
                        reference.over(sheet, &run),
                        reference.at(sheet, run.first),
                        reference.at(sheet, run.last),
                    ) else {
                        continue;
                    };
                    // A window whose two ends move with the cell is a choice of how much to read, not a range that
                    // stops short.
                    let window = from.1 != to.1 && from.2 != to.2;
                    if rect.1 == rect.2 || window || read.contains(&rect) {
                        continue;
                    }
                    read.push(rect);
                }
                for rect in read {
                    let (at, first, last) = rect;
                    let Some((start, end)) = *blocks
                        .entry(rect)
                        .or_insert_with(|| find_block(&views, &formulas.keys, &mut lines, rect))
                    else {
                        continue;
                    };
                    found.push(Violation {
                        rule: self.id(),
                        scope: Scope::Range(sheet, run.first, run.last),
                        severity: if size(first, last) * 2 < size(start, end) {
                            Severity::Weakness
                        } else {
                            Severity::Risk
                        },
                        message: format!(
                            "The formulas in {} read {}, and the cells next to them that hold the same run on over {}",
                            text(run.first, run.last),
                            write_place(&views, sheet, rect),
                            write_place(&views, sheet, (at, start, end))
                        ),
                    });
                }
            }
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
    fn a_formula_that_reads_one_empty_cell_is_a_risk_and_one_that_is_a_reference_an_observation() {
        let rule = "perfectxl/reference-to-empty-cell";
        let mut cells = vec![
            formula(0, 0, "B1"),
            formula(2, 0, "C1*2"),
            formula(4, 0, "SUM(F1:F10)"),
            formula(6, 0, "SUM(G1:G10)"),
            formula(8, 0, "SUM(H1:H10)"),
            formula(22, 0, "D1+D1"),
            formula(24, 0, "SUM(G1:G5)+G3"),
        ];
        cells.extend((0..5).map(|row| number(row, 5)));
        cells.extend((0..10).filter(|row| *row != 2).map(|row| number(row, 6)));
        cells.extend((0..10).filter(|row| row % 3 != 1).map(|row| number(row, 7)));
        for row in 10..20 {
            cells.push(formula(row, 0, format!("E{}*2", row + 1)));
            if row != 15 {
                cells.push(number(row, 4));
            }
        }
        let one = |place: &str| {
            (
                rule,
                Severity::Risk,
                format!("Formulas that refer to one empty cell in range: {place}"),
            )
        };
        let several = |place: &str| {
            (
                rule,
                Severity::Observation,
                format!("Formulas that refer to empty cells in range: {place}"),
            )
        };
        assert_eq!(
            found(&cells, &[rule]),
            [
                one("A3"),
                one("A7"),
                one("A11:A20"),
                one("A23"),
                one("A25"),
                several("A1"),
                several("A9"),
            ]
        );
    }

    #[test]
    fn a_range_shorter_than_its_block_is_a_risk_and_under_half_a_weakness() {
        let rule = "perfectxl/longer-cell-reference-expected";
        let mut cells: Vec<Placed> = (0..10).map(|row| number(row, 1)).collect();
        cells.extend((0..10).map(|row| match row {
            4 => (row, 2, Fill::Text, 0),
            _ => number(row, 2),
        }));
        cells.extend((0..10).map(|row| (row, 4, Fill::Number, if row < 6 { 0 } else { 7 })));
        cells.extend([
            formula(0, 6, "SUM(B1:B8)/COUNT(B1:B8)"),
            formula(2, 6, "SUM(B1:B3)"),
            formula(4, 6, "SUM(B1:B10)"),
            formula(6, 6, "SUM(C1:C4)"),
            formula(8, 6, "SUM(C1:C6)"),
            formula(10, 6, "SUM(E1:E6)"),
        ]);
        let over = "and the cells next to them that hold the same run on over B1:B10";
        assert_eq!(
            found(&cells, &[rule]),
            [
                (
                    rule,
                    Severity::Risk,
                    format!("The formulas in G1 read B1:B8, {over}")
                ),
                (
                    rule,
                    Severity::Weakness,
                    format!("The formulas in G3 read B1:B3, {over}")
                ),
            ]
        );
    }

    #[test]
    fn a_running_total_reads_its_whole_column_together() {
        let rule = "perfectxl/longer-cell-reference-expected";
        let mut cells: Vec<Placed> = (0..10).map(|row| number(row, 1)).collect();
        cells.extend((0..10).map(|row| formula(row, 2, format!("SUM($B$1:B{})", row + 1))));
        assert_eq!(found(&cells, &[rule]), []);
    }

    #[test]
    fn a_window_is_not_looked_at() {
        let rule = "perfectxl/longer-cell-reference-expected";
        let mut cells: Vec<Placed> = (0..10).map(|row| number(row, 1)).collect();
        cells.extend(
            (0..8).map(|row| formula(row, 3, format!("AVERAGE(B{}:B{})", row + 1, row + 2))),
        );
        assert_eq!(found(&cells, &[rule]), []);
    }

    #[test]
    fn runs_are_joined_while_the_cells_between_cover_a_fifth_or_less() {
        assert_eq!(join_interrupted(&[0, 1, 2, 3, 5]), [vec![(0, 3), (5, 5)]]);
        assert_eq!(join_interrupted(&[0, 1, 2, 4]), [vec![(0, 2), (4, 4)]]);
        assert_eq!(join_interrupted(&[0, 1, 3]), Vec::<Vec<(u32, u32)>>::new());
    }
}
