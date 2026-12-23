//! Formula ranges: the strips of cells of a column or a row that hold the same formula in relative notation (R1C1),
//! as the checks of `PerfectXL` about ranges read them.

use std::collections::HashMap;
use std::hash::{Hash, Hasher};

use sheetrs_core::{AxisRef, CellPos, MAX_COLS, MAX_ROWS};
use sheetrs_formula::ast::{Area, Expr, Function, Kind, Reference};

use crate::FormulaCell;

/// A formula in relative notation, as a hash of its tree: two cells have the same key when their formulas are the
/// same once each relative reference is written as its offset from the cell. The spaces are left out.
pub(crate) type Key = u64;

/// A hasher of the trees of formulas: a rotation and a multiplication per word. The keys come from the workbook and
/// not from an attacker, so the protection of the default hasher buys nothing, and each rule over formula ranges
/// hashes every formula.
#[derive(Default)]
struct KeyHasher(u64);

impl KeyHasher {
    fn add(&mut self, word: u64) {
        self.0 = (self.0.rotate_left(5) ^ word).wrapping_mul(0x51_7c_c1_b7_27_22_0a_95);
    }
}

impl Hasher for KeyHasher {
    fn write(&mut self, bytes: &[u8]) {
        let (words, rest) = bytes.as_chunks::<8>();
        for word in words {
            self.add(u64::from_le_bytes(*word));
        }
        if !rest.is_empty() {
            let mut word = [0; 8];
            word[..rest.len()].copy_from_slice(rest);
            self.add(u64::from_le_bytes(word));
        }
    }

    fn write_u8(&mut self, value: u8) {
        self.add(u64::from(value));
    }

    fn write_u64(&mut self, value: u64) {
        self.add(value);
    }

    fn write_i64(&mut self, value: i64) {
        self.add(value.cast_unsigned());
    }

    fn write_usize(&mut self, value: usize) {
        self.add(value as u64);
    }

    fn finish(&self) -> u64 {
        self.0
    }
}

/// The key of `formula`. A formula that the model does not read is keyed by its text, which is not relative.
pub(crate) fn hash_formula(formula: &FormulaCell<'_>) -> Key {
    let mut hasher = KeyHasher::default();
    if let Some(tree) = formula.tree {
        hash_expr(tree, formula.pos, &mut hasher);
    } else {
        u8::MAX.hash(&mut hasher);
        formula.text.hash(&mut hasher);
    }
    hasher.finish()
}

fn hash_axis(axis: AxisRef, base: u32, hasher: &mut KeyHasher) {
    axis.absolute.hash(hasher);
    if axis.absolute {
        i64::from(axis.index).hash(hasher);
    } else {
        (i64::from(axis.index) - i64::from(base)).hash(hasher);
    }
}

fn hash_reference(reference: &Reference, pos: CellPos, hasher: &mut KeyHasher) {
    if let Some(sheets) = &reference.sheets {
        sheets.first.to_ascii_lowercase().hash(hasher);
        sheets
            .last
            .as_ref()
            .map(|last| last.to_ascii_lowercase())
            .hash(hasher);
    }
    match reference.area {
        Area::Cell(cell) => {
            0_u8.hash(hasher);
            hash_axis(cell.col, pos.col, hasher);
            hash_axis(cell.row, pos.row, hasher);
        }
        Area::Range(from, to) => {
            1_u8.hash(hasher);
            for cell in [from, to] {
                hash_axis(cell.col, pos.col, hasher);
                hash_axis(cell.row, pos.row, hasher);
            }
        }
        Area::Columns(from, to) => {
            2_u8.hash(hasher);
            hash_axis(from, pos.col, hasher);
            hash_axis(to, pos.col, hasher);
        }
        Area::Rows(from, to) => {
            3_u8.hash(hasher);
            hash_axis(from, pos.row, hasher);
            hash_axis(to, pos.row, hasher);
        }
    }
}

fn hash_expr(expression: &Expr, pos: CellPos, hasher: &mut KeyHasher) {
    std::mem::discriminant(&expression.kind).hash(hasher);
    match &expression.kind {
        Kind::Number(number) => number.to_bits().hash(hasher),
        Kind::Text(text) | Kind::Error(text) => text.hash(hasher),
        Kind::Boolean(flag) => flag.hash(hasher),
        Kind::Reference(reference) => hash_reference(reference, pos, hasher),
        Kind::ReferenceError(sheets) => sheets.as_ref().map(|s| &s.first).hash(hasher),
        Kind::Name { text, .. } => text.to_ascii_lowercase().hash(hasher),
        Kind::Call {
            function,
            arguments,
            ..
        } => {
            match function {
                Function::Known(name) | Function::UserDefined(name) | Function::Unknown(name) => {
                    name.to_ascii_uppercase().hash(hasher);
                }
            }
            arguments.len().hash(hasher);
            for argument in arguments {
                hash_expr(&argument.value, pos, hasher);
            }
        }
        Kind::Unary(signs, inner) => {
            signs.len().hash(hasher);
            for sign in signs {
                std::mem::discriminant(&sign.operator).hash(hasher);
            }
            hash_expr(inner, pos, hasher);
        }
        Kind::Percent(inner, signs) => {
            signs.len().hash(hasher);
            hash_expr(inner, pos, hasher);
        }
        Kind::Group(inner, _) => hash_expr(inner, pos, hasher),
        Kind::Chain { first, links } => {
            links.len().hash(hasher);
            hash_expr(first, pos, hasher);
            for link in links {
                std::mem::discriminant(&link.operator).hash(hasher);
                hash_expr(&link.operand, pos, hasher);
            }
        }
        Kind::Array(rows, _) => {
            for row in rows {
                row.len().hash(hasher);
                for (item, _) in row {
                    hash_expr(item, pos, hasher);
                }
            }
        }
        Kind::TableReference { table, specifier } => {
            table.to_ascii_lowercase().hash(hasher);
            specifier.to_ascii_lowercase().hash(hasher);
        }
        Kind::Missing => {}
    }
}

/// An end of a reference in relative notation: an index when it is absolute, an offset from the cell when it is not.
#[derive(Clone, Copy)]
struct Axis {
    absolute: bool,
    value: i64,
}

impl Axis {
    fn of(axis: AxisRef, base: u32) -> Self {
        Self {
            absolute: axis.absolute,
            value: if axis.absolute {
                i64::from(axis.index)
            } else {
                i64::from(axis.index) - i64::from(base)
            },
        }
    }

    fn fixed(index: u32) -> Self {
        Self {
            absolute: true,
            value: i64::from(index),
        }
    }

    fn at(self, base: u32, limit: u32) -> Option<u32> {
        let index = if self.absolute {
            self.value
        } else {
            self.value + i64::from(base)
        };
        u32::try_from(index).ok().filter(|index| *index < limit)
    }
}

/// How a reference was written: one cell, a range of cells, or whole columns or rows.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum Shape {
    Cell,
    Range,
    Lines,
}

/// A reference of a formula in relative notation, with the sheet it reads.
#[derive(Clone, Copy)]
pub(crate) struct Relative {
    /// The sheet by index, or `None` for the sheet of the formula.
    sheet: Option<usize>,
    /// How it was written.
    pub(crate) shape: Shape,
    top: Axis,
    left: Axis,
    bottom: Axis,
    right: Axis,
}

/// A rectangle of a sheet: its sheet, its first cell and its last cell.
pub(crate) type Rect = (usize, CellPos, CellPos);

impl Relative {
    /// The rectangle that the reference reads from the cell `pos` of the sheet `own`, or `None` when it leaves the
    /// sheet.
    pub(crate) fn at(&self, own: usize, pos: CellPos) -> Option<Rect> {
        let (top, bottom) = (
            self.top.at(pos.row, MAX_ROWS)?,
            self.bottom.at(pos.row, MAX_ROWS)?,
        );
        let (left, right) = (
            self.left.at(pos.col, MAX_COLS)?,
            self.right.at(pos.col, MAX_COLS)?,
        );
        Some((
            self.sheet.unwrap_or(own),
            CellPos {
                row: top.min(bottom),
                col: left.min(right),
            },
            CellPos {
                row: top.max(bottom),
                col: left.max(right),
            },
        ))
    }

    /// The rectangle that holds what the reference reads from every cell of `run`: the ends of a reference move with
    /// the cell, so what the first and the last cell read bound it.
    pub(crate) fn over(&self, own: usize, run: &Run) -> Option<Rect> {
        let (sheet, a, b) = self.at(own, run.first)?;
        let (_, c, d) = self.at(own, run.last)?;
        Some((
            sheet,
            CellPos {
                row: a.row.min(c.row),
                col: a.col.min(c.col),
            },
            CellPos {
                row: b.row.max(d.row),
                col: b.col.max(d.col),
            },
        ))
    }
}

/// The references of a formula in relative notation, and whether the formula is a reference and nothing else.
pub(crate) struct Template {
    pub(crate) references: Vec<Relative>,
    pub(crate) only_reference: bool,
}

/// The template of the formula `tree` at `pos`. A reference over several sheets, or to a sheet that the workbook
/// does not have, is left out.
pub(crate) fn build_template(tree: &Expr, pos: CellPos, names: &[String]) -> Template {
    let mut references = Vec::new();
    crate::formulas::walk(tree, &mut |node| {
        let Kind::Reference(reference) = &node.kind else {
            return;
        };
        let sheet = match &reference.sheets {
            None => None,
            Some(sheets) if sheets.last.is_none() => match names
                .iter()
                .position(|name| name.eq_ignore_ascii_case(&sheets.first))
            {
                Some(index) => Some(index),
                None => return,
            },
            Some(_) => return,
        };
        let (shape, top, left, bottom, right) = match reference.area {
            Area::Cell(cell) => {
                let (row, col) = (Axis::of(cell.row, pos.row), Axis::of(cell.col, pos.col));
                (Shape::Cell, row, col, row, col)
            }
            Area::Range(from, to) => (
                Shape::Range,
                Axis::of(from.row, pos.row),
                Axis::of(from.col, pos.col),
                Axis::of(to.row, pos.row),
                Axis::of(to.col, pos.col),
            ),
            Area::Columns(from, to) => (
                Shape::Lines,
                Axis::fixed(0),
                Axis::of(from, pos.col),
                Axis::fixed(MAX_ROWS - 1),
                Axis::of(to, pos.col),
            ),
            Area::Rows(from, to) => (
                Shape::Lines,
                Axis::of(from, pos.row),
                Axis::fixed(0),
                Axis::of(to, pos.row),
                Axis::fixed(MAX_COLS - 1),
            ),
        };
        references.push(Relative {
            sheet,
            shape,
            top,
            left,
            bottom,
            right,
        });
    });
    let mut root = tree;
    while let Kind::Group(inner, _) = &root.kind {
        root = inner;
    }
    Template {
        references,
        only_reference: matches!(root.kind, Kind::Reference(_)),
    }
}

/// A formula range: a strip of a column or a row whose cells hold the same formula, strips of the same rows side by
/// side, or a single cell.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct Run {
    pub(crate) first: CellPos,
    pub(crate) last: CellPos,
    pub(crate) key: Key,
}

/// The formula ranges of a sheet from its formula cells in the order of the rows (`cells`): the strips of a column
/// first, each joined to the strip of the same rows and formula in the column before it, then the strips of a row
/// among the cells that are left, then each cell that is left alone. Each cell is in one range. The ranges come in
/// the order of their first cell.
pub(crate) fn find_runs(cells: &[(CellPos, Key)]) -> Vec<Run> {
    let mut by_column: Vec<usize> = (0..cells.len()).collect();
    by_column.sort_unstable_by_key(|index| (cells[*index].0.col, cells[*index].0.row));
    let mut taken = vec![false; cells.len()];
    let mut found: Vec<Run> = Vec::new();
    // The strip of the column before that a strip of the same rows and formula widens, by its rows and formula.
    let mut beside: HashMap<(u32, u32, Key), usize> = HashMap::new();
    let mut start = 0;
    while start < by_column.len() {
        let (first, key) = cells[by_column[start]];
        let mut end = start + 1;
        while end < by_column.len() {
            let (pos, next) = cells[by_column[end]];
            let (previous, _) = cells[by_column[end - 1]];
            if next != key || pos.col != first.col || pos.row != previous.row + 1 {
                break;
            }
            end += 1;
        }
        if end - start > 1 {
            for index in &by_column[start..end] {
                taken[*index] = true;
            }
            let last = cells[by_column[end - 1]].0;
            match beside.get(&(first.row, last.row, key)) {
                Some(index) if found[*index].last.col + 1 == first.col => {
                    found[*index].last = last;
                }
                _ => {
                    beside.insert((first.row, last.row, key), found.len());
                    found.push(Run { first, last, key });
                }
            }
        }
        start = end;
    }
    let mut start = 0;
    while start < cells.len() {
        if taken[start] {
            start += 1;
            continue;
        }
        let (first, key) = cells[start];
        let mut end = start + 1;
        while end < cells.len()
            && !taken[end]
            && cells[end].1 == key
            && cells[end].0.row == first.row
            && cells[end].0.col == cells[end - 1].0.col + 1
        {
            end += 1;
        }
        found.push(Run {
            first,
            last: cells[end - 1].0,
            key,
        });
        start = end;
    }
    found.sort_unstable_by_key(|run| run.first);
    found
}

/// The key of the formula at `pos`, from the formula cells of a sheet in the order of the rows.
pub(crate) fn find_key(cells: &[(CellPos, Key)], pos: CellPos) -> Option<Key> {
    cells
        .binary_search_by_key(&pos, |(cell, _)| *cell)
        .ok()
        .map(|index| cells[index].1)
}

/// What the rules about formula ranges take from the walk: the key of each formula cell, sheet by sheet in the order
/// of the rows, and the template of each key the first time it is seen.
#[derive(Default)]
pub(crate) struct Formulas {
    names: Vec<String>,
    pub(crate) keys: Vec<Vec<(CellPos, Key)>>,
    pub(crate) templates: HashMap<Key, Template>,
}

impl Formulas {
    /// Starts on a workbook whose sheets are `names`.
    pub(crate) fn start(&mut self, names: Vec<String>) {
        self.keys = vec![Vec::new(); names.len()];
        self.names = names;
        self.templates.clear();
    }

    /// Keeps the key of `formula`, and its template when `templates` is set and the key is new.
    pub(crate) fn record(&mut self, formula: &FormulaCell<'_>, templates: bool) {
        let key = hash_formula(formula);
        self.keys[formula.sheet].push((formula.pos, key));
        if templates && let Some(tree) = formula.tree {
            self.templates
                .entry(key)
                .or_insert_with(|| build_template(tree, formula.pos, &self.names));
        }
    }

    /// Drops what was kept, for another workbook.
    pub(crate) fn clear(&mut self) {
        *self = Self::default();
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::Workbook;

    use super::*;
    use sheetrs_formula::{Context, Dialect, parse};

    fn at(row: u32, col: u32) -> CellPos {
        CellPos { row, col }
    }

    fn key(text: &str, pos: CellPos) -> Key {
        let tree = parse(text, Dialect::Ooxml, Context::default()).expect("formula");
        let workbook = Workbook::new();
        hash_formula(&FormulaCell {
            workbook: &workbook,
            sheet: 0,
            pos,
            origin: pos,
            tree: Some(&tree),
            text,
        })
    }

    #[test]
    fn a_formula_filled_down_keeps_its_key() {
        assert_eq!(key("A1*2", at(0, 1)), key("A2*2", at(1, 1)));
        assert_eq!(key("$A$1*B1", at(0, 2)), key("$A$1*B2", at(1, 2)));
    }

    #[test]
    fn the_spaces_of_a_formula_do_not_change_its_key() {
        assert_eq!(key("A1 * 2", at(0, 1)), key("A1*2", at(0, 1)));
    }

    #[test]
    fn an_absolute_end_that_does_not_move_changes_the_key() {
        assert_ne!(key("$A$1*2", at(0, 1)), key("$A$2*2", at(1, 1)));
    }

    #[test]
    fn another_constant_changes_the_key() {
        assert_ne!(key("A1*2", at(0, 1)), key("A1*3", at(1, 1)));
    }

    #[test]
    fn columns_come_first_and_the_rest_are_rows_or_cells() {
        let cells = [
            (at(0, 0), 1),
            (at(0, 1), 2),
            (at(0, 2), 2),
            (at(0, 4), 4),
            (at(0, 5), 4),
            (at(1, 0), 1),
            (at(1, 4), 4),
            (at(1, 5), 4),
            (at(2, 0), 3),
        ];
        assert_eq!(
            find_runs(&cells),
            [
                Run {
                    first: at(0, 0),
                    last: at(1, 0),
                    key: 1
                },
                Run {
                    first: at(0, 1),
                    last: at(0, 2),
                    key: 2
                },
                Run {
                    first: at(0, 4),
                    last: at(1, 5),
                    key: 4
                },
                Run {
                    first: at(2, 0),
                    last: at(2, 0),
                    key: 3
                },
            ]
        );
    }
}
