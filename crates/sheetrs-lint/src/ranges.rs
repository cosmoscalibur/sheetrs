//! Formula ranges: the strips of cells of a column or a row that hold the same formula in relative notation (R1C1),
//! as the checks of `PerfectXL` about ranges read them.

use std::hash::{Hash, Hasher};

use sheetrs_core::{AxisRef, CellPos};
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
        Kind::Unary(operator, inner) => {
            std::mem::discriminant(operator).hash(hasher);
            hash_expr(inner, pos, hasher);
        }
        Kind::Percent(inner, _) | Kind::Group(inner, _) => hash_expr(inner, pos, hasher),
        Kind::Binary {
            left,
            operator,
            right,
            ..
        } => {
            std::mem::discriminant(operator).hash(hasher);
            hash_expr(left, pos, hasher);
            hash_expr(right, pos, hasher);
        }
        Kind::Array(rows, _) => {
            for row in rows {
                row.len().hash(hasher);
                for (item, _) in row {
                    hash_expr(item, pos, hasher);
                }
            }
        }
        Kind::Missing => {}
    }
}

/// The key of the formula at `pos`, from the formula cells of a sheet in the order of the rows.
pub(crate) fn find_key(cells: &[(CellPos, Key)], pos: CellPos) -> Option<Key> {
    cells
        .binary_search_by_key(&pos, |(cell, _)| *cell)
        .ok()
        .map(|index| cells[index].1)
}

/// What the rules about formula ranges take from the walk: the key of each formula cell, sheet by sheet in the order
/// of the rows.
#[derive(Default)]
pub(crate) struct Formulas {
    pub(crate) keys: Vec<Vec<(CellPos, Key)>>,
}

impl Formulas {
    /// Starts on a workbook whose sheets are `names`.
    pub(crate) fn start(&mut self, names: &[String]) {
        self.keys = vec![Vec::new(); names.len()];
    }

    /// Keeps the key of `formula`.
    pub(crate) fn record(&mut self, formula: &FormulaCell<'_>) {
        let key = hash_formula(formula);
        self.keys[formula.sheet].push((formula.pos, key));
    }

    /// Drops what was kept, for another workbook.
    pub(crate) fn clear(&mut self) {
        *self = Self::default();
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use sheetrs_formula::{Context, Dialect, parse};

    fn at(row: u32, col: u32) -> CellPos {
        CellPos { row, col }
    }

    fn key(text: &str, pos: CellPos) -> Key {
        let tree = parse(text, Dialect::Ooxml, Context::default()).expect("formula");
        hash_formula(&FormulaCell {
            sheet: 0,
            pos,
            tree: Some(&tree),
            text,
        })
    }

    #[test]
    fn a_formula_filled_down_keeps_its_key_and_an_absolute_end_does_not_move() {
        assert_eq!(key("A1*2", at(0, 1)), key("A2*2", at(1, 1)));
        assert_eq!(key("A1 * 2", at(0, 1)), key("A1*2", at(0, 1)));
        assert_eq!(key("$A$1*B1", at(0, 2)), key("$A$1*B2", at(1, 2)));
        assert_ne!(key("$A$1*2", at(0, 1)), key("$A$2*2", at(1, 1)));
        assert_ne!(key("A1*2", at(0, 1)), key("A1*3", at(1, 1)));
    }
}
