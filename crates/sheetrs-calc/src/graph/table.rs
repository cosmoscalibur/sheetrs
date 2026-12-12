//! `MULTIPLE.OPERATIONS`: a formula cell calculated again while some cells stand for the values of
//! others.

use std::cell::RefCell;
use std::collections::HashMap;

use sheetrs_core::{CellPos, Value};
use sheetrs_formula::{Place, Replacement, Resolver, Site, compile};

use super::Resolution;
use crate::circular;

/// The calculation of one `MULTIPLE.OPERATIONS`: the pairs of a cell that is replaced and the cell that holds
/// the value it takes, the first pair of a cell standing when a cell is in several, and what the formulas have
/// given so far, which is what a formula that reads a cell several times reuses.
pub(super) struct Table<'r, 'a> {
    base: &'r Resolution<'a>,
    pairs: Vec<Replacement>,
    memo: RefCell<HashMap<Place, Value>>,
    /// The cells being calculated, which is how a replacement that depends on the cell it replaces is found.
    open: RefCell<Vec<Place>>,
    /// The formulas of the graph that a replaced cell reaches, once found.
    reached: RefCell<HashMap<usize, bool>>,
}

impl std::fmt::Debug for Table<'_, '_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("Table")
    }
}

impl<'r, 'a> Table<'r, 'a> {
    pub(super) fn new(base: &'r Resolution<'a>, pairs: &[Replacement]) -> Self {
        let mut kept: Vec<Replacement> = Vec::new();
        for pair in pairs {
            if !kept.iter().any(|(cell, _)| *cell == pair.0) {
                kept.push(*pair);
            }
        }
        Self {
            base,
            pairs: kept,
            memo: RefCell::new(HashMap::new()),
            open: RefCell::new(Vec::new()),
            reached: RefCell::new(HashMap::new()),
        }
    }

    /// The value of the formula cell `formula` with the replacements: the cell calculated from its text, or the
    /// value it holds when it has no formula (a replacement of the cell itself does not apply to it).
    pub(super) fn target(&self, formula: Place) -> Value {
        self.open.borrow_mut().push(formula);
        let value = self.calculate(formula);
        self.open.borrow_mut().pop();
        value
    }

    /// Whether the formula `id` of the graph reads a replaced cell, directly or through the formulas that it reads,
    /// or reads cells that no reference names.
    fn reaches_replaced(&self, id: usize) -> bool {
        if let Some(found) = self.reached.borrow().get(&id) {
            return *found;
        }
        // A formula that is being looked at reads itself only through a loop: it adds nothing.
        self.reached.borrow_mut().insert(id, false);
        let graph = self.base.graph;
        let entry = &graph.entries[id];
        let direct = graph.precedent_areas(entry).any(|area| {
            self.pairs.iter().any(|((sheet, pos), _)| {
                (area.sheets.0..=area.sheets.1).contains(sheet)
                    && (area.rows.0..=area.rows.1).contains(&pos.row)
                    && (area.columns.0..=area.columns.1).contains(&pos.col)
            })
        });
        let found = direct
            || entry.volatile
            || graph
                .reads(id)
                .into_iter()
                .any(|read| self.reaches_replaced(read));
        self.reached.borrow_mut().insert(id, found);
        found
    }

    fn replacement_of(&self, sheet: usize, pos: CellPos) -> Option<Place> {
        self.pairs
            .iter()
            .find(|(cell, _)| *cell == (sheet, pos))
            .map(|(_, with)| *with)
    }

    /// The value of a cell as the replacements leave it, calculated once.
    fn value_of(&self, place: Place) -> Value {
        if let Some(value) = self.memo.borrow().get(&place) {
            return value.clone();
        }
        if self.open.borrow().contains(&place) {
            return circular();
        }
        self.open.borrow_mut().push(place);
        let value = match self.replacement_of(place.0, place.1) {
            Some(with) => self.value_of(with),
            None => self.calculate(place),
        };
        self.open.borrow_mut().pop();
        self.memo.borrow_mut().insert(place, value.clone());
        value
    }

    /// The cell calculated from its formula, or what it holds.
    fn calculate(&self, (sheet, pos): Place) -> Value {
        let Some(view) = self.base.workbook.sheets().nth(sheet) else {
            return Value::Empty;
        };
        let Some(cell) = view.get(pos) else {
            return Value::Empty;
        };
        let stored = cell.to_cell().value;
        let Some(formula) = cell.formula else {
            return stored;
        };
        let in_array = self
            .base
            .graph
            .find(sheet, pos)
            .is_some_and(|id| self.base.graph.array_extent(id).is_some());
        if in_array {
            return self.base.resolve(sheet, pos).unwrap_or(stored);
        }
        let expression = self
            .base
            .reader
            .borrow_mut()
            .read(&view, sheet, pos, formula);
        let Some(expression) = expression else {
            return stored;
        };
        let compiled = compile(&expression, self.base.sheets, sheet);
        let site = Site {
            workbook: self.base.workbook,
            sheet,
            cell: pos,
            now: self.base.now,
            resolver: Some(self),
        };
        match compiled.evaluate_unfilled(&site) {
            Value::Empty => Value::EmptyResult,
            value => value,
        }
    }
}

impl Resolver for Table<'_, '_> {
    fn clock(&self) -> Option<std::rc::Rc<dyn Fn() -> f64>> {
        self.base.clock()
    }

    fn resolve(&self, sheet: usize, pos: CellPos) -> Option<Value> {
        if let Some(with) = self.replacement_of(sheet, pos) {
            return Some(self.value_of(with));
        }
        let view = self.base.workbook.sheets().nth(sheet)?;
        view.get(pos)?.formula?;
        // A formula that no replaced cell reaches keeps the value it has.
        match self.base.graph.find(sheet, pos) {
            Some(id) if !self.reaches_replaced(id) => self.base.resolve(sheet, pos),
            _ => Some(self.value_of((sheet, pos))),
        }
    }

    fn replaced(&self, sheet: usize, pos: CellPos) -> Option<Value> {
        self.replacement_of(sheet, pos)
            .map(|with| self.value_of(with))
    }

    fn replaced_cells(&self) -> Vec<Place> {
        let mut cells: Vec<Place> = self.pairs.iter().map(|(cell, _)| *cell).collect();
        // A call of one pair keeps the first cell of the first sheet as its second cell to replace.
        if self.pairs.len() == 1 {
            cells.push((0, CellPos { row: 0, col: 0 }));
        }
        cells
    }

    fn table_operation(&self, formula: Place, pairs: &[Replacement]) -> Option<Value> {
        // The replacements of the call that is being calculated stand over those of the call inside it.
        let mut merged = self.pairs.clone();
        merged.extend_from_slice(pairs);
        Some(Table::new(self.base, &merged).target(formula))
    }
}
