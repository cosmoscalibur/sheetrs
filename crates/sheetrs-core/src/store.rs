//! Column-wise storage of the cells of a sheet, and the tables that intern the strings and
//! the formulas of a workbook.
//!
//! A column keeps its cells in parallel channels: the sorted rows, a tag with the kind of the
//! value and the `stale` bit, an eight-byte payload and a formula slot. Text, errors outside
//! the classic ones and formula texts are numbers that index the tables of the workbook.
//!
//! Numbers issued by the tables are produced here and read back here, so a number that does
//! not resolve is a bug and stops the program. What the input controls (how many strings,
//! how much formula text) is checked when storing and reported as a [`LimitError`].

use std::cmp::Reverse;
use std::collections::{BTreeMap, BTreeSet, BinaryHeap};
use std::sync::Arc;
use std::sync::atomic::{AtomicU64, Ordering};

use rustc_hash::{FxHashMap, FxHashSet};
use thiserror::Error;

use crate::coord::{CellPos, MAX_COLS, MAX_ROWS};
use crate::lines::LineAttrs;
use crate::opaque::{Appearance, SheetOpaque, StyleRun, StyledCells};
use crate::workbook::{Cell, ErrorKind, Formula, Value, Visibility, Workbook};

const KIND_MASK: u8 = 0b0111;
/// Marks a cell whose formula slot is a shared-formula group number, not a text slot.
const SHARED_BIT: u8 = 0b0100_0000;
/// Marks a cell that carries the formula text of a shared group, which can drop it.
const ANCHOR_BIT: u8 = 0b0000_1000;
const STALE_BIT: u8 = 0b1000_0000;
/// Marks a stale cell that is stale only because of what its file held when it was loaded: the
/// formulas that read it are not calculated again for that. A cell that an operation marks stale
/// does not carry it.
const LOAD_BIT: u8 = 0b0010_0000;
const EMPTY: u8 = 0;
const NUMBER: u8 = 1;
const BOOL: u8 = 2;
const TEXT: u8 = 3;
const ERROR: u8 = 4;

/// Error payloads from this value on are `ErrorKind::Other` texts: the rest is the text number.
const OTHER_ERROR_BASE: u64 = 16;

/// A capacity of the cell store that the input exceeded.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Error)]
pub enum LimitError {
    /// More distinct strings than numbers of 32 bits can name.
    #[error("more than 4294967295 distinct strings")]
    Strings,
    /// More formula text than offsets of 32 bits can address.
    #[error("more than 4 GiB of formula text")]
    FormulaText,
    /// More formulas than numbers of 32 bits can name.
    #[error("more than 4294967295 formulas")]
    Formulas,
    /// An array formula, a spill or a table covering more cells than [`max_array_cells`].
    #[error(
        "an array formula, a spill or a table covers more than {} cells",
        max_array_cells()
    )]
    ArrayCells,
    /// A limit of cells asked above [`MAX_ARRAY_CELLS_CEILING`].
    #[error("the limit of cells cannot be raised above {MAX_ARRAY_CELLS_CEILING} on this target")]
    ArrayCellsCeiling,
}

/// The most cells one array formula, one spill or one table of a file may hold unless the caller
/// raises it with [`set_max_array_cells`]. It is a capacity of the store, not a behaviour of the
/// oracle, and it is the default on every target, so that a compiled workbook gives the same result
/// whichever runtime runs it: a cell takes about 17.5 bytes at the peak of a read, so 2^25 cells
/// (33 million) peak at 856 MiB, which fit the 2 GiB of memory that a WebAssembly runtime gets in
/// the tests of this repository.
pub const DEFAULT_MAX_ARRAY_CELLS: u64 = 1 << 25;

/// The highest limit [`set_max_array_cells`] accepts: 2^27 cells (about 2.2 GiB at the peak of a
/// read), and the default on WebAssembly, where 2^26 cells do not fit in 2 GiB.
pub const MAX_ARRAY_CELLS_CEILING: u64 = if cfg!(target_family = "wasm") {
    DEFAULT_MAX_ARRAY_CELLS
} else {
    1 << 27
};

/// The limit in force: how much memory there is belongs to the process, not to a workbook.
static ARRAY_CELLS_LIMIT: AtomicU64 = AtomicU64::new(DEFAULT_MAX_ARRAY_CELLS);

/// The most cells one array formula, one spill or one table may hold in this process.
#[must_use]
pub fn max_array_cells() -> u64 {
    ARRAY_CELLS_LIMIT.load(Ordering::Relaxed)
}

/// Sets the limit of [`max_array_cells`] for the whole process, above or below the default.
///
/// # Errors
///
/// [`LimitError::ArrayCellsCeiling`] above [`MAX_ARRAY_CELLS_CEILING`]; the limit stays.
pub fn set_max_array_cells(cells: u64) -> Result<(), LimitError> {
    if cells > MAX_ARRAY_CELLS_CEILING {
        return Err(LimitError::ArrayCellsCeiling);
    }
    ARRAY_CELLS_LIMIT.store(cells, Ordering::Relaxed);
    Ok(())
}

/// The table index a stored number stands for.
fn index_of(number: u32) -> usize {
    usize::try_from(number).expect("usize holds 32 bits")
}

fn string_id(count: usize) -> Result<u32, LimitError> {
    u32::try_from(count).map_err(|_| LimitError::Strings)
}

fn formula_end(stored: usize, added: usize) -> Result<u32, LimitError> {
    stored
        .checked_add(added)
        .and_then(|end| u32::try_from(end).ok())
        .ok_or(LimitError::FormulaText)
}

fn formula_slot(count: usize) -> Result<u32, LimitError> {
    count
        .checked_add(1)
        .and_then(|slot| u32::try_from(slot).ok())
        .ok_or(LimitError::Formulas)
}

/// Strings stored once and referred to by number.
#[derive(Debug, Clone, Default)]
pub(crate) struct Interner {
    strings: Vec<Arc<str>>,
    ids: FxHashMap<Arc<str>, u32>,
}

impl Interner {
    fn intern(&mut self, text: &str) -> Result<u32, LimitError> {
        if let Some(id) = self.ids.get(text) {
            return Ok(*id);
        }
        let id = string_id(self.strings.len())?;
        let text: Arc<str> = Arc::from(text);
        self.strings.push(Arc::clone(&text));
        self.ids.insert(text, id);
        Ok(id)
    }

    /// Interns every string of `other`; the result maps the numbers of `other` to these.
    fn merge(&mut self, other: &Interner) -> Result<Vec<u32>, LimitError> {
        other.strings.iter().map(|text| self.intern(text)).collect()
    }

    fn get(&self, id: u32) -> &str {
        self.strings
            .get(index_of(id))
            .expect("string numbers come from this table")
    }
}

/// Formula texts stored back to back; a slot is the 1-based position of a text.
///
/// Texts are not deduplicated: a hash table over distinct formula texts costs more than the
/// repeated texts it would save.
#[derive(Debug, Clone, Default)]
pub(crate) struct Arena {
    text: String,
    ends: Vec<u32>,
}

impl Arena {
    fn push(&mut self, text: &str) -> Result<u32, LimitError> {
        let end = formula_end(self.text.len(), text.len())?;
        let slot = formula_slot(self.ends.len())?;
        self.text.push_str(text);
        self.ends.push(end);
        Ok(slot)
    }

    /// Appends every text of `other`; a slot of `other` reads as itself plus the result.
    fn merge(&mut self, other: &Arena) -> Result<u32, LimitError> {
        let end = formula_end(self.text.len(), other.text.len())?;
        let count = self.ends.len() + other.ends.len();
        u32::try_from(count).map_err(|_| LimitError::Formulas)?;
        let slot_base = u32::try_from(self.ends.len()).expect("checked with the total");
        let text_base = end - u32::try_from(other.text.len()).expect("checked with the total");
        self.text.push_str(&other.text);
        self.ends
            .extend(other.ends.iter().map(|end| end + text_base));
        Ok(slot_base)
    }

    fn get(&self, slot: u32) -> &str {
        let index = index_of(slot)
            .checked_sub(1)
            .expect("formula slots start at 1");
        let start = index
            .checked_sub(1)
            .map_or(0, |previous| index_of(self.ends[previous]));
        let end = index_of(*self.ends.get(index).expect("slots come from this table"));
        self.text
            .get(start..end)
            .expect("formula texts are stored whole")
    }
}

/// The string and formula tables of a workbook.
#[derive(Debug, Clone, Default)]
pub(crate) struct Tables {
    strings: Interner,
    formulas: Arena,
}

const KNOWN_ERRORS: [ErrorKind; 7] = [
    ErrorKind::Null,
    ErrorKind::DivZero,
    ErrorKind::Value,
    ErrorKind::Ref,
    ErrorKind::Name,
    ErrorKind::Num,
    ErrorKind::Na,
];

/// The number a stored payload holds when the kind of the cell refers to a table.
fn table_number(payload: u64) -> u32 {
    u32::try_from(payload).expect("table numbers fit 32 bits")
}

impl Tables {
    /// Whether `texts` more formula texts of `bytes` bytes in all fit the tables.
    pub(crate) fn check_formula_room(&self, texts: usize, bytes: usize) -> Result<(), LimitError> {
        formula_end(self.formulas.text.len(), bytes)?;
        if texts > 0 {
            formula_slot(self.formulas.ends.len().saturating_add(texts - 1))?;
        }
        Ok(())
    }

    fn encode_value(&mut self, value: &ValueRef<'_>) -> Result<(u8, u64), LimitError> {
        Ok(match value {
            ValueRef::Empty => (EMPTY, 0),
            ValueRef::Number(number) => (NUMBER, number.to_bits()),
            ValueRef::Bool(flag) => (BOOL, u64::from(*flag)),
            ValueRef::Text(text) => (TEXT, u64::from(self.strings.intern(text)?)),
            ValueRef::Error(kind) => {
                let payload = match KNOWN_ERRORS.iter().position(|known| known == kind) {
                    Some(index) => u64::try_from(index).expect("seven classic errors"),
                    None => OTHER_ERROR_BASE + u64::from(self.strings.intern(kind.as_text())?),
                };
                (ERROR, payload)
            }
        })
    }

    /// The formula slot and the tag bits that say how to read it.
    fn encode_formula(&mut self, formula: Option<FormulaRef<'_>>) -> Result<(u32, u8), LimitError> {
        Ok(match formula {
            None => (0, 0),
            Some(FormulaRef::Text(text)) => (self.formulas.push(text)?, 0),
            Some(FormulaRef::Shared { index }) => (index, SHARED_BIT),
        })
    }

    fn decode_value(&self, kind: u8, payload: u64) -> ValueRef<'_> {
        match kind {
            NUMBER => ValueRef::Number(f64::from_bits(payload)),
            BOOL => ValueRef::Bool(payload != 0),
            TEXT => ValueRef::Text(self.strings.get(table_number(payload))),
            ERROR => ValueRef::Error(match payload.checked_sub(OTHER_ERROR_BASE) {
                Some(id) => ErrorKind::Other(self.strings.get(table_number(id)).into()),
                None => KNOWN_ERRORS
                    .get(usize::try_from(payload).expect("classic error codes are small"))
                    .expect("classic error codes are issued by `encode_value`")
                    .clone(),
            }),
            _ => ValueRef::Empty,
        }
    }

    fn decode_formula(&self, tag: u8, slot: u32) -> Option<FormulaRef<'_>> {
        if tag & SHARED_BIT != 0 {
            Some(FormulaRef::Shared { index: slot })
        } else if slot == 0 {
            None
        } else {
            Some(FormulaRef::Text(self.formulas.get(slot)))
        }
    }

    /// Brings the strings and formula texts of `other` into these tables.
    fn merge(&mut self, other: &Tables) -> Result<Remap, LimitError> {
        Ok(Remap {
            strings: self.strings.merge(&other.strings)?,
            formula_base: self.formulas.merge(&other.formulas)?,
        })
    }
}

/// How the numbers stored by the cells of one workbook read in another, after a merge.
struct Remap {
    strings: Vec<u32>,
    formula_base: u32,
}

impl Remap {
    /// The payload and formula slot of a cell of the merged workbook as they read in the other.
    fn cell(&self, tag: u8, payload: u64, slot: u32) -> (u64, u32) {
        let string = |number: u64| {
            let merged = self
                .strings
                .get(index_of(table_number(number)))
                .expect("string numbers of the other workbook are in its table");
            u64::from(*merged)
        };
        let payload = match tag & KIND_MASK {
            TEXT => string(payload),
            ERROR => match payload.checked_sub(OTHER_ERROR_BASE) {
                Some(id) => OTHER_ERROR_BASE + string(id),
                None => payload,
            },
            _ => payload,
        };
        let slot = if tag & SHARED_BIT != 0 || slot == 0 {
            slot
        } else {
            slot.checked_add(self.formula_base)
                .expect("merged slots fit the total checked by the merge")
        };
        (payload, slot)
    }
}

/// The encoded parts of a cell: tag, payload and formula slot.
type Encoded = (u8, u64, u32);

/// Whether a cell holds a formula, which no cell without one replaces when both share an address.
fn holds_formula((tag, _, formula): Encoded) -> bool {
    tag & SHARED_BIT != 0 || formula != 0
}

/// The cell that remains at an address after `writes`, ignoring those of the dropped groups.
fn replay(writes: &[(Encoded, Option<u32>)], valid: &BTreeSet<u32>) -> Option<Encoded> {
    let mut held: Option<Encoded> = None;
    for (write, group) in writes {
        if group.is_some_and(|group| !valid.contains(&group)) {
            continue;
        }
        if held.is_none_or(|cell| holds_formula(*write) || !holds_formula(cell)) {
            held = Some(*write);
        }
    }
    held
}

/// Why a sheet could not be absorbed.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Error)]
pub enum AbsorbError {
    /// The sheets hold cells at the same address, which absorbing does not resolve.
    #[error("both sheets hold a cell at the same address")]
    Overlap,
    /// The workbook outgrew the store.
    #[error(transparent)]
    Limit(#[from] LimitError),
}

/// What to do with a cell of a sealed column.
enum Verdict {
    Keep,
    Remove,
    Set(Encoded),
}

/// How a cell relates to a shared formula group of the file it is loaded from.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SharedMember {
    /// The group the cell names.
    pub group: u32,
    /// `None` for a dependent, which has neither text nor `ref`; otherwise whether the `ref`
    /// of this anchor covers the cell.
    pub anchor_covers_itself: Option<bool>,
}

/// The cells of one column, as parallel channels sorted by row.
#[derive(Debug, Clone, Default)]
struct Column {
    rows: Vec<u32>,
    tags: Vec<u8>,
    payloads: Vec<u64>,
    formulas: Vec<u32>,
    /// Cells that arrived above the last row of the channels, kept ordered apart so that a
    /// sheet written in any order costs no more than a sorted insert per cell; `seal` merges
    /// them into the channels.
    pending: BTreeMap<u32, Encoded>,
}

impl Column {
    /// Where `row` is among the channels, or would go.
    fn position(&self, row: u32) -> Result<usize, usize> {
        // In a column without gaps the distance to the first row is the place.
        if let Some(distance) = self.rows.first().and_then(|first| row.checked_sub(*first))
            && let Ok(guess) = usize::try_from(distance)
            && self.rows.get(guess) == Some(&row)
        {
            return Ok(guess);
        }
        // Cells arrive mostly below the last one.
        match self.rows.last() {
            None => Err(0),
            Some(last) if *last < row => Err(self.rows.len()),
            Some(_) => self.rows.binary_search(&row),
        }
    }

    fn push(&mut self, row: u32, (tag, payload, formula): Encoded) {
        self.rows.push(row);
        self.tags.push(tag);
        self.payloads.push(payload);
        self.formulas.push(formula);
    }

    fn reserve(&mut self, additional: usize) {
        self.rows.reserve(additional);
        self.tags.reserve(additional);
        self.payloads.reserve(additional);
        self.formulas.reserve(additional);
    }

    /// The cell at `row`, wherever it is held.
    fn entry(&self, row: u32) -> Option<Encoded> {
        match self.position(row) {
            Ok(index) => Some((self.tags[index], self.payloads[index], self.formulas[index])),
            Err(_) => self.pending.get(&row).copied(),
        }
    }

    /// Stores a cell, replacing the one at `row`; returns whether the cell is new.
    fn set(&mut self, row: u32, cell: Encoded) -> bool {
        match self.position(row) {
            Ok(index) => {
                (self.tags[index], self.payloads[index], self.formulas[index]) = cell;
                false
            }
            Err(index) if index == self.rows.len() => {
                self.push(row, cell);
                true
            }
            Err(_) => self.pending.insert(row, cell).is_none(),
        }
    }

    /// Applies `decide(row, tag, formula slot)` to every cell of a sealed column; returns how
    /// many cells it removed.
    fn rework(&mut self, mut decide: impl FnMut(u32, u8, u32) -> Verdict) -> usize {
        let mut kept = 0;
        for index in 0..self.rows.len() {
            let replacement = match decide(self.rows[index], self.tags[index], self.formulas[index])
            {
                Verdict::Remove => continue,
                Verdict::Keep => None,
                Verdict::Set(cell) => Some(cell),
            };
            if kept != index {
                self.rows[kept] = self.rows[index];
                self.tags[kept] = self.tags[index];
                self.payloads[kept] = self.payloads[index];
                self.formulas[kept] = self.formulas[index];
            }
            if let Some((tag, payload, formula)) = replacement {
                self.tags[kept] = tag;
                self.payloads[kept] = payload;
                self.formulas[kept] = formula;
            }
            kept += 1;
        }
        let removed = self.rows.len() - kept;
        self.rows.truncate(kept);
        self.tags.truncate(kept);
        self.payloads.truncate(kept);
        self.formulas.truncate(kept);
        removed
    }

    /// Merges the pending cells into the channels and releases the spare capacity.
    fn seal(&mut self) {
        if self.pending.is_empty() {
            self.rows.shrink_to_fit();
            self.tags.shrink_to_fit();
            self.payloads.shrink_to_fit();
            self.formulas.shrink_to_fit();
            return;
        }
        let total = self.rows.len() + self.pending.len();
        let mut merged = Column {
            rows: Vec::with_capacity(total),
            tags: Vec::with_capacity(total),
            payloads: Vec::with_capacity(total),
            formulas: Vec::with_capacity(total),
            pending: BTreeMap::new(),
        };
        let mut pending = std::mem::take(&mut self.pending).into_iter().peekable();
        for index in 0..self.rows.len() {
            let row = self.rows[index];
            while let Some((pending_row, cell)) =
                pending.next_if(|(pending_row, _)| *pending_row < row)
            {
                merged.push(pending_row, cell);
            }
            merged.push(
                row,
                (self.tags[index], self.payloads[index], self.formulas[index]),
            );
        }
        for (pending_row, cell) in pending {
            merged.push(pending_row, cell);
        }
        *self = merged;
    }
}

/// A sheet: its name, visibility and cells by column.
#[derive(Debug, Clone)]
pub(crate) struct Sheet {
    name: String,
    visibility: Visibility,
    /// Columns that hold cells, sorted by column number.
    columns: Vec<(u32, Column)>,
    shared_anchors: BTreeMap<u32, CellPos>,
    /// The areas that array formulas filled, as their first and last cells, in the order they
    /// were filled.
    arrays: Vec<(CellPos, CellPos)>,
    /// Where each area is in `arrays`, as the last search found them; a place is trusted only when `arrays` still has
    /// the area there.
    array_places: FxHashMap<CellPos, usize>,
    /// The first cells of the array formulas that the file marks as dynamic, which spill.
    dynamic_arrays: Vec<CellPos>,
    notes: BTreeMap<CellPos, std::sync::Arc<crate::CellNote>>,
    /// The first cells of the dynamic arrays whose spill grew in a calculation that was not made after an edit, which
    /// the edits that follow recalculate in their first cell only.
    frozen_spills: Vec<CellPos>,
    /// The first cells of the array formulas that the file says are dynamic (`cm` of XLSX), which the office
    /// calculates as legacy arrays and so do not spill.
    declared_dynamic: Vec<CellPos>,
    /// Groups with an anchor whose `ref` is valid.
    shared_valid: BTreeSet<u32>,
    /// The groups given to [`SheetBuilder::recalculate_shared_group`].
    recalculated_groups: BTreeSet<u32>,
    /// The group of the cells that carry formula text for a shared group.
    shared_texts: FxHashMap<CellPos, u32>,
    /// Every write at an address where a member of a shared group took part, in order, with
    /// the group of each write; the cell there is decided from it once the valid groups are
    /// known.
    history: FxHashMap<CellPos, Vec<(Encoded, Option<u32>)>>,
    /// Whether a cell belongs to a shared group.
    has_shared: bool,
    /// The data validations the file had.
    validations: Vec<crate::Validation>,
    /// The conditional formats the file had.
    conditional_formats: Vec<crate::ConditionalFormat>,
    /// The tables the file had, in its order.
    named_tables: Vec<crate::Table>,
    /// The merged areas the file had, as their first and last cells.
    merged_areas: Vec<(CellPos, CellPos)>,
    /// Whether the file protects the sheet.
    protected: bool,
    /// The automatic filter the file had.
    autofilter: Option<crate::AutoFilter>,
    print_setup: Option<crate::PrintSetup>,
    /// What the sheet carries from its package.
    appearance: Appearance,
    /// The index in `columns` of the column used last; cells come mostly down one column at a
    /// time.
    last_column: usize,
    len: usize,
}

impl Sheet {
    /// Sets the automatic filter of the sheet.
    pub(crate) fn set_autofilter(&mut self, filter: crate::AutoFilter) {
        self.autofilter = Some(filter);
    }

    pub(crate) fn name(&self) -> &str {
        &self.name
    }

    fn column(&self, col: u32) -> Option<&Column> {
        let index = self
            .columns
            .binary_search_by_key(&col, |(number, _)| *number)
            .ok()?;
        Some(&self.columns[index].1)
    }

    /// Where column `col` is in `columns`, or would go.
    fn locate(&mut self, col: u32) -> Result<usize, usize> {
        if self
            .columns
            .get(self.last_column)
            .is_some_and(|(number, _)| *number == col)
        {
            return Ok(self.last_column);
        }
        let found = self
            .columns
            .binary_search_by_key(&col, |(number, _)| *number);
        if let Ok(index) = found {
            self.last_column = index;
        }
        found
    }

    fn column_mut(&mut self, col: u32) -> &mut Column {
        let index = match self.locate(col) {
            Ok(index) => index,
            Err(index) => {
                self.columns.insert(index, (col, Column::default()));
                self.last_column = index;
                index
            }
        };
        &mut self.columns[index].1
    }

    fn set_encoded(&mut self, pos: CellPos, cell: Encoded) {
        // A new content keeps the format that the result of the one before gave the cell.
        self.appearance.keep_style(pos);
        if self.column_mut(pos.col).set(pos.row, cell) {
            self.len += 1;
        }
    }

    pub(crate) fn seal(&mut self) {
        for (_, column) in &mut self.columns {
            column.seal();
        }
    }

    /// Seals the columns from `from` to `to`, the only ones a write to those columns leaves pending.
    pub(crate) fn seal_columns(&mut self, from: u32, to: u32) {
        let start = self.columns.partition_point(|(number, _)| *number < from);
        for (number, column) in &mut self.columns[start..] {
            if *number > to {
                break;
            }
            column.seal();
        }
    }

    /// Marks the cells of `recalculated_groups` as stale ones that make their readers due; before
    /// `drop_invalid_shared_groups`, which forgets the groups of the first cells.
    fn flag_recalculated_groups(&mut self) {
        if self.recalculated_groups.is_empty() {
            return;
        }
        let groups = std::mem::take(&mut self.recalculated_groups);
        let texts = &self.shared_texts;
        for (col, column) in &mut self.columns {
            for ((tag, slot), row) in column
                .tags
                .iter_mut()
                .zip(&column.formulas)
                .zip(&column.rows)
            {
                let group = if *tag & SHARED_BIT != 0 {
                    Some(*slot)
                } else if *tag & ANCHOR_BIT != 0 {
                    texts
                        .get(&CellPos {
                            row: *row,
                            col: *col,
                        })
                        .copied()
                } else {
                    None
                };
                if group.is_some_and(|group| groups.contains(&group)) {
                    *tag = (*tag | STALE_BIT) & !LOAD_BIT;
                }
            }
        }
    }

    fn drop_invalid_shared_groups(&mut self) {
        if !self.has_shared {
            return;
        }
        let valid = &self.shared_valid;
        let texts = &self.shared_texts;
        let fixes: FxHashMap<CellPos, Option<Encoded>> = self
            .history
            .iter()
            .map(|(pos, writes)| (*pos, replay(writes, valid)))
            .collect();
        self.shared_anchors.retain(|group, _| valid.contains(group));
        let mut removed = 0;
        // Dependents of one group come in runs, so the last answer is reused.
        let mut last_group: Option<(u32, bool)> = None;
        for (col, column) in &mut self.columns {
            removed += column.rework(|row, tag, slot| {
                if tag & (SHARED_BIT | ANCHOR_BIT) == 0 {
                    return Verdict::Keep;
                }
                let pos = CellPos { row, col: *col };
                if let Some(fix) = fixes.get(&pos) {
                    return fix.map_or(Verdict::Remove, Verdict::Set);
                }
                let kept = if tag & SHARED_BIT != 0 {
                    match last_group {
                        Some((group, kept)) if group == slot => kept,
                        _ => {
                            let kept = valid.contains(&slot);
                            last_group = Some((slot, kept));
                            kept
                        }
                    }
                } else {
                    texts.get(&pos).is_none_or(|group| valid.contains(group))
                };
                if kept { Verdict::Keep } else { Verdict::Remove }
            });
        }
        self.len -= removed;
        self.columns.retain(|(_, column)| !column.rows.is_empty());
        self.history = FxHashMap::default();
        self.shared_texts = FxHashMap::default();
        self.shared_valid = BTreeSet::new();
    }

    /// Stores a cell read from a file, as `LibreOffice` resolves cells that share an address:
    /// a cell with a formula is not replaced by one without. A member of a shared group
    /// always writes, and the writes at the address are kept so that those of a dropped
    /// group can be left out when the sheet is finished.
    fn load(&mut self, pos: CellPos, cell: Encoded, member: Option<SharedMember>) {
        let located = self.locate(pos.col);
        // Below the last row of its column a cell shares its address with no other.
        let below_all = match located {
            Ok(index) => self.columns[index]
                .1
                .rows
                .last()
                .is_none_or(|last| *last < pos.row),
            Err(_) => true,
        };
        if member.is_none() && below_all {
            self.set_encoded(pos, cell);
            return;
        }
        let existing = match located {
            Ok(index) if !below_all => self.columns[index].1.entry(pos.row),
            _ => None,
        };
        let is_member = |(tag, _, _): Encoded| tag & (SHARED_BIT | ANCHOR_BIT) != 0;
        if let Some(old) = existing
            && (member.is_some() || is_member(old) || self.history.contains_key(&pos))
        {
            let group = if old.0 & SHARED_BIT != 0 {
                Some(old.2)
            } else if old.0 & ANCHOR_BIT != 0 {
                self.shared_texts.get(&pos).copied()
            } else {
                None
            };
            let raw = (old.0 & !ANCHOR_BIT, old.1, old.2);
            let writes = self
                .history
                .entry(pos)
                .or_insert_with(|| vec![(raw, group)]);
            let group = member.map(|member| member.group);
            // Consecutive writes of one group, or by no group, leave what the last of them
            // leaves, so the history stays as long as the changes of group.
            match writes.last_mut() {
                Some((held, held_group)) if *held_group == group => {
                    if group.is_some() || holds_formula(cell) || !holds_formula(*held) {
                        *held = cell;
                    }
                }
                _ => writes.push((cell, group)),
            }
        }
        let write = match existing {
            None => true,
            Some(_) if member.is_some() => true,
            Some(old) if is_member(old) => holds_formula(cell),
            Some(old) => holds_formula(cell) || !holds_formula(old),
        };
        if !write {
            return;
        }
        let anchor_text = member.is_some() && cell.0 & SHARED_BIT == 0 && cell.2 != 0;
        let tag = if anchor_text {
            cell.0 | ANCHOR_BIT
        } else {
            cell.0
        };
        match member {
            Some(SharedMember { group, .. }) if anchor_text => {
                self.shared_texts.insert(pos, group);
            }
            _ if existing.is_some_and(|(tag, _, _)| tag & ANCHOR_BIT != 0) => {
                self.shared_texts.remove(&pos);
            }
            _ => {}
        }
        if let Some(SharedMember {
            group,
            anchor_covers_itself: Some(true),
        }) = member
        {
            self.shared_valid.insert(group);
        }
        self.set_encoded(pos, (tag, cell.1, cell.2));
    }

    /// Replaces the value of the cell of a finished sheet at `pos` and clears its stale mark;
    /// `false` when the sheet has no cell there.
    pub(crate) fn set_result(
        &mut self,
        tables: &mut Tables,
        pos: CellPos,
        value: &ValueRef<'_>,
    ) -> Result<bool, LimitError> {
        let Ok(column) = self
            .columns
            .binary_search_by_key(&pos.col, |(number, _)| *number)
        else {
            return Ok(false);
        };
        let column = &mut self.columns[column].1;
        let Ok(row) = column.rows.binary_search(&pos.row) else {
            // A cell that a write left pending takes the value in place.
            let Some((tag, held, _)) = column.pending.get_mut(&pos.row) else {
                return Ok(false);
            };
            let (kind, payload) = tables.encode_value(value)?;
            *tag = (*tag & !KIND_MASK & !STALE_BIT & !LOAD_BIT) | kind;
            *held = payload;
            return Ok(true);
        };
        let (kind, payload) = tables.encode_value(value)?;
        column.tags[row] = (column.tags[row] & !KIND_MASK & !STALE_BIT & !LOAD_BIT) | kind;
        column.payloads[row] = payload;
        Ok(true)
    }

    /// Marks the first cell of every array formula of a finished sheet stale.
    pub(crate) fn mark_array_formulas_stale(&mut self) {
        for index in 0..self.arrays.len() {
            let first = self.arrays[index].0;
            self.mark_formula_stale(first);
        }
    }

    /// Marks every formula cell of a finished sheet stale.
    pub(crate) fn mark_formulas_stale(&mut self) {
        for (_, column) in &mut self.columns {
            for (tag, slot) in column.tags.iter_mut().zip(&column.formulas) {
                if *tag & SHARED_BIT != 0 || *slot != 0 {
                    *tag = (*tag | STALE_BIT) & !LOAD_BIT;
                }
            }
        }
    }

    /// Marks the formula of the cell at `pos` as one whose result is calculated again; `false`
    /// when the cell holds no formula.
    pub(crate) fn mark_formula_stale(&mut self, pos: CellPos) -> bool {
        let Ok(column) = self
            .columns
            .binary_search_by_key(&pos.col, |(number, _)| *number)
        else {
            return false;
        };
        let column = &mut self.columns[column].1;
        let Ok(row) = column.rows.binary_search(&pos.row) else {
            return false;
        };
        if column.tags[row] & SHARED_BIT == 0 && column.formulas[row] == 0 {
            return false;
        }
        column.tags[row] = (column.tags[row] | STALE_BIT) & !LOAD_BIT;
        true
    }

    /// The cell of a finished sheet at `pos`, as its column and index in the channels.
    fn find(&self, pos: CellPos) -> Option<(&Column, usize)> {
        let column = self.column(pos.col)?;
        let row = column.position(pos.row).ok()?;
        Some((column, row))
    }
}

/// Why a sheet could not be edited in place.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Error)]
pub enum EditError {
    /// The change cuts an array formula.
    #[error("the change cuts an array formula")]
    ArrayCut,
    /// The sheet still has cells of shared formula groups, which are written out first.
    #[error("the sheet has shared formulas")]
    SharedFormulas,
    /// There is no such sheet.
    #[error("there is no such sheet")]
    NoSheet,
    /// The span of lines does not fit the coordinates.
    #[error("the span of lines is out of range")]
    OutOfRange,
    /// The workbook outgrew the store.
    #[error(transparent)]
    Limit(#[from] LimitError),
}

/// What a rectangle of a sheet holds: its cells, the styles and formatted texts of its cells and
/// the array formulas that lie inside it, at the positions they have in a sheet.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Block {
    /// The cells that hold something, with their formulas written out (no shared ones).
    pub cells: Vec<(CellPos, Cell)>,
    /// The styles of the cells, as runs.
    pub styles: Vec<StyleRun>,
    /// The cells with formatted text: the cell, the text without formatting and the formatted one.
    pub rich: Vec<(CellPos, String, String)>,
    /// The areas of the array formulas: first cell, last cell and whether it is dynamic.
    pub arrays: Vec<(CellPos, CellPos, bool)>,
}

/// Rows or columns.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Line {
    /// Rows.
    Rows,
    /// Columns.
    Columns,
}

impl Column {
    /// The last row that holds a cell.
    fn last_row(&self) -> Option<u32> {
        self.rows
            .last()
            .copied()
            .max(self.pending.keys().next_back().copied())
    }

    /// Moves the rows from `first` down by `count`.
    fn insert_rows(&mut self, first: u32, count: u32) {
        for row in &mut self.rows {
            if *row >= first {
                *row += count;
            }
        }
    }

    /// Removes the rows `first..first + count` and moves the ones after them up; returns how
    /// many cells were removed.
    fn delete_rows(&mut self, first: u32, count: u32) -> usize {
        let end = first + count;
        let before = self.rows.len();
        let mut keep = 0;
        for index in 0..self.rows.len() {
            let row = self.rows[index];
            if row >= first && row < end {
                continue;
            }
            self.rows[keep] = if row >= end { row - count } else { row };
            self.tags[keep] = self.tags[index];
            self.payloads[keep] = self.payloads[index];
            self.formulas[keep] = self.formulas[index];
            keep += 1;
        }
        self.rows.truncate(keep);
        self.tags.truncate(keep);
        self.payloads.truncate(keep);
        self.formulas.truncate(keep);
        before - keep
    }
}

impl Sheet {
    /// Whether a cell of the rectangle from `first` to `last` belongs to a shared formula group,
    /// as a dependent or as the cell that carries the text.
    fn shared_in(&self, first: CellPos, last: CellPos) -> bool {
        if !self.has_shared {
            return false;
        }
        let start = self.columns.partition_point(|(col, _)| *col < first.col);
        let end = self.columns.partition_point(|(col, _)| *col <= last.col);
        self.columns[start..end].iter().any(|(_, column)| {
            let from = column.rows.partition_point(|row| *row < first.row);
            let to = column.rows.partition_point(|row| *row <= last.row);
            column.tags[from..to]
                .iter()
                .any(|tag| tag & (SHARED_BIT | ANCHOR_BIT) != 0)
        })
    }

    /// The shared groups whose anchor lies in the rectangle from `first` to `last`, each with
    /// whether a dependent of it lies outside the rectangle.
    pub(crate) fn anchors_in(&self, first: CellPos, last: CellPos) -> Vec<(u32, bool)> {
        if !self.shared_in(first, last) {
            return Vec::new();
        }
        let inside = |pos: CellPos| {
            (first.row..=last.row).contains(&pos.row) && (first.col..=last.col).contains(&pos.col)
        };
        let groups: Vec<u32> = self
            .shared_anchors
            .iter()
            .filter(|(_, anchor)| inside(**anchor))
            .map(|(group, _)| *group)
            .collect();
        if groups.is_empty() {
            return Vec::new();
        }
        let mut left = vec![false; groups.len()];
        for (col, column) in &self.columns {
            for ((row, tag), slot) in column.rows.iter().zip(&column.tags).zip(&column.formulas) {
                if tag & SHARED_BIT == 0
                    || inside(CellPos {
                        row: *row,
                        col: *col,
                    })
                {
                    continue;
                }
                if let Ok(at) = groups.binary_search(slot) {
                    left[at] = true;
                }
            }
        }
        groups.into_iter().zip(left).collect()
    }

    /// Forgets that the cell that carried the text of each of `groups` is an anchor; it keeps the
    /// text as its own. The dependents of the group have to be written out already.
    pub(crate) fn forget_groups(&mut self, groups: &[u32]) {
        for group in groups {
            let Some(anchor) = self.shared_anchors.remove(group) else {
                continue;
            };
            if let Some((_, column)) = self
                .columns
                .iter_mut()
                .find(|(number, _)| *number == anchor.col)
                && let Ok(row) = column.rows.binary_search(&anchor.row)
            {
                column.tags[row] &= !ANCHOR_BIT;
            }
        }
    }

    /// Replaces everything inside the rectangle from `first` to `last` by `block`: the cells
    /// there are emptied, their styles and formatted texts and the array formulas inside go, and
    /// the block is written. Nothing changes when it cannot be.
    pub(crate) fn write_block(
        &mut self,
        tables: &mut Tables,
        first: CellPos,
        last: CellPos,
        block: &Block,
    ) -> Result<(), EditError> {
        let shared = |cell: &Cell| matches!(cell.formula, Some(Formula::Shared { .. }));
        self.seal();
        if block.cells.iter().any(|(_, cell)| shared(cell)) {
            return Err(EditError::SharedFormulas);
        }
        // Dependents of a group go like any cell; the text of the group goes with its anchor, so
        // an anchor with dependents left outside needs them written out first.
        let anchors = self.anchors_in(first, last);
        if anchors.iter().any(|(_, left)| *left) {
            return Err(EditError::SharedFormulas);
        }
        let covers = |pos: CellPos| {
            (first.row..=last.row).contains(&pos.row) && (first.col..=last.col).contains(&pos.col)
        };
        let mut dissolved = Vec::new();
        for (a, b) in &self.arrays {
            let apart =
                b.row < first.row || a.row > last.row || b.col < first.col || a.col > last.col;
            if apart {
                continue;
            }
            if covers(*a) && covers(*b) {
                dissolved.push(*a);
            } else {
                return Err(EditError::ArrayCut);
            }
        }
        let mut encoded = Vec::with_capacity(block.cells.len());
        for (pos, cell) in &block.cells {
            let value = match &cell.value {
                Value::Empty => ValueRef::Empty,
                Value::Number(number) => ValueRef::Number(*number),
                Value::EmptyResult => ValueRef::Number(0.0),
                Value::Bool(flag) => ValueRef::Bool(*flag),
                Value::Text(text) => ValueRef::Text(text),
                Value::Error(kind) => ValueRef::Error(kind.clone()),
            };
            let formula = match &cell.formula {
                Some(Formula::Text(text)) => Some(FormulaRef::Text(text)),
                _ => None,
            };
            let (kind, payload) = tables.encode_value(&value)?;
            let (slot, _) = tables.encode_formula(formula)?;
            let stale = if cell.stale { STALE_BIT } else { 0 };
            encoded.push((*pos, (kind | stale, payload, slot)));
        }
        self.seal();
        let start = self.columns.partition_point(|(col, _)| *col < first.col);
        let end = self.columns.partition_point(|(col, _)| *col <= last.col);
        for (_, column) in &mut self.columns[start..end] {
            let from = column.rows.partition_point(|row| *row < first.row);
            let to = column.rows.partition_point(|row| *row <= last.row);
            for index in from..to {
                column.tags[index] = EMPTY;
                column.payloads[index] = 0;
                column.formulas[index] = 0;
            }
        }
        for (group, _) in &anchors {
            self.shared_anchors.remove(group);
        }
        self.arrays.retain(|(a, _)| !dissolved.contains(a));
        self.array_places.clear();
        self.dynamic_arrays.retain(|pos| !dissolved.contains(pos));
        self.declared_dynamic.retain(|pos| !dissolved.contains(pos));
        self.frozen_spills.retain(|pos| !dissolved.contains(pos));
        self.appearance.clear_region(first, last);
        for (pos, cell) in encoded {
            self.set_encoded(pos, cell);
        }
        self.seal();
        for run in &block.styles {
            self.appearance.set_style_run(run);
        }
        for (pos, plain, formatted) in &block.rich {
            self.appearance.set_rich(*pos, plain, formatted);
        }
        for (a, b, dynamic) in &block.arrays {
            self.arrays.push((*a, *b));
            if *dynamic {
                self.dynamic_arrays.push(*a);
            }
        }
        Ok(())
    }

    /// How many columns, from the first, reach the last one with a cell, a cell style, a note, a
    /// merged area, a validation, a conditional format or a column style of its own. A column
    /// style that goes on to the last column of the sheet counts up to the column it starts in.
    pub(crate) fn held_columns(&self) -> u32 {
        let cells = self
            .columns
            .iter()
            .filter(|(_, column)| !column.rows.is_empty() || !column.pending.is_empty())
            .map(|(col, _)| col + 1);
        let styles = self.appearance.styled_extent().map(|(.., last)| last + 1);
        let notes = self.notes.keys().map(|pos| pos.col + 1);
        let areas = self
            .merged_areas
            .iter()
            .chain(self.validations.iter().flat_map(|found| &found.areas))
            .chain(
                self.conditional_formats
                    .iter()
                    .flat_map(|found| &found.areas),
            )
            .map(|(_, last)| last.col + 1);
        let mut columns = 0;
        // The first column, the last and the style of the latest stretch of one column style.
        let mut stretch: Option<(u32, u32, u32)> = None;
        for (first, last, attrs) in self.appearance.runs(&self.appearance.cols) {
            let Some(style) = attrs.style else {
                continue;
            };
            stretch = Some(match stretch {
                Some((start, end, held)) if held == style && end + 1 == first => {
                    (start, last, held)
                }
                ended => {
                    columns = columns.max(ended.map_or(0, |(_, end, _)| end + 1));
                    (first, last, style)
                }
            });
        }
        if let Some((start, end, _)) = stretch {
            let through = end == crate::MAX_COLS - 1;
            columns = columns.max(if through { start } else { end + 1 });
        }
        cells
            .chain(styles)
            .chain(notes)
            .chain(areas)
            .chain([columns])
            .max()
            .unwrap_or(0)
    }

    /// The column style that goes on to the last column of the sheet, when there is one.
    pub(crate) fn trailing_column_style(&self) -> Option<u32> {
        self.appearance
            .column_attrs(crate::MAX_COLS - 1)
            .and_then(|attrs| attrs.style)
    }

    /// Gives the columns from `first` to `last` the column style `style`, and keeps their other
    /// attributes.
    pub(crate) fn restyle_columns(&mut self, first: u32, last: u32, style: Option<u32>) {
        for col in first..=last {
            let mut attrs = self
                .appearance
                .column_attrs(col)
                .cloned()
                .unwrap_or_default();
            attrs.style = style;
            self.appearance.replace_columns(col, col, &attrs);
        }
    }

    pub(crate) fn cover_line_styles(&mut self, first: CellPos, last: CellPos, style: u32) {
        self.appearance.cover_line_styles(first, last, style);
    }

    pub(crate) fn has_line_styles(&self) -> bool {
        self.appearance
            .runs(&self.appearance.rows)
            .chain(self.appearance.runs(&self.appearance.cols))
            .any(|(.., attrs)| attrs.style.is_some())
    }

    pub(crate) fn set_cell_style(&mut self, pos: CellPos, style: u32) {
        self.appearance.replace_style(pos, style);
    }

    pub(crate) fn is_deduced_style(&self, pos: CellPos) -> bool {
        self.appearance.is_deduced(pos)
    }

    pub(crate) fn set_deduced_style(&mut self, pos: CellPos, style: u32) {
        self.appearance.set_deduced_style(pos, style);
    }

    /// Takes away the merged areas whose first cell `gone` says.
    pub(crate) fn remove_merged_areas(&mut self, gone: impl Fn(CellPos) -> bool) {
        self.merged_areas.retain(|(first, _)| !gone(*first));
    }

    /// Adds each of `added` that is more than one cell and overlaps no merged area.
    pub(crate) fn add_merged_areas(&mut self, added: impl Iterator<Item = (CellPos, CellPos)>) {
        let held = std::mem::take(&mut self.merged_areas);
        let mut bands = FxHashMap::default();
        for area in held.into_iter().chain(added) {
            add_area(&mut self.merged_areas, &mut bands, area);
        }
    }

    /// Sets the data validations.
    pub(crate) fn set_validations(&mut self, validations: Vec<crate::Validation>) {
        self.validations = validations;
    }

    /// Sets the conditional formats.
    pub(crate) fn set_conditional_formats(&mut self, formats: Vec<crate::ConditionalFormat>) {
        self.conditional_formats = formats;
    }

    /// Writes again, with `rewrite`, each formula of the validations and of the conditions of the
    /// conditional formats that `rewrite` gives a text for.
    pub(crate) fn rewrite_rule_formulas(&mut self, rewrite: &dyn Fn(&str) -> Option<String>) {
        let formulas = self
            .validations
            .iter_mut()
            .flat_map(|rule| [&mut rule.first, &mut rule.second])
            .chain(
                self.conditional_formats
                    .iter_mut()
                    .flat_map(|format| &mut format.entries)
                    .flat_map(crate::ConditionalEntry::formulas_mut),
            );
        for formula in formulas {
            if let Some(text) = rewrite(formula) {
                *formula = text;
            }
        }
    }

    /// Adds a table of the sheet.
    pub(crate) fn add_table(&mut self, table: crate::Table) {
        self.named_tables.push(table);
    }

    pub(crate) fn set_note(&mut self, pos: CellPos, note: Option<std::sync::Arc<crate::CellNote>>) {
        match note {
            Some(note) => self.notes.insert(pos, note),
            None => self.notes.remove(&pos),
        };
    }

    pub(crate) fn move_notes(&mut self, moved: &dyn Fn(CellPos) -> Option<CellPos>) {
        if !self.notes.is_empty() {
            self.notes = std::mem::take(&mut self.notes)
                .into_iter()
                .filter_map(|(pos, note)| Some((moved(pos)?, note)))
                .collect();
        }
    }

    /// Gives the formula of the cell at `pos`, which has to be there, the text `text`.
    pub(crate) fn set_formula_text(
        &mut self,
        tables: &mut Tables,
        pos: CellPos,
        text: &str,
        stale: bool,
    ) -> Result<bool, LimitError> {
        let Ok(column) = self
            .columns
            .binary_search_by_key(&pos.col, |(number, _)| *number)
        else {
            return Ok(false);
        };
        let column = &mut self.columns[column].1;
        let Ok(row) = column.rows.binary_search(&pos.row) else {
            return Ok(false);
        };
        let slot = tables.formulas.push(text)?;
        column.formulas[row] = slot;
        // A cell that was stale from its load stays so when it is given its text again, so that
        // a rewrite that only moves its references does not make its readers due.
        let from_load = column.tags[row] & (STALE_BIT | LOAD_BIT) == STALE_BIT | LOAD_BIT;
        column.tags[row] = (column.tags[row] & !SHARED_BIT & !ANCHOR_BIT & !STALE_BIT & !LOAD_BIT)
            | if stale { STALE_BIT } else { 0 }
            | if stale && from_load { LOAD_BIT } else { 0 };
        Ok(true)
    }

    /// Forgets that the cells from `first` to `last` are the area of an array formula; their
    /// formulas are cleared one by one.
    pub(crate) fn remove_array(&mut self, first: CellPos, last: CellPos) {
        self.arrays.retain(|area| *area != (first, last));
        self.array_places.clear();
        self.dynamic_arrays.retain(|pos| *pos != first);
        self.declared_dynamic.retain(|pos| *pos != first);
        self.frozen_spills.retain(|pos| *pos != first);
    }

    /// Freezes the dynamic arrays that start at `firsts` (see `SheetView::frozen_spills`).
    pub(crate) fn freeze_spills(&mut self, firsts: &[CellPos]) {
        let mut frozen: FxHashSet<CellPos> = self.frozen_spills.iter().copied().collect();
        for first in firsts {
            if frozen.insert(*first) {
                self.frozen_spills.push(*first);
            }
        }
    }

    /// Where the array that starts at `first` is in `arrays`: the place that a search found before when the area is
    /// still there, and a search of all the areas otherwise.
    fn place_array(&mut self, first: CellPos) -> Option<usize> {
        if let Some(at) = self.array_places.get(&first)
            && self
                .arrays
                .get(*at)
                .is_some_and(|(start, _)| *start == first)
        {
            return Some(*at);
        }
        self.array_places.clear();
        for (at, (start, _)) in self.arrays.iter().enumerate() {
            self.array_places.entry(*start).or_insert(at);
        }
        self.array_places.get(&first).copied()
    }

    /// The cell at `pos` as it is stored, wherever the column holds it.
    fn encoded_at(&self, pos: CellPos) -> Option<Encoded> {
        let at = self
            .columns
            .binary_search_by_key(&pos.col, |(number, _)| *number)
            .ok()?;
        self.columns[at].1.entry(pos.row)
    }

    /// Makes the area of the array formula that starts at `first` end at `last`: the cells that the
    /// area gains hold the formula of the array and the cells that it loses, which still hold the
    /// text that filled them, are emptied. The cells that the area gains may stay pending: the columns from the
    /// first to the last of the pair that is returned are to be sealed before the sheet is read. `None` when no
    /// array starts at `first`.
    pub(crate) fn resize_array(
        &mut self,
        tables: &Tables,
        first: CellPos,
        last: CellPos,
    ) -> Option<(u32, u32)> {
        let at = self.place_array(first)?;
        let old = self.arrays[at].1;
        let (_, _, slot) = self.encoded_at(first).filter(|(_, _, slot)| *slot != 0)?;
        let columns = (first.col, old.col.max(last.col));
        if old == last {
            return Some(columns);
        }
        let text = tables.formulas.get(slot);
        let inside = |pos: CellPos, (from, to): (CellPos, CellPos)| {
            (from.row..=to.row).contains(&pos.row) && (from.col..=to.col).contains(&pos.col)
        };
        for col in first.col..=old.col.max(last.col) {
            for row in first.row..=old.row.max(last.row) {
                let pos = CellPos { row, col };
                match (inside(pos, (first, old)), inside(pos, (first, last))) {
                    (true, false) => {
                        let holds = self.encoded_at(pos).is_some_and(|(_, _, held)| {
                            held != 0 && tables.formulas.get(held) == text
                        });
                        if holds {
                            self.set_encoded(pos, (EMPTY, 0, 0));
                        }
                    }
                    (false, true) => self.set_encoded(pos, (EMPTY, 0, slot)),
                    _ => {}
                }
            }
        }
        self.arrays[at].1 = last;
        Some(columns)
    }

    pub(crate) fn set_visibility(&mut self, visibility: Visibility) {
        self.visibility = visibility;
    }

    pub(crate) fn visibility(&self) -> Visibility {
        self.visibility
    }

    pub(crate) fn set_name(&mut self, name: &str) {
        name.clone_into(&mut self.name);
    }

    /// A copy of the sheet called `name`, which is shown whatever the sheet is, and which has no
    /// part of its own in a package.
    pub(crate) fn copy_as(&self, name: &str) -> Self {
        let mut copy = self.clone();
        name.clone_into(&mut copy.name);
        copy.visibility = Visibility::Visible;
        copy.appearance.opaque = None;
        copy
    }

    /// Takes the table called `name` from the sheet.
    pub(crate) fn take_table(&mut self, name: &str) -> Option<crate::Table> {
        let place = self
            .named_tables
            .iter()
            .position(|table| table.name == name)?;
        Some(self.named_tables.remove(place))
    }

    /// The tables, to give each a name of its own.
    pub(crate) fn named_tables_mut(&mut self) -> &mut [crate::Table] {
        &mut self.named_tables
    }

    pub(crate) fn replace_row_attrs(&mut self, first: u32, last: u32, attrs: &LineAttrs) {
        self.appearance.replace_rows(first, last, attrs);
    }

    pub(crate) fn replace_column_attrs(&mut self, first: u32, last: u32, attrs: &LineAttrs) {
        self.appearance.replace_columns(first, last, attrs);
    }

    pub(crate) fn set_opaque(&mut self, opaque: crate::SheetOpaque) {
        self.appearance.opaque = Some(opaque);
    }

    pub(crate) fn opaque_mut(&mut self) -> Option<&mut crate::SheetOpaque> {
        self.appearance.opaque.as_mut()
    }

    /// Turns the formula of the cell at `pos` into the value it caches; `false` when the sheet
    /// has no cell there.
    pub(crate) fn clear_formula(&mut self, pos: CellPos) -> bool {
        let Ok(column) = self
            .columns
            .binary_search_by_key(&pos.col, |(number, _)| *number)
        else {
            return false;
        };
        let column = &mut self.columns[column].1;
        let Ok(row) = column.rows.binary_search(&pos.row) else {
            return false;
        };
        column.formulas[row] = 0;
        column.tags[row] &= !SHARED_BIT & !ANCHOR_BIT & !STALE_BIT & !LOAD_BIT;
        true
    }

    /// Forgets the shared formula groups, once none of the cells is a member of one; the cells
    /// that carried the text of a group keep it as their own.
    pub(crate) fn drop_shared_groups(&mut self) -> Result<(), EditError> {
        let member = self
            .columns
            .iter()
            .any(|(_, column)| column.tags.iter().any(|tag| tag & SHARED_BIT != 0));
        if member {
            return Err(EditError::SharedFormulas);
        }
        for (_, column) in &mut self.columns {
            for tag in &mut column.tags {
                *tag &= !ANCHOR_BIT;
            }
        }
        self.has_shared = false;
        self.shared_anchors.clear();
        self.shared_valid.clear();
        self.recalculated_groups.clear();
        self.shared_texts = FxHashMap::default();
        self.history = FxHashMap::default();
        Ok(())
    }

    /// Confirms that deleting `count` rows or columns from `first` stays inside the coordinates
    /// and cuts no array formula: one that lies whole inside what is deleted goes with it.
    pub(crate) fn check_deletion(
        &self,
        line: Line,
        first: u32,
        count: u32,
    ) -> Result<(), EditError> {
        let end = first.checked_add(count).ok_or(EditError::OutOfRange)?;
        let coordinate: fn(CellPos) -> u32 = match line {
            Line::Rows => |pos| pos.row,
            Line::Columns => |pos| pos.col,
        };
        if self.arrays.iter().any(|(a, b)| {
            coordinate(*a) < end
                && coordinate(*b) >= first
                && !(coordinate(*a) >= first && coordinate(*b) < end)
        }) {
            return Err(EditError::ArrayCut);
        }
        Ok(())
    }

    /// Confirms that inserting `count` rows or columns before `first` fits the sheet, pushes no
    /// cell out of it and cuts no array formula.
    pub(crate) fn check_insertion(
        &self,
        line: Line,
        first: u32,
        count: u32,
    ) -> Result<(), EditError> {
        let (limit, coordinate): (u32, fn(CellPos) -> u32) = match line {
            Line::Rows => (MAX_ROWS, |pos| pos.row),
            Line::Columns => (MAX_COLS, |pos| pos.col),
        };
        let end = first.checked_add(count).ok_or(EditError::OutOfRange)?;
        if count == 0 || end > limit {
            return Err(EditError::OutOfRange);
        }
        if self
            .arrays
            .iter()
            .any(|(a, b)| coordinate(*a) <= first && coordinate(*b) >= first)
        {
            return Err(EditError::ArrayCut);
        }
        let last = match line {
            Line::Rows => self
                .columns
                .iter()
                .filter_map(|(_, column)| column.last_row())
                .max(),
            Line::Columns => self
                .columns
                .iter()
                .rev()
                .find(|(_, column)| column.last_row().is_some())
                .map(|(col, _)| *col),
        };
        // Only cells with a value stop the insertion; the attributes of the lines that fall off
        // the sheet are dropped, as the oracle drops them.
        if last.is_some_and(|last| last >= first && last + count >= limit) {
            return Err(EditError::OutOfRange);
        }
        Ok(())
    }

    /// Whether a column of the sheet has a cell style of its own.
    pub(crate) fn has_styled_columns(&self) -> bool {
        self.appearance.styled_columns().next().is_some()
    }

    /// Inserts `count` empty rows or columns before `first` and moves the cells and what the
    /// sheet carries from there on.
    pub(crate) fn insert_lines(
        &mut self,
        line: Line,
        first: u32,
        count: u32,
        default: u32,
    ) -> Result<(), EditError> {
        if self.has_shared {
            return Err(EditError::SharedFormulas);
        }
        self.check_insertion(line, first, count)?;
        self.seal();
        let moved = |pos: CellPos| -> CellPos {
            match line {
                Line::Rows if pos.row >= first => CellPos {
                    row: pos.row + count,
                    ..pos
                },
                Line::Columns if pos.col >= first => CellPos {
                    col: pos.col + count,
                    ..pos
                },
                _ => pos,
            }
        };
        match line {
            Line::Columns => {
                for (col, _) in &mut self.columns {
                    if *col >= first {
                        *col += count;
                    }
                }
                self.appearance.insert_columns(first, count);
            }
            Line::Rows => {
                for (_, column) in &mut self.columns {
                    column.insert_rows(first, count);
                }
                self.appearance.insert_rows(first, count, default);
            }
        }
        self.last_column = 0;
        for (a, b) in &mut self.arrays {
            *a = moved(*a);
            *b = moved(*b);
        }
        self.dynamic_arrays = self.dynamic_arrays.iter().map(|pos| moved(*pos)).collect();
        self.declared_dynamic = self
            .declared_dynamic
            .iter()
            .map(|pos| moved(*pos))
            .collect();
        self.frozen_spills = self.frozen_spills.iter().map(|pos| moved(*pos)).collect();
        self.move_areas(
            line,
            |low, high, limit| crate::span_after_insertion(low, high, first, count, limit),
            |low, high, limit| crate::rule_span_after_insertion(low, high, first, count, limit),
            |_| true,
            |low, last| crate::keeps_hidden_buttons(low, last, true, first, count),
        );
        Ok(())
    }

    /// Moves the areas of the validations, the conditional formats, the merged
    /// cells and the automatic filter along `line`, to the ends that `span` gives for the ones they have and the length of the axis; an
    /// area it gives nothing for is gone, and with its last area the object. The validations and
    /// the conditional formats take `rule_span`, and a merged area stays only where `keeps_merge`
    /// holds for its first line. The filter keeps its hidden buttons where `keeps_buttons` holds for
    /// its first and last lines.
    fn move_areas(
        &mut self,
        line: Line,
        span: impl Fn(u32, u32, u32) -> Option<(u32, u32)>,
        rule_span: impl Fn(u32, u32, u32) -> Option<(u32, u32)>,
        keeps_merge: impl Fn(u32) -> bool,
        keeps_buttons: impl Fn(u32, u32) -> bool,
    ) {
        let along = |(a, b): (CellPos, CellPos),
                     span: &dyn Fn(u32, u32, u32) -> Option<(u32, u32)>| {
            match line {
                Line::Rows => {
                    let (low, high) = span(a.row, b.row, crate::MAX_ROWS)?;
                    Some((CellPos { row: low, ..a }, CellPos { row: high, ..b }))
                }
                Line::Columns => {
                    let (low, high) = span(a.col, b.col, crate::MAX_COLS)?;
                    Some((CellPos { col: low, ..a }, CellPos { col: high, ..b }))
                }
            }
        };
        let moved = |area| along(area, &span);
        let kept = |areas: &mut Vec<(CellPos, CellPos)>| {
            let had = !areas.is_empty();
            *areas = areas
                .iter()
                .filter_map(|area| along(*area, &rule_span))
                .collect();
            !(had && areas.is_empty())
        };
        self.validations.retain_mut(|rule| {
            // The base moves as a cell does, and stays in its place when its line is deleted.
            if let Some((base, _)) = along((rule.base, rule.base), &span) {
                rule.base = base;
            }
            kept(&mut rule.areas)
        });
        self.conditional_formats
            .retain_mut(|format| kept(&mut format.areas));
        if let Some(setup) = &mut self.print_setup {
            setup.areas = setup.areas.iter().filter_map(|area| moved(*area)).collect();
            let repeated = match line {
                Line::Rows => &mut setup.title_rows,
                Line::Columns => &mut setup.title_columns,
            };
            *repeated = repeated.and_then(|(first, last)| {
                let limit = match line {
                    Line::Rows => crate::MAX_ROWS,
                    Line::Columns => crate::MAX_COLS,
                };
                span(first, last, limit)
            });
        }
        self.merged_areas = self
            .merged_areas
            .iter()
            .filter(|(first, _)| {
                keeps_merge(match line {
                    Line::Rows => first.row,
                    Line::Columns => first.col,
                })
            })
            .filter_map(|area| moved(*area))
            .filter(|(first, last)| first != last)
            .collect();
        self.move_autofilter(line, &span, keeps_buttons);
        self.named_tables.retain_mut(|table| {
            let columns = table.columns.len();
            moved(table.area).is_some_and(|area| {
                // The names go with their columns; a new one is named by its place, as the office does.
                if matches!(line, Line::Columns) {
                    let before =
                        |col: u32| moved((CellPos { row: 0, col }, CellPos { row: 0, col }));
                    let mut names = vec![String::new(); (area.1.col - area.0.col + 1) as usize];
                    for (col, name) in (table.area.0.col..).zip(table.columns.drain(..columns)) {
                        if let Some((at, _)) = before(col)
                            && let Some(slot) =
                                names.get_mut((at.col.wrapping_sub(area.0.col)) as usize)
                        {
                            *slot = name;
                        }
                    }
                    // A new column is `Column` and its place, or the next number that no
                    // other column of the table has.
                    for place in 0..names.len() {
                        if names[place].is_empty()
                            && let Some(name) = (place + 1..=place + 1 + names.len())
                                .map(|number| format!("Column{number}"))
                                .find(|name| {
                                    !names.iter().any(|taken| crate::is_same_name(taken, name))
                                })
                        {
                            names[place] = name;
                        }
                    }
                    table.columns = names;
                }
                table.area = area;
                true
            })
        });
    }

    /// Moves the automatic filter along `line` to the ends that `span` gives, as
    /// [`Self::move_areas`] does; a filter with no cell left is gone.
    fn move_autofilter(
        &mut self,
        line: Line,
        span: impl Fn(u32, u32, u32) -> Option<(u32, u32)>,
        keeps_buttons: impl Fn(u32, u32) -> bool,
    ) {
        self.autofilter = self.autofilter.take().and_then(|mut filter| {
            let (low, last_line) = match line {
                Line::Rows => (filter.first.row, filter.last.row),
                Line::Columns => (filter.first.col, filter.last.col),
            };
            if !keeps_buttons(low, last_line) {
                filter.hidden_buttons.clear();
            }
            let (first, last) = match line {
                Line::Rows => {
                    let (low, high) = span(filter.first.row, filter.last.row, crate::MAX_ROWS)?;
                    (
                        CellPos {
                            row: low,
                            ..filter.first
                        },
                        CellPos {
                            row: high,
                            ..filter.last
                        },
                    )
                }
                Line::Columns => {
                    let (low, high) = span(filter.first.col, filter.last.col, crate::MAX_COLS)?;
                    (
                        CellPos {
                            col: low,
                            ..filter.first
                        },
                        CellPos {
                            col: high,
                            ..filter.last
                        },
                    )
                }
            };
            if matches!(line, Line::Columns) {
                // The columns of the conditions are counted from the first of the range. The
                // condition of a deleted column goes, and with it those that follow it, as the
                // office drops them.
                let from = filter.first.col;
                let field = |field: u32| {
                    let col = from.checked_add(field)?;
                    span(col, col, crate::MAX_COLS).map(|(col, _)| col.saturating_sub(first.col))
                };
                let mut left = 0;
                for condition in &mut filter.conditions {
                    let Some(moved) = field(condition.field) else {
                        break;
                    };
                    condition.field = moved;
                    left += 1;
                }
                filter.conditions.truncate(left);
                filter.hidden_buttons = filter
                    .hidden_buttons
                    .iter()
                    .filter_map(|hidden| field(*hidden))
                    .collect();
            }
            (filter.first, filter.last) = (first, last);
            Some(filter)
        });
    }

    /// Deletes `count` rows or columns from `first` and moves the cells and what the sheet
    /// carries after them.
    pub(crate) fn delete_lines(
        &mut self,
        line: Line,
        first: u32,
        count: u32,
    ) -> Result<(), EditError> {
        if self.has_shared {
            return Err(EditError::SharedFormulas);
        }
        self.check_deletion(line, first, count)?;
        let end = first + count;
        let coordinate: fn(CellPos) -> u32 = match line {
            Line::Rows => |pos| pos.row,
            Line::Columns => |pos| pos.col,
        };
        self.seal();
        let moved = |pos: CellPos| -> CellPos {
            match line {
                Line::Rows if pos.row >= end => CellPos {
                    row: pos.row - count,
                    ..pos
                },
                Line::Columns if pos.col >= end => CellPos {
                    col: pos.col - count,
                    ..pos
                },
                _ => pos,
            }
        };
        match line {
            Line::Columns => {
                self.columns.retain(|(col, _)| *col < first || *col >= end);
                for (col, _) in &mut self.columns {
                    if *col >= end {
                        *col -= count;
                    }
                }
                self.appearance.delete_columns(first, count);
            }
            Line::Rows => {
                for (_, column) in &mut self.columns {
                    column.delete_rows(first, count);
                }
                self.columns.retain(|(_, column)| !column.rows.is_empty());
                self.appearance.delete_rows(first, count);
            }
        }
        self.len = self
            .columns
            .iter()
            .map(|(_, column)| column.rows.len())
            .sum();
        self.last_column = 0;
        self.arrays
            .retain(|(a, b)| coordinate(*a) < first || coordinate(*b) >= end);
        self.array_places.clear();
        for (a, b) in &mut self.arrays {
            *a = moved(*a);
            *b = moved(*b);
        }
        self.dynamic_arrays = self
            .dynamic_arrays
            .iter()
            .filter(|pos| coordinate(**pos) < first || coordinate(**pos) >= end)
            .map(|pos| moved(*pos))
            .collect();
        self.declared_dynamic = self
            .declared_dynamic
            .iter()
            .filter(|pos| coordinate(**pos) < first || coordinate(**pos) >= end)
            .map(|pos| moved(*pos))
            .collect();
        self.frozen_spills = self
            .frozen_spills
            .iter()
            .filter(|pos| coordinate(**pos) < first || coordinate(**pos) >= end)
            .map(|pos| moved(*pos))
            .collect();
        let span = |low, high, limit| crate::span_after_deletion(low, high, first, count, limit);
        // A merged area goes with its first row or column.
        self.move_areas(
            line,
            span,
            span,
            |low| low < first || low >= end,
            |low, last| crate::keeps_hidden_buttons(low, last, false, first, count),
        );
        Ok(())
    }
}

/// Adds a sheet to a workbook cell by cell.
#[derive(Debug)]
pub struct SheetBuilder<'a> {
    workbook: &'a mut Workbook,
    sheet: Sheet,
    /// The formula texts and slots the workbook held when the builder started.
    formulas_at_start: (usize, usize),
    /// The merged areas of the sheet by the bands of [`MERGE_BAND_ROWS`] rows they touch, as their
    /// places in its list, so that an area is checked only against the ones near it.
    merge_bands: FxHashMap<u32, Vec<usize>>,
    /// The columns that have a cell style that is not recorded yet, first and last.
    expected_column_styles: Vec<(u32, u32)>,
}

/// The rows of a band of the index of merged areas that a builder keeps.
const MERGE_BAND_ROWS: u32 = 64;

/// Adds the area from `first` to `last` to `areas`, unless it is a single cell or overlaps one of
/// them; `bands` numbers, by their rows, the areas that `areas` holds.
fn add_area(
    areas: &mut Vec<(CellPos, CellPos)>,
    bands: &mut FxHashMap<u32, Vec<usize>>,
    (first, last): (CellPos, CellPos),
) -> bool {
    if first == last || first.row > last.row || first.col > last.col {
        return false;
    }
    let overlaps = |index: &usize| {
        areas.get(*index).is_some_and(|(a, b)| {
            a.row <= last.row && first.row <= b.row && a.col <= last.col && first.col <= b.col
        })
    };
    let crossed = first.row / MERGE_BAND_ROWS..=last.row / MERGE_BAND_ROWS;
    if crossed.clone().any(|band| {
        bands
            .get(&band)
            .is_some_and(|found| found.iter().any(overlaps))
    }) {
        return false;
    }
    for band in crossed {
        bands.entry(band).or_default().push(areas.len());
    }
    areas.push((first, last));
    true
}

impl<'a> SheetBuilder<'a> {
    pub(crate) fn new(workbook: &'a mut Workbook, name: String) -> Self {
        let formulas_at_start = (
            workbook.tables.formulas.text.len(),
            workbook.tables.formulas.ends.len(),
        );
        Self {
            workbook,
            formulas_at_start,
            merge_bands: FxHashMap::default(),
            expected_column_styles: Vec::new(),
            sheet: Sheet {
                name,
                visibility: Visibility::Visible,
                columns: Vec::new(),
                shared_anchors: BTreeMap::new(),
                arrays: Vec::new(),
                array_places: FxHashMap::default(),
                dynamic_arrays: Vec::new(),
                notes: BTreeMap::new(),
                declared_dynamic: Vec::new(),
                frozen_spills: Vec::new(),
                shared_valid: BTreeSet::new(),
                recalculated_groups: BTreeSet::new(),
                shared_texts: FxHashMap::default(),
                history: FxHashMap::default(),
                has_shared: false,
                validations: Vec::new(),
                conditional_formats: Vec::new(),
                merged_areas: Vec::new(),
                named_tables: Vec::new(),
                protected: false,
                autofilter: None,
                print_setup: None,
                appearance: Appearance::default(),
                last_column: 0,
                len: 0,
            },
        }
    }

    /// Sets the automatic filter of the sheet.
    pub fn set_autofilter(&mut self, filter: crate::AutoFilter) {
        self.sheet.autofilter = Some(filter);
    }

    /// Sets the print ranges and the repeated rows and columns of the sheet.
    pub fn set_print_setup(&mut self, setup: crate::PrintSetup) {
        self.sheet.print_setup = Some(setup);
    }

    /// Adds a data validation of the sheet.
    pub fn add_validation(&mut self, validation: crate::Validation) {
        self.sheet.validations.push(validation);
    }

    /// Adds a conditional format of the sheet.
    pub fn add_conditional_format(&mut self, format: crate::ConditionalFormat) {
        self.sheet.conditional_formats.push(format);
    }

    /// Adds a table of the sheet.
    pub fn add_table(&mut self, table: crate::Table) {
        self.sheet.named_tables.push(table);
    }

    /// Adds a merged area of the sheet, from `first` to `last`, unless it is a single cell or
    /// overlaps an area that the sheet has; returns whether it was added.
    pub fn add_merged_area(&mut self, first: CellPos, last: CellPos) -> bool {
        add_area(
            &mut self.sheet.merged_areas,
            &mut self.merge_bands,
            (first, last),
        )
    }

    /// Sets whether the sheet is protected.
    pub fn set_protected(&mut self, protected: bool) {
        self.sheet.protected = protected;
    }

    /// Sets what the sheet carries from its package.
    pub fn set_opaque(&mut self, opaque: SheetOpaque) {
        self.sheet.appearance.opaque = Some(opaque);
    }

    /// Records that the text of the cell at `pos`, which is `plain` without its formatting, has
    /// the formatting that `formatted` holds as its package writes it.
    pub fn set_rich_text(&mut self, pos: CellPos, plain: &str, formatted: &str) {
        self.sheet.appearance.set_rich(pos, plain, formatted);
    }

    /// Records the attributes of the row at `row`, which it keeps if it has some.
    pub fn set_row_attrs(&mut self, row: u32, attrs: &LineAttrs) {
        self.sheet.appearance.set_row(row, attrs);
    }

    /// Records the attributes of the rows from `first` to `last`; a row that already has
    /// attributes keeps them.
    pub fn set_row_run(&mut self, first: u32, last: u32, attrs: &LineAttrs) {
        self.sheet.appearance.set_rows(first, last, attrs);
    }

    /// Makes the rows from `first` to `last` that are hidden rows that a filter hides.
    pub fn mark_filtered_rows(&mut self, first: u32, last: u32) {
        self.sheet.appearance.filter_hidden_rows(first, last);
    }

    /// Records the attributes of the columns from `first` to `last`; a column that already has
    /// attributes keeps them.
    pub fn set_column_attrs(&mut self, first: u32, last: u32, attrs: &LineAttrs) {
        self.sheet.appearance.set_columns(first, last, attrs);
    }

    /// Records the width of the columns of the sheet that have none of their own; `None` is
    /// [`Size::STANDARD_COLUMN`](crate::Size::STANDARD_COLUMN).
    pub fn set_default_column_width(&mut self, width: Option<crate::Size>) {
        self.sheet.appearance.default_column_width = width;
    }

    /// Gives the cell at `pos` the note `note`.
    pub fn set_note(&mut self, pos: CellPos, note: crate::CellNote) {
        self.sheet.set_note(pos, Some(std::sync::Arc::new(note)));
    }

    /// Records the style that the cell at `pos` has in its package, whether the cell holds a
    /// value or not.
    pub fn set_cell_style(&mut self, pos: CellPos, style: u32) {
        self.sheet.appearance.set_style(pos, style);
    }

    /// Records the style of the cells from the row `first` to the row `last` of column `col`,
    /// whether they hold a value or not.
    pub fn set_style_run(&mut self, col: u32, first: u32, last: u32, style: u32) {
        self.sheet.appearance.set_style_run(&StyleRun {
            col,
            first,
            last,
            style,
        });
    }

    /// Whether the row or the column of `pos` has a style that its cells take when they have none.
    #[must_use]
    pub fn line_style_at(&self, pos: CellPos) -> bool {
        self.sheet.appearance.line_style(pos).is_some()
            || self
                .expected_column_styles
                .iter()
                .any(|&(first, last)| (first..=last).contains(&pos.col))
    }

    /// Whether [`Self::expect_column_style`] was given some column.
    #[must_use]
    pub fn expects_column_style(&self) -> bool {
        !self.expected_column_styles.is_empty()
    }

    /// Says that the columns from `first` to `last` have a cell style that is recorded later, so
    /// that [`Self::line_style_at`] counts it for the cells read before.
    pub fn expect_column_style(&mut self, first: u32, last: u32) {
        self.expected_column_styles.push((first, last));
    }

    /// The style of the cells of the workbook that have none (see
    /// [`Workbook::default_cell_style`]).
    #[must_use]
    pub fn default_cell_style(&self) -> &crate::CellStyle {
        self.workbook.default_cell_style()
    }

    /// The cell style of the number `number` of the workbook.
    #[must_use]
    pub fn cell_style(&self, number: u32) -> Option<&crate::CellStyle> {
        self.workbook
            .cell_styles()
            .get(usize::try_from(number).ok()?)
    }

    /// Sets whether the sheet is shown.
    pub fn set_visibility(&mut self, visibility: Visibility) {
        self.sheet.visibility = visibility;
    }

    /// Stores `cell` at `pos`, replacing any previous cell.
    ///
    /// # Errors
    ///
    /// Returns a [`LimitError`] when the workbook would hold more strings or formula text
    /// than the store can address.
    pub fn set(&mut self, pos: CellPos, cell: &Cell) -> Result<(), LimitError> {
        let value = match &cell.value {
            Value::Empty => ValueRef::Empty,
            Value::Number(number) => ValueRef::Number(*number),
            Value::EmptyResult => ValueRef::Number(0.0),
            Value::Bool(flag) => ValueRef::Bool(*flag),
            Value::Text(text) => ValueRef::Text(text),
            Value::Error(kind) => ValueRef::Error(kind.clone()),
        };
        let formula = cell.formula.as_ref().map(|formula| match formula {
            Formula::Text(text) => FormulaRef::Text(text),
            Formula::Shared { index } => FormulaRef::Shared { index: *index },
        });
        self.set_view(pos, &value, formula, cell.stale)
    }

    fn encode(
        &mut self,
        value: &ValueRef<'_>,
        formula: Option<FormulaRef<'_>>,
        stale: bool,
    ) -> Result<Encoded, LimitError> {
        let tables = &mut self.workbook.tables;
        let (kind, payload) = tables.encode_value(value)?;
        let (formula, shared) = tables.encode_formula(formula)?;
        let tag = kind | shared | if stale { STALE_BIT } else { 0 };
        self.sheet.has_shared |= shared != 0;
        Ok((tag, payload, formula))
    }

    /// Stores a cell given by borrowed parts at `pos`, replacing any previous cell.
    ///
    /// # Errors
    ///
    /// Returns a [`LimitError`] when the workbook would hold more strings or formula text
    /// than the store can address.
    pub fn set_view(
        &mut self,
        pos: CellPos,
        value: &ValueRef<'_>,
        formula: Option<FormulaRef<'_>>,
        stale: bool,
    ) -> Result<(), LimitError> {
        let cell = self.encode(value, formula, stale)?;
        self.sheet.set_encoded(pos, cell);
        Ok(())
    }

    /// Stores a cell read from a file at `pos`. Where two cells share an address, a cell with
    /// a formula is not replaced by one without; `member` names the shared formula group of
    /// the cell, if any. A group none of whose anchors covers itself loses all its cells
    /// when the sheet is finished with [`SheetBuilder::finish_loaded`], as if they had not
    /// been written.
    ///
    /// # Errors
    ///
    /// Returns a [`LimitError`] when the workbook would hold more strings or formula text
    /// than the store can address.
    pub fn load_view(
        &mut self,
        pos: CellPos,
        value: &ValueRef<'_>,
        formula: Option<FormulaRef<'_>>,
        stale: bool,
        member: Option<SharedMember>,
    ) -> Result<(), LimitError> {
        let mut cell = self.encode(value, formula, stale)?;
        if stale {
            cell.0 |= LOAD_BIT;
        }
        self.sheet.has_shared |= member.is_some();
        self.sheet.load(pos, cell, member);
        Ok(())
    }

    /// Has every cell of the shared group `group` calculated again, and its readers with it, when
    /// the sheet is finished with [`SheetBuilder::finish_loaded`].
    pub fn recalculate_shared_group(&mut self, group: u32) {
        self.sheet.recalculated_groups.insert(group);
    }

    /// Writes the array formula `text` into every cell from `first` to `last`, as a cell
    /// that has to be recalculated. The text is stored once for all of them.
    ///
    /// `last` is expected not to precede `first`.
    ///
    /// # Errors
    ///
    /// Returns [`LimitError::ArrayCells`] when the area holds more than [`max_array_cells`]
    /// cells, and another [`LimitError`] when the workbook would hold more formula text than
    /// the store can address.
    pub fn fill_array(
        &mut self,
        first: CellPos,
        last: CellPos,
        text: &str,
    ) -> Result<(), LimitError> {
        debug_assert!(first.row <= last.row && first.col <= last.col);
        let cells = (u64::from(last.row.saturating_sub(first.row)) + 1)
            * (u64::from(last.col.saturating_sub(first.col)) + 1);
        if cells > max_array_cells() {
            return Err(LimitError::ArrayCells);
        }
        let slot = self.workbook.tables.formulas.push(text)?;
        self.sheet.arrays.push((first, last));
        let cell = (EMPTY | STALE_BIT | LOAD_BIT, 0, slot);
        for col in first.col..=last.col {
            for row in first.row..=last.row {
                self.sheet.load(CellPos { row, col }, cell, None);
            }
        }
        Ok(())
    }

    /// Marks the array formula that starts at `first` as dynamic: the file says its result
    /// spills over the cells below and to the right of it.
    pub fn mark_dynamic_array(&mut self, first: CellPos) {
        self.sheet.dynamic_arrays.push(first);
    }

    /// Records that the file says the array formula that starts at `first` is dynamic, though the office calculates it
    /// as a legacy array and it does not spill (see [`SheetView::declared_dynamic_arrays`]).
    pub fn mark_declared_dynamic_array(&mut self, first: CellPos) {
        self.sheet.declared_dynamic.push(first);
    }

    /// Records the cell that carries the formula text of shared group `index`.
    pub fn set_shared_anchor(&mut self, index: u32, anchor: CellPos) {
        self.sheet.shared_anchors.insert(index, anchor);
    }

    /// Stores every cell and shared-formula anchor of `other`, a sheet of another workbook.
    ///
    /// All strings and formula texts of the workbook of `other` are brought in, so `other`
    /// should belong to a workbook built for that sheet alone. A builder that returned an
    /// error holds a partial sheet and should be dropped.
    ///
    /// # Errors
    ///
    /// Returns [`AbsorbError::Overlap`] when both sheets hold a cell at the same address, and
    /// [`AbsorbError::Limit`] when the workbook would hold more strings or formula text than
    /// the store can address.
    pub fn absorb(&mut self, other: &SheetView<'_>) -> Result<(), AbsorbError> {
        let remap = self.workbook.tables.merge(other.tables)?;
        for (col, source) in &other.sheet.columns {
            // Cells that all follow the last row of this column are appended as a block.
            let below = match (
                self.sheet
                    .column(*col)
                    .and_then(|column| column.rows.last()),
                source.rows.first(),
            ) {
                (Some(last), Some(first)) => last < first,
                _ => true,
            };
            let column = self.sheet.column_mut(*col);
            if below {
                column.reserve(source.rows.len());
            }
            let mut added = 0;
            for index in 0..source.rows.len() {
                let (payload, slot) = remap.cell(
                    source.tags[index],
                    source.payloads[index],
                    source.formulas[index],
                );
                let cell = (source.tags[index], payload, slot);
                if below {
                    column.push(source.rows[index], cell);
                } else if column.entry(source.rows[index]).is_some() {
                    return Err(AbsorbError::Overlap);
                } else {
                    column.set(source.rows[index], cell);
                }
                added += 1;
            }
            self.sheet.len += added;
        }
        self.sheet.arrays.extend_from_slice(&other.sheet.arrays);
        self.sheet
            .dynamic_arrays
            .extend_from_slice(&other.sheet.dynamic_arrays);
        self.sheet
            .declared_dynamic
            .extend_from_slice(&other.sheet.declared_dynamic);
        self.sheet
            .frozen_spills
            .extend_from_slice(&other.sheet.frozen_spills);
        for (index, anchor) in &other.sheet.shared_anchors {
            self.sheet.shared_anchors.insert(*index, *anchor);
        }
        self.sheet
            .shared_valid
            .extend(other.sheet.shared_valid.iter().copied());
        self.sheet
            .recalculated_groups
            .extend(other.sheet.recalculated_groups.iter().copied());
        self.sheet.shared_texts.extend(
            other
                .sheet
                .shared_texts
                .iter()
                .map(|(pos, group)| (*pos, *group)),
        );
        for (pos, writes) in &other.sheet.history {
            let writes = writes
                .iter()
                .map(|((tag, payload, slot), group)| {
                    let (payload, slot) = remap.cell(*tag, *payload, *slot);
                    ((*tag, payload, slot), *group)
                })
                .collect();
            self.sheet.history.insert(*pos, writes);
        }
        self.sheet.has_shared |= other.sheet.has_shared;
        self.sheet.appearance.absorb(&other.sheet.appearance);
        Ok(())
    }

    /// Drops the sheet and the formula texts it brought into the workbook.
    pub fn discard(self) {
        let (text, ends) = self.formulas_at_start;
        let formulas = &mut self.workbook.tables.formulas;
        formulas.text.truncate(text);
        formulas.ends.truncate(ends);
    }

    /// Adds the sheet to the workbook.
    pub fn finish(mut self) {
        self.sheet.seal();
        self.workbook.push_sheet(self.sheet);
    }

    /// Puts the sheet in the place of the sheet at `index`, which the workbook drops; the sheet
    /// joins the end when there is none at `index`.
    pub fn finish_at(mut self, index: usize) {
        self.sheet.seal();
        match self.workbook.sheets.get_mut(index) {
            Some(place) => *place = self.sheet,
            None => self.workbook.push_sheet(self.sheet),
        }
    }

    /// Adds the sheet to the workbook after removing the cells of the shared groups that have
    /// no valid anchor (see [`SheetBuilder::load_view`]), as `LibreOffice` loads them. The
    /// decision needs every cell of the sheet, so the sheet must not be a block that is
    /// absorbed into another one.
    pub fn finish_loaded(mut self) {
        self.sheet.seal();
        self.sheet.flag_recalculated_groups();
        self.sheet.drop_invalid_shared_groups();
        self.workbook.push_sheet(self.sheet);
    }
}

/// The value of a cell, borrowed from the workbook.
#[derive(Debug, Clone, PartialEq)]
pub enum ValueRef<'a> {
    /// No value.
    Empty,
    /// A number; dates are numbers too.
    Number(f64),
    /// A boolean.
    Bool(bool),
    /// Text.
    Text(&'a str),
    /// An error value.
    Error(ErrorKind),
}

/// The formula of a cell, borrowed from the workbook.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FormulaRef<'a> {
    /// Formula text as the file stores it, in the grammar of its format.
    Text(&'a str),
    /// A cell of a shared group; see [`SheetView::shared_anchor`].
    Shared {
        /// The group the cell belongs to.
        index: u32,
    },
}

/// One cell of a sheet, read from its columns.
#[derive(Debug, Clone, PartialEq)]
pub struct CellView<'a> {
    /// The constant or cached result.
    pub value: ValueRef<'a>,
    /// The formula, when the cell has one.
    pub formula: Option<FormulaRef<'a>>,
    /// Whether `value` is a cache that `LibreOffice` recalculates on load.
    pub stale: bool,
    /// Whether the cell is stale only because of what its file held when it was loaded, so that
    /// the formulas that read it keep their results; a cell that an operation flagged is not,
    /// nor is an array formula marked by [`crate::Workbook::mark_array_formulas_stale`] or a cell
    /// of a group given to [`SheetBuilder::recalculate_shared_group`].
    pub from_load: bool,
}

impl CellView<'_> {
    /// The cell as an owned [`Cell`].
    #[must_use]
    pub fn to_cell(&self) -> Cell {
        Cell {
            value: match &self.value {
                ValueRef::Empty => Value::Empty,
                ValueRef::Number(number) => Value::Number(*number),
                ValueRef::Bool(flag) => Value::Bool(*flag),
                ValueRef::Text(text) => Value::Text(Arc::from(*text)),
                ValueRef::Error(kind) => Value::Error(kind.clone()),
            },
            formula: self.formula.map(|formula| match formula {
                FormulaRef::Text(text) => Formula::Text(text.to_owned()),
                FormulaRef::Shared { index } => Formula::Shared { index },
            }),
            stale: self.stale,
        }
    }
}

fn view_at<'a>(tables: &'a Tables, column: &Column, index: usize) -> CellView<'a> {
    let tag = column.tags[index];
    CellView {
        value: tables.decode_value(tag & KIND_MASK, column.payloads[index]),
        formula: tables.decode_formula(tag, column.formulas[index]),
        stale: tag & STALE_BIT != 0,
        from_load: tag & LOAD_BIT != 0,
    }
}

/// A sheet of a workbook, with access to its cells.
#[derive(Debug, Clone, Copy)]
pub struct SheetView<'a> {
    tables: &'a Tables,
    sheet: &'a Sheet,
}

impl<'a> SheetView<'a> {
    /// The notes of the cells that the model holds, in the order of their rows.
    pub fn notes(
        &self,
    ) -> impl Iterator<Item = (CellPos, &'a std::sync::Arc<crate::CellNote>)> + use<'a> {
        self.sheet.notes.iter().map(|(pos, note)| (*pos, note))
    }

    /// The note of the cell at `pos` that the model holds.
    #[must_use]
    pub fn note(&self, pos: CellPos) -> Option<&'a std::sync::Arc<crate::CellNote>> {
        self.sheet.notes.get(&pos)
    }

    pub(crate) fn new(tables: &'a Tables, sheet: &'a Sheet) -> Self {
        Self { tables, sheet }
    }

    /// The sheet name.
    #[must_use]
    pub fn name(&self) -> &'a str {
        self.sheet.name()
    }

    /// Whether the sheet is shown.
    #[must_use]
    pub fn visibility(&self) -> Visibility {
        self.sheet.visibility
    }

    /// The number of non-empty cells.
    #[must_use]
    pub fn len(&self) -> usize {
        self.sheet.len
    }

    /// Whether the sheet has no cells.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.sheet.len == 0
    }

    /// The cell at `pos`, if it is not empty.
    #[must_use]
    pub fn get(&self, pos: CellPos) -> Option<CellView<'a>> {
        let (column, row) = self.sheet.find(pos)?;
        Some(view_at(self.tables, column, row))
    }

    /// The cell that carries the formula text of shared group `index`.
    #[must_use]
    pub fn shared_anchor(&self, index: u32) -> Option<CellPos> {
        self.sheet.shared_anchors.get(&index).copied()
    }

    /// What the sheet carries from its package, if it was read from one that carries it.
    #[must_use]
    pub fn opaque(&self) -> Option<&'a SheetOpaque> {
        self.sheet.appearance.opaque.as_ref()
    }

    /// The attributes of the rows that have any, as runs of consecutive rows: the first and
    /// last row and the attributes.
    pub fn row_attrs(&self) -> impl Iterator<Item = (u32, u32, &'a LineAttrs)> + use<'a> {
        let appearance = &self.sheet.appearance;
        appearance.runs(&appearance.rows)
    }

    /// The runs of [`row_attrs`](Self::row_attrs) that have a row in `first..=last`, found without
    /// walking the runs outside them.
    pub fn row_attrs_between(
        &self,
        first: u32,
        last: u32,
    ) -> impl Iterator<Item = (u32, u32, &'a LineAttrs)> + use<'a> {
        let appearance = &self.sheet.appearance;
        appearance.runs_between(&appearance.rows, first, last)
    }

    /// The attributes of the columns that have any, as runs of consecutive columns: the first
    /// and last column and the attributes.
    pub fn column_attrs(&self) -> impl Iterator<Item = (u32, u32, &'a LineAttrs)> + use<'a> {
        let appearance = &self.sheet.appearance;
        appearance.runs(&appearance.cols)
    }

    /// The attributes of the row at `row`, when it has any.
    #[must_use]
    pub fn row_attrs_at(&self, row: u32) -> Option<&'a LineAttrs> {
        self.sheet.appearance.row_attrs(row)
    }

    /// The attributes of the column at `col`, when it has any.
    #[must_use]
    pub fn column_attrs_at(&self, col: u32) -> Option<&'a LineAttrs> {
        self.sheet.appearance.column_attrs(col)
    }

    /// The width of the columns that have none of their own, when the sheet has one; without it
    /// they have [`Size::STANDARD_COLUMN`](crate::Size::STANDARD_COLUMN).
    #[must_use]
    pub fn default_column_width(&self) -> Option<crate::Size> {
        self.sheet.appearance.default_column_width
    }

    /// The width of the column at `col`: its own, else the default width of the sheet, else
    /// [`Size::STANDARD_COLUMN`](crate::Size::STANDARD_COLUMN).
    #[must_use]
    pub fn column_width_at(&self, col: u32) -> crate::Size {
        self.column_attrs_at(col)
            .and_then(|attrs| attrs.size)
            .or(self.default_column_width())
            .unwrap_or(crate::Size::STANDARD_COLUMN)
    }

    /// The style that the cell at `pos` takes: its own, else that of its row, else that of its
    /// column.
    #[must_use]
    pub fn style_at(&self, pos: CellPos) -> Option<u32> {
        let appearance = &self.sheet.appearance;
        appearance
            .cell_style(pos)
            .or_else(|| appearance.line_style(pos))
    }

    /// The first and last cell of the smallest rectangle that holds every cell that has a value
    /// or a style, or `None` when there is none.
    #[must_use]
    pub fn extent(&self) -> Option<(CellPos, CellPos)> {
        let mut extent = self.sheet.appearance.styled_extent();
        for (col, column) in &self.sheet.columns {
            let (Some(first), Some(last)) = (column.rows.first(), column.rows.last()) else {
                continue;
            };
            let (first, last) = (*first, *last);
            extent = Some(match extent {
                None => (first, last, *col, *col),
                Some((a, b, c, d)) => (a.min(first), b.max(last), c.min(*col), d.max(*col)),
            });
        }
        extent.map(|(first_row, last_row, first_col, last_col)| {
            (
                CellPos {
                    row: first_row,
                    col: first_col,
                },
                CellPos {
                    row: last_row,
                    col: last_col,
                },
            )
        })
    }

    /// The first and last cell of the smallest rectangle that holds every cell with a value or a
    /// formula, the used area of the office, or `None` when there is none. A cell with only a
    /// style is left out, which [`SheetView::extent`] counts. It costs a pass over the cells.
    #[must_use]
    pub fn used_area(&self) -> Option<(CellPos, CellPos)> {
        self.cells_by_column()
            .filter(|(_, cell)| cell.formula.is_some() || !matches!(cell.value, ValueRef::Empty))
            .fold(None, |area, (pos, _)| {
                Some(match area {
                    None => (pos, pos),
                    Some((first, last)) => (
                        CellPos {
                            row: first.row.min(pos.row),
                            col: first.col.min(pos.col),
                        },
                        CellPos {
                            row: last.row.max(pos.row),
                            col: last.col.max(pos.col),
                        },
                    ),
                })
            })
    }

    /// The formatted text of the cell at `pos` and the text it has without formatting, when the
    /// cell holds formatted text.
    #[must_use]
    pub fn rich_text(&self, pos: CellPos) -> Option<(&'a str, &'a str)> {
        let appearance = &self.sheet.appearance;
        let (plain, formatted) = appearance.rich_texts.get(*appearance.rich.get(&pos)?)?;
        Some((plain.as_str(), formatted.as_str()))
    }

    /// The cells that have a style in the package, row by row, whether they hold a value or not.
    #[must_use]
    pub fn styled_cells(&self) -> StyledCells {
        self.sheet.appearance.styled_cells()
    }

    /// The runs of styled cells inside the rectangle from `first` to `last`, cut to it, column by
    /// column.
    #[must_use]
    pub fn styles_in(&self, first: CellPos, last: CellPos) -> Vec<StyleRun> {
        self.sheet.appearance.styles_in(first, last)
    }

    /// How many columns, from the first, reach the last one with a cell, a cell style, a note, a
    /// merged area, a validation, a conditional format or a column style of its own, which are
    /// those that the office holds of a row.
    #[must_use]
    pub fn held_columns(&self) -> u32 {
        self.sheet.held_columns()
    }

    /// The runs of the styles that the cells inside the rectangle from `first` to `last` show,
    /// their own or that of their row or column, column by column.
    #[must_use]
    pub fn shown_styles_in(&self, first: CellPos, last: CellPos) -> Vec<StyleRun> {
        self.sheet.appearance.shown_styles_in(first, last, true)
    }

    /// The cells inside the rectangle that hold formatted text, with the text without formatting
    /// and the formatted one, column by column.
    #[must_use]
    pub fn rich_in(&self, first: CellPos, last: CellPos) -> Vec<(CellPos, &'a str, &'a str)> {
        self.sheet.appearance.rich_in(first, last)
    }

    /// Whether some cell of the sheet belongs to a shared formula group.
    #[must_use]
    pub fn has_shared_groups(&self) -> bool {
        self.sheet.has_shared
    }

    /// The areas that array formulas filled, as their first and last cells, in the order they
    /// were filled. A cell inside an area holds the formula of the array only while it still
    /// holds the text it was filled with.
    #[must_use]
    pub fn array_areas(&self) -> &'a [(CellPos, CellPos)] {
        &self.sheet.arrays
    }

    /// The automatic filter the file had, which the operations do not change.
    #[must_use]
    pub fn autofilter(&self) -> Option<&'a crate::AutoFilter> {
        self.sheet.autofilter.as_ref()
    }

    /// The print ranges and the repeated rows and columns of a sheet read from ODS.
    #[must_use]
    pub fn print_setup(&self) -> Option<&'a crate::PrintSetup> {
        self.sheet.print_setup.as_ref()
    }

    /// The data validations the file had. Deleting and inserting lines moves their areas.
    #[must_use]
    pub fn validations(&self) -> &'a [crate::Validation] {
        &self.sheet.validations
    }

    /// The conditional formats the file had, in its order. Deleting and inserting lines moves their
    /// areas.
    #[must_use]
    pub fn conditional_formats(&self) -> &'a [crate::ConditionalFormat] {
        &self.sheet.conditional_formats
    }

    /// The tables of the sheet, in the order they were read.
    #[must_use]
    pub fn named_tables(&self) -> &'a [crate::Table] {
        &self.sheet.named_tables
    }

    /// The merged areas the file had, as their first and last cells, in the order they were
    /// read; none is a single cell and no two overlap. Deleting and inserting lines moves them.
    #[must_use]
    pub fn merged_areas(&self) -> &'a [(CellPos, CellPos)] {
        &self.sheet.merged_areas
    }

    /// Whether the file protects the sheet, so that its locked cells cannot be changed (see
    /// [`Workbook::protection_of`](crate::Workbook::protection_of)).
    #[must_use]
    pub fn is_protected(&self) -> bool {
        self.sheet.protected
    }

    /// The first cells of the array formulas that the file marks as dynamic.
    #[must_use]
    pub fn dynamic_arrays(&self) -> &'a [CellPos] {
        &self.sheet.dynamic_arrays
    }

    /// The first cells of the dynamic arrays whose spill grew in a calculation that was not made after an edit (the one
    /// that opens a document, or a calculation of everything). The office recalculates such an array in its first cell
    /// only when a cell that it reads is edited, and gives its other cells the new result with the next calculation of
    /// everything, which keeps it frozen: it does not read the cells it spilled over again as another array does.
    #[must_use]
    pub fn frozen_spills(&self) -> &'a [CellPos] {
        &self.sheet.frozen_spills
    }

    /// The first cells of the array formulas that the file says are dynamic but that are calculated as legacy arrays,
    /// which one cell holds the result of (`cm` of an XLSX that does not cache `#VALUE!`: the office reads only the
    /// first item of the result, so they do not spill).
    #[must_use]
    pub fn declared_dynamic_arrays(&self) -> &'a [CellPos] {
        &self.sheet.declared_dynamic
    }

    /// The cells inside the array areas, other than the first cell of each, that still hold the
    /// formula text that filled them: the formula of the array covers them.
    #[must_use]
    pub fn array_members(&self) -> std::collections::HashSet<CellPos> {
        self.array_owners().into_keys().collect()
    }

    /// The cells of [`SheetView::array_members`], each with the first cell of the array that covers
    /// it. A cell that two areas hold, as the spills of two dynamic arrays that cross do, belongs to
    /// the array whose text it holds, and to the later of two that hold the same text.
    #[must_use]
    pub fn array_owners(&self) -> std::collections::HashMap<CellPos, CellPos> {
        let mut owners = std::collections::HashMap::new();
        for (first, last) in self.array_areas() {
            let Some(FormulaRef::Text(text)) = self.get(*first).and_then(|cell| cell.formula)
            else {
                continue;
            };
            for col in first.col..=last.col {
                for row in first.row..=last.row {
                    let pos = CellPos { row, col };
                    let same = self
                        .get(pos)
                        .is_some_and(|cell| cell.formula == Some(FormulaRef::Text(text)));
                    if pos != *first && same {
                        owners.insert(pos, *first);
                    }
                }
            }
        }
        owners
    }

    /// The non-empty cells in the rectangle from `first` to `last`, column by column, each column
    /// from the top. It looks only at the columns of the rectangle and, in each, at the rows that
    /// are in it.
    pub fn cells_in(
        &self,
        first: CellPos,
        last: CellPos,
    ) -> impl Iterator<Item = (CellPos, CellView<'a>)> + use<'a> {
        let tables = self.tables;
        let columns = &self.sheet.columns;
        let start = columns.partition_point(|(number, _)| *number < first.col);
        let end = columns.partition_point(|(number, _)| *number <= last.col);
        columns[start..end].iter().flat_map(move |(col, column)| {
            let from = column.rows.partition_point(|row| *row < first.row);
            let to = column.rows.partition_point(|row| *row <= last.row);
            (from..to).map(move |index| {
                let pos = CellPos {
                    row: column.rows[index],
                    col: *col,
                };
                (pos, view_at(tables, column, index))
            })
        })
    }

    /// The non-empty cells column by column, each column from the top.
    pub fn cells_by_column(&self) -> impl Iterator<Item = (CellPos, CellView<'a>)> + use<'a> {
        let tables = self.tables;
        self.sheet.columns.iter().flat_map(move |(col, column)| {
            (0..column.rows.len()).map(move |index| {
                let pos = CellPos {
                    row: column.rows[index],
                    col: *col,
                };
                (pos, view_at(tables, column, index))
            })
        })
    }

    /// The non-empty cells row by row. It merges the columns, so it costs more than
    /// [`SheetView::cells_by_column`].
    #[must_use]
    pub fn cells(&self) -> RowMajor<'a> {
        let columns = self.sheet.columns.as_slice();
        let heap = columns
            .iter()
            .enumerate()
            .filter_map(|(index, (_, column))| Some(Reverse((*column.rows.first()?, index))))
            .collect();
        RowMajor {
            tables: self.tables,
            columns,
            cursors: vec![0; columns.len()],
            heap,
        }
    }
}

/// The cells of a sheet in row-major order.
#[derive(Debug)]
pub struct RowMajor<'a> {
    tables: &'a Tables,
    columns: &'a [(u32, Column)],
    cursors: Vec<usize>,
    heap: BinaryHeap<Reverse<(u32, usize)>>,
}

impl<'a> Iterator for RowMajor<'a> {
    type Item = (CellPos, CellView<'a>);

    fn next(&mut self) -> Option<Self::Item> {
        let Reverse((row, index)) = self.heap.pop()?;
        let (col, column) = &self.columns[index];
        let cursor = &mut self.cursors[index];
        let view = view_at(self.tables, column, *cursor);
        *cursor += 1;
        if let Some(next_row) = column.rows.get(*cursor) {
            self.heap.push(Reverse((*next_row, index)));
        }
        Some((CellPos { row, col: *col }, view))
    }
}

#[cfg(all(test, target_pointer_width = "64"))]
mod tests {
    use super::*;

    fn limit() -> usize {
        usize::try_from(u32::MAX).expect("64-bit")
    }

    #[test]
    fn a_string_capacity_up_to_32_bits_is_accepted() {
        assert_eq!(string_id(limit()), Ok(u32::MAX));
    }

    #[test]
    fn a_string_capacity_beyond_32_bits_is_reported_as_a_limit_error() {
        assert_eq!(string_id(limit() + 1), Err(LimitError::Strings));
    }

    #[test]
    fn a_formula_text_capacity_up_to_32_bits_is_accepted() {
        assert_eq!(formula_end(limit() - 1, 1), Ok(u32::MAX));
    }

    #[test]
    fn a_formula_text_capacity_beyond_32_bits_is_reported_as_a_limit_error() {
        assert_eq!(formula_end(limit(), 1), Err(LimitError::FormulaText));
    }

    #[test]
    fn a_formula_text_end_that_overflows_is_reported_as_a_limit_error() {
        assert_eq!(formula_end(usize::MAX, 1), Err(LimitError::FormulaText));
    }

    #[test]
    fn a_formula_capacity_up_to_32_bits_is_accepted() {
        assert_eq!(formula_slot(limit() - 1), Ok(u32::MAX));
    }

    #[test]
    fn a_formula_capacity_beyond_32_bits_is_reported_as_a_limit_error() {
        assert_eq!(formula_slot(limit()), Err(LimitError::Formulas));
    }
}
