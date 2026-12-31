//! The formulas of a workbook, the cells they read, and the calculation of those that are due.

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::rc::Rc;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, OnceLock};

mod frozen;
mod table;

use sheetrs_core::{CellPos, FormulaRef, SheetView, Value, ValueRef, Workbook};
use sheetrs_formula::ast::Expr;
use sheetrs_formula::{
    Choices, Context, Defined, Reach, Reads, Resolved, Resolver, ResultFormats, Site, TablePlace,
    compile, is_read_in_cells, parse_as_loaded, parse_name_as_loaded, print, reads, shape_of,
    shift,
};

use crate::spills::{SpillIndex, areas_by_first};
use crate::{Error, Options, circular, dialect};

/// What a recalculation did.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Report {
    /// The formulas of the workbook; an array formula counts once.
    pub formulas: usize,
    /// The formulas that were flagged stale.
    pub stale: usize,
    /// The formulas that were calculated again: the stale ones, the volatile ones and those that read them.
    pub calculated: usize,
    /// The formulas that read themselves, directly or through others.
    pub circular: usize,
    /// The formulas whose text is not read, which keep their value.
    pub unread: usize,
    /// The sheet and the cell of each formula that reads itself.
    pub circular_at: Vec<(usize, CellPos)>,
    /// The first loops that were found, each as the formulas that read the next in turn.
    pub loops: Vec<Vec<(usize, CellPos)>>,
    /// What the calculation did that the caller needs to know about, each once.
    pub warnings: Vec<String>,
}

/// What the results of some formulas depend on.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Cone {
    /// The rectangles of cells that the formulas read, directly or through other formulas.
    pub areas: Vec<Resolved>,
    /// The rectangles that the formulas name where only the place of a reference is looked at (`ROW`,
    /// `COLUMN`, `ROWS`, `COLUMNS`) or whether and what formula its cells hold (`ISFORMULA`, `FORMULA`).
    /// They are not in `areas`: the values of their cells are not read, and the formulas that those
    /// cells hold are not followed. A cell of a place has to exist, with the formula it holds, for the
    /// result to be the same. The pruning of the compilation is the consumer of this field; a
    /// test (`places.rs`) is the only reader of it until then.
    pub places: Vec<Resolved>,
    /// Whether a formula depends on more than the values of those rectangles: it is volatile, or
    /// it calls a function that looks at where cells are or at the sheets of the workbook.
    pub opaque: bool,
    /// Whether a formula depends on which rows are hidden or filtered.
    pub reads_hidden: bool,
    /// The cells that `INDIRECT` and `OFFSET` may read besides those of the rectangles.
    pub reach: Reach,
}

/// Whether a formula text calls, or may call, a function whose result depends on the place of
/// cells or on the structure of the workbook and not only on the values of the cells it reads. It
/// matches on part of a name, so a text that only mentions one of them also counts.
fn by_position(text: &str) -> bool {
    const TOKENS: [&str; 15] = [
        "ROW",
        "COLUMN",
        "SHEET",
        "CELL",
        "ADDRESS",
        "INDIRECT",
        "OFFSET",
        "FORMULA",
        "INFO",
        "AREAS",
        "NOW",
        "TODAY",
        "RAND",
        "HYPERLINK",
        "GETPIVOT",
    ];
    let upper = text.to_uppercase();
    TOKENS.iter().any(|token| upper.contains(token))
}

/// The names of `workbook` that are read, with their structured references expanded.
fn defined_names(workbook: &Workbook, reader: &Reader<'_>) -> Vec<Defined> {
    workbook
        .names()
        .iter()
        .filter_map(|name| {
            let expression =
                parse_name_as_loaded(&name.expression, reader.dialect, reader.context).ok()?;
            Some(Defined {
                name: name.name.clone(),
                scope: name.scope,
                base: name.base,
                expression: sheetrs_formula::expand_tables(
                    workbook,
                    expression,
                    name.base,
                    TablePlace::Base,
                )?,
            })
        })
        .collect()
}

/// A formula, which is in one cell or in the cells of an array. The numbers are 32 bits, as the
/// cells and formulas of a workbook are, which keeps the graph of a large workbook small.
struct Entry {
    sheet: u32,
    pos: CellPos,
    /// Where its precedents are among the places of `Graph::area_ids`.
    precedents: (u32, u32),
    stale: bool,
    /// Whether it is stale in a way that makes the formulas that read it due too, as when
    /// `LibreOffice` flags a formula and tells those that listen to it: an operation flagged it,
    /// or the load calculates again the readers of its array or shared formula. A formula that is
    /// stale only because of what its file held when it was loaded is not.
    flagged: bool,
    /// Whether it calls a function that is calculated again on every load, which makes the
    /// formulas that read it due even when its result is the one it cached.
    volatile: bool,
    /// What its cell holds: a graph that is kept between operations loses the formulas that an
    /// operation replaced by values.
    holds: Holds,
}

/// What the cell of a formula of the graph holds now.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Holds {
    Formula,
    Value,
}

impl Entry {
    /// Whether its cell still holds the formula.
    fn live(&self) -> bool {
        self.holds == Holds::Formula
    }

    fn sheet(&self) -> usize {
        usize::try_from(self.sheet).unwrap_or(usize::MAX)
    }

    /// Where its precedents are among the places of `Graph::area_ids`.
    fn precedents(&self) -> std::ops::Range<usize> {
        let (start, end) = self.precedents;
        usize::try_from(start).unwrap_or(usize::MAX)..usize::try_from(end).unwrap_or(usize::MAX)
    }
}

/// A hasher for keys made of a few integers, which the rectangles of the graph are: the default
/// hasher is made to resist a key chosen by an attacker and is several times slower on them.
#[derive(Default)]
struct IntegerHasher(u64);

impl std::hash::Hasher for IntegerHasher {
    fn finish(&self) -> u64 {
        self.0
    }

    fn write(&mut self, bytes: &[u8]) {
        for byte in bytes {
            self.write_u64(u64::from(*byte));
        }
    }

    fn write_u32(&mut self, number: u32) {
        self.write_u64(u64::from(number));
    }

    fn write_usize(&mut self, number: usize) {
        self.write_u64(number as u64);
    }

    fn write_u64(&mut self, number: u64) {
        self.0 = (self.0.rotate_left(5) ^ number).wrapping_mul(0x517c_c1b7_2722_0a95);
    }
}

/// The places in `Graph::areas` of the rectangles that were found, by rectangle.
type Interner = HashMap<Resolved, u32, std::hash::BuildHasherDefault<IntegerHasher>>;

/// The place in `areas` of `area`, which is added when no formula read it before; `None` when the
/// places no longer fit 32 bits.
fn intern(areas: &mut Vec<Resolved>, interner: &mut Interner, area: Resolved) -> Option<u32> {
    if let Some(place) = interner.get(&area) {
        return Some(*place);
    }
    let place = u32::try_from(areas.len()).ok()?;
    areas.push(area);
    interner.insert(area, place);
    Some(place)
}

/// A sheet and the first and the last of some of its rows.
pub(crate) type RowSpan = (usize, u32, u32);

/// A sheet and the rows and columns of a rectangle in it, each from its first to its last.
pub(crate) type Rect = (usize, (u32, u32), (u32, u32));

/// The key of a cell and the place of the formula that holds it.
// Packed so that it takes the sizes of its two fields, with no padding to the alignment of the key.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
#[repr(C, packed)]
struct CellHolder {
    key: u64,
    id: u32,
}

impl CellHolder {
    fn new(key: u64, id: u32) -> Self {
        Self { key, id }
    }

    fn key(self) -> u64 {
        self.key
    }

    fn id(self) -> u32 {
        self.id
    }
}

/// The first and last cell of the array that each array formula fills, by the place of the formula,
/// in ascending order of the places: [`Graph::extent`] searches it by bisection.
type ArrayExtents = Vec<(u32, (CellPos, CellPos))>;

pub(crate) struct Graph {
    entries: Vec<Entry>,
    /// The extent of each array formula.
    array_extents: ArrayExtents,
    /// The rectangles that formulas read, each once.
    areas: Vec<Resolved>,
    /// The rectangles that each formula reads, in the order of its text, as places in `areas`.
    area_ids: Vec<u32>,
    /// The cells that hold a formula, as their keys and the formula they hold, in order.
    index: Vec<CellHolder>,
    unread: usize,
    /// The formulas whose text is not read, which have no precedents on the graph.
    unreadable: Vec<usize>,
    /// The formulas whose result depends on which rows are hidden by hand: they call `SUBTOTAL` or
    /// `AGGREGATE` in a way that leaves them out.
    hidden_rows: Vec<usize>,
    /// The formulas whose result depends on which rows a filter hides.
    filtered_rows: Vec<usize>,
    /// The rectangles that formulas name where only their place is looked at, by formula.
    places: Vec<(usize, Resolved)>,
    /// The formulas that are due whatever the cells that change, when the graph was read from a
    /// calculated workbook and kept: the volatile ones and what reads them, and the loops.
    base: Option<Vec<u32>>,
    /// Where the rectangles that formulas read are, found when the first cell changes.
    reverse: OnceLock<Reverse>,
}

/// A rectangle wider than this many columns is kept apart from those that are searched by column.
const NARROW: u32 = 64;

/// Where the rectangles that formulas read are, to find the formulas that read a cell. A rectangle
/// that is not wide is one row of `spans` for each of its columns, in the order of column and first
/// row, with the owner of the formula and, in `reach`, the greatest last row up to that row among
/// the rows of the same column, which ends a search early.
struct Reverse {
    spans: Vec<(u64, u32, u32, u32)>,
    reach: Vec<u32>,
    wide: Vec<(Resolved, u32)>,
}

impl Reverse {
    fn of(graph: &Graph) -> Self {
        let mut spans: Vec<(u64, u32, u32, u32)> = Vec::new();
        let mut wide = Vec::new();
        for (id, entry) in graph.entries.iter().enumerate() {
            if !entry.live() {
                continue;
            }
            let owner = u32::try_from(id).unwrap_or(u32::MAX);
            for area in graph.precedent_areas(entry) {
                if area.columns.1 - area.columns.0 >= NARROW {
                    wide.push((*area, owner));
                    continue;
                }
                for sheet in area.sheets.0..=area.sheets.1 {
                    for col in area.columns.0..=area.columns.1 {
                        spans.push((key(sheet, col, 0), area.rows.0, area.rows.1, owner));
                    }
                }
            }
        }
        // A reference that only gives its place (`ROW(A5)`, `ISFORMULA(A5)`) is read as any other
        // when a cell changes: the office tells those formulas too, and what `ISFORMULA` gives
        // depends on whether the cell holds a formula, which a change of the cell can alter.
        for (id, area) in &graph.places {
            if !graph.entries[*id].live() {
                continue;
            }
            let owner = u32::try_from(*id).unwrap_or(u32::MAX);
            if area.columns.1 - area.columns.0 >= NARROW {
                wide.push((*area, owner));
                continue;
            }
            for sheet in area.sheets.0..=area.sheets.1 {
                for col in area.columns.0..=area.columns.1 {
                    spans.push((key(sheet, col, 0), area.rows.0, area.rows.1, owner));
                }
            }
        }
        spans.sort_unstable();
        let mut reach = Vec::with_capacity(spans.len());
        let mut greatest = 0;
        let mut column = u64::MAX;
        for span in &spans {
            if span.0 != column {
                column = span.0;
                greatest = 0;
            }
            greatest = greatest.max(span.2);
            reach.push(greatest);
        }
        Self { spans, reach, wide }
    }

    /// The owners of the rectangles that overlap the one given.
    fn owners(
        &self,
        sheet: usize,
        rows: (u32, u32),
        columns: (u32, u32),
        found: &mut impl FnMut(u32),
    ) {
        for col in columns.0..=columns.1 {
            let column = key(sheet, col, 0);
            let start = self.spans.partition_point(|span| span.0 < column);
            let end = start
                + self.spans[start..].partition_point(|span| span.0 == column && span.1 <= rows.1);
            for at in (start..end).rev() {
                if self.reach[at] < rows.0 {
                    break;
                }
                if self.spans[at].2 >= rows.0 {
                    found(self.spans[at].3);
                }
            }
        }
        for (area, owner) in &self.wide {
            if (area.sheets.0..=area.sheets.1).contains(&sheet)
                && area.rows.0 <= rows.1
                && rows.0 <= area.rows.1
                && area.columns.0 <= columns.1
                && columns.0 <= area.columns.1
            {
                found(*owner);
            }
        }
    }
}

/// The formulas of `workbook` that read a cell of the rectangle of `rows` and `columns` of the
/// sheet at `target`, found one formula at a time without keeping the dependencies.
#[cfg(test)]
pub(crate) fn direct_readers(
    workbook: &Workbook,
    target: usize,
    rows: (u32, u32),
    columns: (u32, u32),
) -> Vec<(usize, CellPos)> {
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let owned: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let mut reader = Reader::new(
        workbook,
        Context {
            names: &owned,
            sheets: Some(&sheets),
        },
    );
    let defined: Vec<Defined> = workbook
        .names()
        .iter()
        .filter_map(|name| {
            Some(Defined {
                name: name.name.clone(),
                scope: name.scope,
                base: name.base,
                expression: parse_name_as_loaded(&name.expression, reader.dialect, reader.context)
                    .ok()?,
            })
        })
        .collect();
    let mut found = Vec::new();
    for (sheet, view) in workbook.sheets().enumerate() {
        let members = view.array_members();
        for (pos, cell) in view.cells_by_column() {
            let Some(formula) = cell.formula else {
                continue;
            };
            if members.contains(&pos) {
                continue;
            }
            let Some(expression) = reader.read(&view, sheet, pos, formula) else {
                continue;
            };
            let overlaps = |area: &Resolved| {
                (area.sheets.0..=area.sheets.1).contains(&target)
                    && area.rows.0 <= rows.1
                    && rows.0 <= area.rows.1
                    && area.columns.0 <= columns.1
                    && columns.0 <= area.columns.1
            };
            // `LibreOffice` also tells the formulas that only use the place of a reference
            // (`ROW(A1)`, `ROWS(A1:B2)`), whose cells they do not read.
            let found_reads = reads(&expression, &sheets, sheet, pos, &defined);
            let touches = found_reads
                .areas
                .iter()
                .chain(&found_reads.places)
                .any(overlaps);
            if touches {
                found.push((sheet, pos));
            }
        }
    }
    found
}

/// The place of a cell as a number that orders by sheet, column and row.
fn key(sheet: usize, col: u32, row: u32) -> u64 {
    (u64::try_from(sheet).unwrap_or(u64::MAX) << 40) | (u64::from(col) << 20) | u64::from(row)
}

/// The part of the key of a cell that is its row.
const ROW_MASK: u64 = (1 << 20) - 1;
/// The same, as the row it names.
const ROW_MASK_U32: u32 = (1 << 20) - 1;
/// How many columns more than one a rectangle has before its formulas are looked for in one
/// stretch of the index and not column by column.
const WIDE_COLUMNS: u32 = 32;

/// Where a walk over the formulas that a formula reads is: the rectangle, the sheet and column
/// of the stretch of the index that comes next, and the stretch being walked.
struct Cursor {
    area: usize,
    end_area: usize,
    sheet: usize,
    col: u32,
    loaded: bool,
    at: usize,
    end: usize,
    /// The rows that the formulas of a stretch over several columns have to be in.
    rows: Option<(u32, u32)>,
    /// The one rectangle of `areas` to walk, for a walk over what a rectangle holds and not over
    /// what a formula reads.
    pool: Option<usize>,
}

/// How many formulas are read at a time, so that what two threads found waits in memory only for
/// this many.
const CHUNK_FORMULAS: usize = 20_000;

/// What the formulas of `chunk`, each as its cell, its formula and whether it is stale, read, in the
/// order of the chunk, `None` for one whose text is not read. With a `helper` the formulas of
/// odd places are read by a second thread.
fn read_chunk(
    chunk: &[(CellPos, FormulaRef<'_>, bool, bool)],
    (view, sheet): (&SheetView<'_>, usize),
    (sheets, defined): (&[&str], &[Defined]),
    (main, helper): (&mut Reader<'_>, Option<&mut Reader<'_>>),
) -> Vec<Option<Reads>> {
    let read_all = |reader: &mut Reader<'_>, first: usize, step: usize| -> Vec<Option<Reads>> {
        chunk
            .iter()
            .skip(first)
            .step_by(step)
            .map(|(pos, formula, _, _)| {
                let expression = reader.read(view, sheet, *pos, *formula)?;
                let mut found = reads(&expression, sheets, sheet, *pos, defined);
                let labels =
                    sheetrs_formula::find_label_reads(reader.workbook, sheet, *pos, &expression);
                found.areas.extend(labels.areas);
                found.places.extend(labels.places);
                Some(found)
            })
            .collect()
    };
    let Some(helper) = helper else {
        return read_all(main, 0, 1);
    };
    let (even, odd) = std::thread::scope(|scope| {
        let handle = scope.spawn(|| read_all(helper, 1, 2));
        let even = read_all(main, 0, 2);
        match handle.join() {
            Ok(odd) => (even, odd),
            Err(panic) => std::panic::resume_unwind(panic),
        }
    });
    let (mut even, mut odd) = (even.into_iter(), odd.into_iter());
    (0..chunk.len())
        .map(|place| {
            if place % 2 == 0 {
                even.next()
            } else {
                odd.next()
            }
            .flatten()
        })
        .collect()
}

/// The most shapes of formulas whose expression a reader keeps.
const SHAPES_KEPT: usize = 4096;

/// The formulas after which a reader looks at how many took the expression of another. Cells are
/// read by column, so a formula copied along a row comes back a column later: the sample is longer
/// than the shapes that are kept.
const SHAPES_SAMPLED: u32 = 8192;

/// The formulas that a reader parses without looking for their shape when under half of the last
/// [`SHAPES_SAMPLED`] shared one: a shape that is not shared costs more than the parse it spares.
const SHAPES_SKIPPED: u32 = 65_536;

/// The most shared groups whose unshifted expression a [`Reader`] keeps. A reader that kept every
/// group of a sheet would hold their expressions until it is dropped, and the heap keeps that memory
/// resident; past this count the cache is emptied and a group read again is parsed from its anchor.
const GROUPS_KEPT: usize = 1024;

/// Reads the text of the formulas of a workbook.
struct Reader<'a> {
    workbook: &'a Workbook,
    dialect: sheetrs_formula::Dialect,
    /// The names and the sheets of the workbook.
    context: Context<'a>,
    /// The formulas that the cells of a shared group take, before they are shifted, by group.
    groups: HashMap<(usize, u32), Option<Expr>>,
    /// The expression of the first formula read of each [shape](shape_of), with its cell.
    shapes: HashMap<String, (CellPos, Option<Expr>)>,
    /// The formulas with a shape that were read since the last sample, and those among them whose
    /// expression was kept.
    sampled: (u32, u32),
    /// The formulas still to parse without looking for their shape.
    unshaped: u32,
    /// The defined names that are read in cells.
    cell_names: Vec<&'a str>,
}

impl<'a> Reader<'a> {
    fn new(workbook: &'a Workbook, context: Context<'a>) -> Self {
        Self {
            workbook,
            dialect: dialect(workbook),
            context,
            groups: HashMap::new(),
            shapes: HashMap::new(),
            sampled: (0, 0),
            unshaped: 0,
            cell_names: context
                .names
                .iter()
                .copied()
                .filter(|name| is_read_in_cells(name))
                .collect(),
        }
    }

    /// `text`, the expression of a formula of `workbook` that does not parse, as `LibreOffice` reads it: in
    /// XLSX each operand that names an external workbook by a number that no external link of `workbook` has
    /// (`[1]Ext!A1`) is `#NAME?`, a name that is not found. `None` when no operand is such.
    fn replace_unlinked(
        workbook: &Workbook,
        dialect: sheetrs_formula::Dialect,
        text: &str,
    ) -> Option<String> {
        (dialect == sheetrs_formula::Dialect::Ooxml)
            .then(|| {
                sheetrs_formula::replace_external_operands(text, &|number| {
                    workbook.external_link_numbered(number).is_none()
                })
            })
            .flatten()
    }

    /// Parses `text` as `LibreOffice` reads a formula of `workbook` when it loads the file (see
    /// [`sheetrs_formula::parse_as_loaded`] and [`Reader::replace_unlinked`]).
    fn parse_loaded(
        workbook: &Workbook,
        dialect: sheetrs_formula::Dialect,
        context: Context<'_>,
        text: &str,
    ) -> Option<Expr> {
        parse_as_loaded(text, dialect, context).ok().or_else(|| {
            parse_as_loaded(
                &Self::replace_unlinked(workbook, dialect, text)?,
                dialect,
                context,
            )
            .ok()
        })
    }

    /// [`Reader::parse_loaded`] for the formula of the cell at `pos`, which shifts the expression of
    /// a formula of the same shape that was parsed before. Only XLSX texts have a shape.
    fn parse_once(&mut self, body: &str, pos: CellPos) -> Option<Expr> {
        let (workbook, dialect, context) = (self.workbook, self.dialect, self.context);
        if self.unshaped > 0 {
            self.unshaped -= 1;
            return Self::parse_loaded(workbook, dialect, context, body);
        }
        let shape = (dialect == sheetrs_formula::Dialect::Ooxml)
            .then(|| shape_of(body, pos, &self.cell_names))
            .flatten();
        let Some(shape) = shape else {
            return Self::parse_loaded(workbook, dialect, context, body);
        };
        let (read, shared) = &mut self.sampled;
        *read += 1;
        *shared += u32::from(self.shapes.contains_key(&shape));
        if *read == SHAPES_SAMPLED {
            if *shared < SHAPES_SAMPLED / 2 {
                self.unshaped = SHAPES_SKIPPED;
                self.shapes = HashMap::new();
            }
            self.sampled = (0, 0);
        }
        if let Some((first, expression)) = self.shapes.get(&shape) {
            return expression.as_ref().map(|expression| {
                shift(
                    expression,
                    i64::from(pos.row) - i64::from(first.row),
                    i64::from(pos.col) - i64::from(first.col),
                )
            });
        }
        let parsed = Self::parse_loaded(workbook, dialect, context, body);
        if self.shapes.len() >= SHAPES_KEPT {
            self.shapes.clear();
        }
        self.shapes.insert(shape, (pos, parsed.clone()));
        parsed
    }

    /// The expression of the text of a formula, without the `of:=` prefix that ODS gives it.
    fn body_in(dialect: sheetrs_formula::Dialect, text: &str) -> Option<&str> {
        match dialect {
            sheetrs_formula::Dialect::Ooxml => Some(text),
            sheetrs_formula::Dialect::OpenFormula => text.strip_prefix("of:="),
        }
    }

    fn body<'t>(&self, text: &'t str) -> Option<&'t str> {
        Self::body_in(self.dialect, text)
    }

    /// The error that the text of a formula that is not read calculates to, when it has one, with
    /// its operands read as [`Reader::replace_unlinked`] reads them.
    fn unreadable_error(
        &self,
        view: &SheetView<'_>,
        formula: FormulaRef<'_>,
    ) -> Option<&'static str> {
        let text = match formula {
            FormulaRef::Text(text) => text,
            FormulaRef::Shared { index } => {
                let FormulaRef::Text(text) = view.get(view.shared_anchor(index)?)?.formula? else {
                    return None;
                };
                text
            }
        };
        let body = self.body(text)?;
        match Self::replace_unlinked(self.workbook, self.dialect, body) {
            Some(read) => sheetrs_formula::unreadable_error(&read, self.dialect),
            None => sheetrs_formula::unreadable_error(body, self.dialect),
        }
    }

    fn read(
        &mut self,
        view: &SheetView<'_>,
        sheet: usize,
        pos: CellPos,
        formula: FormulaRef<'_>,
    ) -> Option<Expr> {
        let (workbook, dialect, context) = (self.workbook, self.dialect, self.context);
        let read = match formula {
            FormulaRef::Text(text) => {
                let body = self.body(text)?;
                self.parse_once(body, pos)
            }
            FormulaRef::Shared { index } => {
                let anchor = view.shared_anchor(index)?;
                if self.groups.len() >= GROUPS_KEPT && !self.groups.contains_key(&(sheet, index)) {
                    self.groups.clear();
                }
                let base = self.groups.entry((sheet, index)).or_insert_with(|| {
                    let FormulaRef::Text(text) = view.get(anchor)?.formula? else {
                        return None;
                    };
                    Self::parse_loaded(workbook, dialect, context, Self::body_in(dialect, text)?)
                });
                Some(shift(
                    base.as_ref()?,
                    i64::from(pos.row) - i64::from(anchor.row),
                    i64::from(pos.col) - i64::from(anchor.col),
                ))
            }
        };
        sheetrs_formula::expand_tables(workbook, read?, pos, TablePlace::Cell)
    }
}

impl Graph {
    pub(crate) fn of(workbook: &Workbook) -> Self {
        Self::build(workbook, None)
    }

    /// The graph of `workbook`, whose formulas are read by `threads` threads, or by as many as each sheet
    /// calls for when that is `None`.
    fn build(workbook: &Workbook, threads: Option<usize>) -> Self {
        let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
        let owned: Vec<&str> = workbook
            .names()
            .iter()
            .map(|name| name.name.as_str())
            .collect();
        let mut reader = Reader::new(
            workbook,
            Context {
                names: &owned,
                sheets: Some(&sheets),
            },
        );
        let defined = defined_names(workbook, &reader);
        let mut graph = Self {
            entries: Vec::new(),
            array_extents: Vec::new(),
            areas: Vec::new(),
            area_ids: Vec::new(),
            index: Vec::new(),
            unread: 0,
            unreadable: Vec::new(),
            hidden_rows: Vec::new(),
            filtered_rows: Vec::new(),
            places: Vec::new(),
            base: None,
            reverse: OnceLock::new(),
        };
        let mut interner = Interner::default();
        for (sheet, view) in workbook.sheets().enumerate() {
            graph.add_sheet(
                &view,
                sheet,
                (&sheets, &defined),
                (&mut reader, &mut interner),
                threads,
            );
        }
        graph.index.sort_unstable();
        graph
    }

    /// The sheet and the cell of formula `id`.
    pub(crate) fn find_place(&self, id: usize) -> (usize, CellPos) {
        (self.entries[id].sheet(), self.entries[id].pos)
    }

    /// The first and last cell of the array that formula `id` fills, when it fills one.
    fn array_extent(&self, id: usize) -> Option<(CellPos, CellPos)> {
        let id = u32::try_from(id).ok()?;
        let at = self
            .array_extents
            .binary_search_by_key(&id, |(owner, _)| *owner)
            .ok()?;
        Some(self.array_extents[at].1)
    }

    /// The cells formula `id` fills: its own, or those of its array.
    fn cells_filled_by(&self, id: usize) -> Vec<CellPos> {
        match self.array_extent(id) {
            None => vec![self.entries[id].pos],
            Some((first, last)) => (first.row..=last.row)
                .flat_map(|row| (first.col..=last.col).map(move |col| CellPos { row, col }))
                .collect(),
        }
    }

    /// The dynamic arrays whose area a cell of `changed` could be in or block, which is the cells below and to the right
    /// of the first cell of the array.
    pub(crate) fn find_touched_arrays(&self, workbook: &Workbook, changed: &[Rect]) -> Vec<bool> {
        let mut touched = vec![false; self.entries.len()];
        for (sheet, view) in workbook.sheets().enumerate() {
            for pos in view.dynamic_arrays() {
                let Some(id) = self.find(sheet, *pos) else {
                    continue;
                };
                touched[id] = changed.iter().any(|(changed_sheet, rows, columns)| {
                    *changed_sheet == sheet && rows.1 >= pos.row && columns.1 >= pos.col
                });
            }
        }
        touched
    }

    /// Whether formula `id` reads a cell of any of `rectangles` that is not `own`.
    fn reads_any_but(&self, id: usize, rectangles: &[Rect], own: Rect) -> bool {
        self.precedent_areas(&self.entries[id]).any(|read| {
            rectangles.iter().any(|(sheet, rows, columns)| {
                (*sheet, *rows, *columns) != own
                    && (read.sheets.0..=read.sheets.1).contains(sheet)
                    && read.rows.0 <= rows.1
                    && rows.0 <= read.rows.1
                    && read.columns.0 <= columns.1
                    && columns.0 <= read.columns.1
            })
        })
    }

    /// The rectangles that `entry` reads, in the order of its text.
    fn precedent_areas<'a>(&'a self, entry: &Entry) -> impl Iterator<Item = &'a Resolved> + 'a {
        self.area_ids[entry.precedents()]
            .iter()
            .map(|place| &self.areas[usize::try_from(*place).unwrap_or(usize::MAX)])
    }

    fn add_sheet(
        &mut self,
        view: &SheetView<'_>,
        sheet: usize,
        (sheets, defined): (&[&str], &[Defined]),
        (reader, interner): (&mut Reader<'_>, &mut Interner),
        threads: Option<usize>,
    ) {
        let owners = view.array_owners();
        let mut anchors: HashMap<CellPos, usize> = HashMap::new();
        let areas = areas_by_first(view);
        let threads = threads.unwrap_or_else(|| sheetrs_core::threads_for(view.len()));
        let mut helper = (threads > 1).then(|| Reader::new(reader.workbook, reader.context));
        let mut pending = view.cells_by_column().filter_map(|(pos, cell)| {
            let formula = cell.formula?;
            (!owners.contains_key(&pos)).then_some((pos, formula, cell.stale, cell.from_load))
        });
        loop {
            let chunk: Vec<_> = pending.by_ref().take(CHUNK_FORMULAS).collect();
            if chunk.is_empty() {
                break;
            }
            let found = read_chunk(
                &chunk,
                (view, sheet),
                (sheets, defined),
                (reader, helper.as_mut()),
            );
            for ((pos, _, stale, from_load), found) in chunk.into_iter().zip(found) {
                let id = self.entries.len();
                let extent = areas.get(&pos).copied();
                let start = self.area_ids.len();
                let mut volatile = false;
                let mut hidden_rows = false;
                let mut filtered_rows = false;
                if let Some(found) = found {
                    volatile = found.volatile;
                    hidden_rows = found.hand_hidden;
                    filtered_rows = found.filtered;
                    for area in found.areas {
                        let place = intern(&mut self.areas, interner, area).unwrap_or(u32::MAX);
                        self.area_ids.push(place);
                    }
                    self.places
                        .extend(found.places.into_iter().map(|place| (id, place)));
                } else {
                    self.unread += 1;
                    self.unreadable.push(id);
                }
                if hidden_rows {
                    self.hidden_rows.push(id);
                }
                if filtered_rows {
                    self.filtered_rows.push(id);
                }
                self.entries.push(Entry {
                    sheet: u32::try_from(sheet).unwrap_or(u32::MAX),
                    pos,
                    precedents: (
                        u32::try_from(start).unwrap_or(u32::MAX),
                        u32::try_from(self.area_ids.len()).unwrap_or(u32::MAX),
                    ),
                    stale,
                    flagged: stale && !from_load,
                    volatile,
                    holds: Holds::Formula,
                });
                let id32 = u32::try_from(id).unwrap_or(u32::MAX);
                self.index
                    .push(CellHolder::new(key(sheet, pos.col, pos.row), id32));
                if let Some(extent) = extent {
                    self.array_extents.push((id32, extent));
                    anchors.insert(pos, id);
                }
            }
        }
        for (member, first) in owners {
            let Some(id) = anchors.get(&first).copied() else {
                continue;
            };
            if let Some(cell) = view.get(member).filter(|cell| cell.stale) {
                self.entries[id].stale = true;
                self.entries[id].flagged |= !cell.from_load;
            }
            let id32 = u32::try_from(id).unwrap_or(u32::MAX);
            self.index
                .push(CellHolder::new(key(sheet, member.col, member.row), id32));
        }
    }

    /// The formulas that read a cell of the rectangle of `rows` and `columns` of the sheet at
    /// `target`, whatever the cell holds, or name it where only its place is looked at, by the
    /// sheet and the cell they hold: what [`direct_readers`] finds one formula at a time.
    pub(crate) fn readers_of(
        &self,
        target: usize,
        rows: (u32, u32),
        columns: (u32, u32),
    ) -> Vec<(usize, CellPos)> {
        let overlaps = |area: &Resolved| {
            (area.sheets.0..=area.sheets.1).contains(&target)
                && area.rows.0 <= rows.1
                && rows.0 <= area.rows.1
                && area.columns.0 <= columns.1
                && columns.0 <= area.columns.1
        };
        let mut found: Vec<(usize, CellPos)> = self
            .entries
            .iter()
            .filter(|entry| entry.live() && self.precedent_areas(entry).any(overlaps))
            .map(|entry| (entry.sheet(), entry.pos))
            .collect();
        found.extend(
            self.places
                .iter()
                .filter(|(id, area)| self.entries[*id].live() && overlaps(area))
                .map(|(id, _)| (self.entries[*id].sheet(), self.entries[*id].pos)),
        );
        found
    }

    /// Brings the graph up to date with `workbook`, which holds the formulas the graph was made
    /// from, except those that were replaced by values: the stale marks are read again and the
    /// formulas that are gone are left out. Returns `false`, and the graph is no use, when a cell
    /// holds a formula that the graph does not know.
    pub(crate) fn refresh(&mut self, workbook: &Workbook) -> bool {
        for entry in &mut self.entries {
            entry.holds = Holds::Value;
        }
        let total = self.entries.len();
        let mut next = 0;
        for (sheet, view) in workbook.sheets().enumerate() {
            let owners = view.array_owners();
            for (pos, cell) in view.cells_by_column() {
                if cell.formula.is_none() || owners.contains_key(&pos) {
                    continue;
                }
                let wanted = key(sheet, pos.col, pos.row);
                while next < total
                    && key(
                        self.entries[next].sheet(),
                        self.entries[next].pos.col,
                        self.entries[next].pos.row,
                    ) < wanted
                {
                    next += 1;
                }
                let Some(entry) = self.entries.get_mut(next) else {
                    return false;
                };
                if key(entry.sheet(), entry.pos.col, entry.pos.row) != wanted {
                    return false;
                }
                entry.holds = Holds::Formula;
                entry.stale = cell.stale;
                entry.flagged = cell.stale && !cell.from_load;
                next += 1;
            }
            for (member, first) in owners {
                let Some(id) = self
                    .find(sheet, first)
                    .filter(|id| self.entries[*id].live())
                else {
                    continue;
                };
                if let Some(cell) = view.get(member).filter(|cell| cell.stale) {
                    self.entries[id].stale = true;
                    self.entries[id].flagged |= !cell.from_load;
                }
            }
        }
        let entries = &self.entries;
        self.index
            .retain(|held| usize::try_from(held.id()).is_ok_and(|id| entries[id].live()));
        self.follow_spills(workbook);
        true
    }

    /// Gives each dynamic array the area that its spill has in `workbook`, and the cells of the area
    /// their formula in the index, when a calculation changed it since the graph was read.
    fn follow_spills(&mut self, workbook: &Workbook) {
        let mut changed = false;
        for (sheet, view) in workbook.sheets().enumerate() {
            let areas = areas_by_first(&view);
            for pos in view.dynamic_arrays() {
                let Some(id) = self.find(sheet, *pos) else {
                    continue;
                };
                let Some(area) = areas.get(pos) else {
                    continue;
                };
                let Ok(id32) = u32::try_from(id) else {
                    continue;
                };
                if let Ok(at) = self
                    .array_extents
                    .binary_search_by_key(&id32, |(owner, _)| *owner)
                    && self.array_extents[at].1 != *area
                {
                    self.array_extents[at].1 = *area;
                    changed = true;
                }
            }
        }
        if !changed {
            return;
        }
        let entries = &self.entries;
        self.index.retain(|held| {
            let entry = &entries[usize::try_from(held.id()).unwrap_or(usize::MAX)];
            held.key() == key(entry.sheet(), entry.pos.col, entry.pos.row)
        });
        for (sheet, view) in workbook.sheets().enumerate() {
            for (member, first) in view.array_owners() {
                if let Some(id) = self.find(sheet, first)
                    && let Ok(id32) = u32::try_from(id)
                {
                    self.index
                        .push(CellHolder::new(key(sheet, member.col, member.row), id32));
                }
            }
        }
        self.index.sort_unstable();
    }

    /// The formula that holds the cell at `pos`.
    fn find(&self, sheet: usize, pos: CellPos) -> Option<usize> {
        let wanted = key(sheet, pos.col, pos.row);
        let at = self
            .index
            .binary_search_by_key(&wanted, |held| held.key())
            .ok()?;
        usize::try_from(self.index[at].id()).ok()
    }

    /// The formulas that hold a cell of the rectangle.
    fn inside(&self, area: &Resolved) -> impl Iterator<Item = u32> + '_ {
        let (rows, columns, sheets) = (area.rows, area.columns, area.sheets);
        (sheets.0..=sheets.1).flat_map(move |sheet| {
            (columns.0..=columns.1).flat_map(move |col| {
                let low = key(sheet, col, rows.0);
                let high = key(sheet, col, rows.1);
                let start = self.index.partition_point(|held| held.key() < low);
                let end = self.index.partition_point(|held| held.key() <= high);
                self.index[start..end].iter().map(|held| held.id())
            })
        })
    }

    /// The formulas that a formula reads, each once, in order.
    fn reads(&self, id: usize) -> Vec<usize> {
        let mut cursor = self.cursor(id);
        let mut reads: Vec<usize> = Vec::new();
        while let Some(read) = self.next_read(&mut cursor) {
            reads.push(read);
        }
        // The cells of one column come in the order of their formulas, and so do the rectangles
        // of one column read from the top: only a read that goes back needs the sort.
        if !reads.windows(2).all(|pair| pair[0] < pair[1]) {
            reads.sort_unstable();
            reads.dedup();
        }
        reads
    }

    /// Where the walk over what the formula `id` reads starts.
    fn cursor(&self, id: usize) -> Cursor {
        let areas = self.entries[id].precedents();
        Cursor {
            area: areas.start,
            end_area: areas.end,
            sheet: 0,
            col: 0,
            loaded: false,
            at: 0,
            end: 0,
            rows: None,
            pool: None,
        }
    }
}

impl Cursor {
    /// Where the walk over the formulas that hold a cell of the rectangle at `place` of `areas` starts.
    fn over(place: usize) -> Self {
        Self {
            area: 0,
            end_area: 1,
            sheet: 0,
            col: 0,
            loaded: false,
            at: 0,
            end: 0,
            rows: None,
            pool: Some(place),
        }
    }
}

impl Graph {
    /// The next formula that `cursor` reaches among those a formula reads, each rectangle in turn,
    /// with the formulas that two rectangles share, or an array that spans them, met more than
    /// once.
    fn next_read(&self, cursor: &mut Cursor) -> Option<usize> {
        loop {
            while cursor.at < cursor.end {
                let held = self.index[cursor.at];
                let (found, read) = (held.key(), held.id());
                cursor.at += 1;
                // A walk over several columns at once keeps the formulas that are in the rows.
                if let Some((first, last)) = cursor.rows {
                    let row = u32::try_from(found & ROW_MASK).unwrap_or(u32::MAX);
                    if row < first || row > last {
                        continue;
                    }
                }
                return usize::try_from(read).ok();
            }
            if cursor.area >= cursor.end_area {
                return None;
            }
            let place = cursor.pool.unwrap_or_else(|| {
                usize::try_from(self.area_ids[cursor.area]).unwrap_or(usize::MAX)
            });
            let area = &self.areas[place];
            if !cursor.loaded {
                cursor.sheet = area.sheets.0;
                cursor.col = area.columns.0;
                cursor.loaded = true;
            }
            if cursor.sheet > area.sheets.1 {
                cursor.area += 1;
                cursor.loaded = false;
                continue;
            }
            // A rectangle of many columns is one stretch of the index, which is by column.
            let wide = area.columns.1 - area.columns.0 > WIDE_COLUMNS;
            let (low, high, last_column) = if wide {
                (
                    key(cursor.sheet, area.columns.0, 0),
                    key(cursor.sheet, area.columns.1, ROW_MASK_U32),
                    area.columns.1,
                )
            } else {
                (
                    key(cursor.sheet, cursor.col, area.rows.0),
                    key(cursor.sheet, cursor.col, area.rows.1),
                    cursor.col,
                )
            };
            cursor.at = self.index.partition_point(|held| held.key() < low);
            cursor.end =
                cursor.at + self.index[cursor.at..].partition_point(|held| held.key() <= high);
            // The rows are all of them for a whole column, and no formula is left out.
            cursor.rows = (wide && area.rows != (0, ROW_MASK_U32)).then_some(area.rows);
            if last_column >= area.columns.1 {
                cursor.col = area.columns.0;
                cursor.sheet += 1;
            } else {
                cursor.col += 1;
            }
        }
    }

    /// What the results of the formulas in `rows` and `columns` of the sheet at `sheet` depend on,
    /// found by following the cells they read through the formulas that hold them.
    pub(crate) fn cone(&self, workbook: &Workbook, seeds: &[Rect]) -> Cone {
        let names: Vec<&str> = workbook
            .names()
            .iter()
            .map(|name| name.name.as_str())
            .collect();
        let positional_names: Vec<String> = workbook
            .names()
            .iter()
            .filter(|name| by_position(&name.expression))
            .map(|name| sheetrs_core::uppercase_name(&name.name))
            .collect();
        let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
        let mut reader = Reader::new(
            workbook,
            Context {
                names: &names,
                sheets: Some(&sheets),
            },
        );
        let mut seen_areas: HashSet<Resolved> = HashSet::new();
        let hidden: HashSet<usize> = self
            .hidden_rows
            .iter()
            .chain(&self.filtered_rows)
            .copied()
            .collect();
        let mut cone = Cone::default();
        let mut places_of: HashMap<usize, Vec<Resolved>> = HashMap::new();
        for (id, area) in &self.places {
            places_of.entry(*id).or_default().push(*area);
        }
        let mut seen_places: HashSet<Resolved> = HashSet::new();
        let mut defined: Option<Vec<Defined>> = None;
        let mut visited = vec![false; self.entries.len()];
        let mut open: Vec<usize> = Vec::new();
        for (sheet, rows, columns) in seeds {
            let area = Resolved {
                sheets: (*sheet, *sheet),
                rows: *rows,
                columns: *columns,
            };
            open.extend(self.inside(&area).filter_map(|id| usize::try_from(id).ok()));
        }
        while let Some(id) = open.pop() {
            if std::mem::replace(&mut visited[id], true) {
                continue;
            }
            let entry = &self.entries[id];
            cone.opaque |= entry.volatile;
            cone.reads_hidden |= hidden.contains(&id);
            for place in places_of.get(&id).into_iter().flatten() {
                if seen_places.insert(*place) {
                    cone.places.push(*place);
                }
            }
            // The text is read for what is not known yet: an opaque cone stays opaque.
            if (!cone.opaque || entry.volatile)
                && let Some(view) = workbook.sheets().nth(entry.sheet())
                && let Some(formula) = view.get(entry.pos).and_then(|cell| cell.formula)
                && let Some(expression) = reader.read(&view, entry.sheet(), entry.pos, formula)
            {
                if !cone.opaque {
                    let text = print(&expression, sheetrs_formula::Dialect::Ooxml);
                    let lowered = sheetrs_core::uppercase_name(&text);
                    cone.opaque = by_position(&text)
                        || positional_names
                            .iter()
                            .any(|name| lowered.contains(name.as_str()));
                }
                // Only a volatile formula can call `INDIRECT` or `OFFSET`.
                if entry.volatile {
                    let defined = defined.get_or_insert_with(|| defined_names(workbook, &reader));
                    cone.reach.merge(
                        reads(&expression, &sheets, entry.sheet(), entry.pos, defined).reach,
                    );
                }
            }
            for area in self.precedent_areas(entry) {
                if !seen_areas.insert(*area) {
                    continue;
                }
                cone.areas.push(*area);
                open.extend(
                    self.inside(area)
                        .filter_map(|read| usize::try_from(read).ok()),
                );
            }
        }
        cone
    }

    /// The formulas whose result changes when rows are hidden or shown by hand: those that depend
    /// on which rows are hidden and read some of the rows that changed (any rows, when `changed`
    /// is `None`), and those that read them, directly or through others.
    pub(crate) fn hidden_rows_dependents(
        &self,
        changed: Option<&[RowSpan]>,
    ) -> Vec<(usize, CellPos)> {
        self.dependents_of(&self.select_roots_reading(&self.hidden_rows, changed))
    }

    /// The formulas whose result changes when a filter hides or shows rows: those that depend on
    /// which rows are filtered and read some of the rows that changed (any rows, when `changed` is
    /// `None`), and those that read them, directly or through others.
    pub(crate) fn filtered_rows_dependents(
        &self,
        changed: Option<&[RowSpan]>,
    ) -> Vec<(usize, CellPos)> {
        self.dependents_of(&self.select_roots_reading(&self.filtered_rows, changed))
    }

    /// The formulas of `roots` that read a cell of the rows `changed`. A formula that calls a
    /// function that is calculated again on every load, which can read any row, always counts.
    fn select_roots_reading(&self, roots: &[usize], changed: Option<&[RowSpan]>) -> Vec<usize> {
        let Some(changed) = changed else {
            return roots.to_vec();
        };
        let mut spans = changed.to_vec();
        spans.sort_unstable();
        let mut merged: Vec<RowSpan> = Vec::new();
        for span in spans {
            match merged.last_mut() {
                Some((sheet, _, last)) if *sheet == span.0 && span.1 <= last.saturating_add(1) => {
                    *last = (*last).max(span.2);
                }
                _ => merged.push(span),
            }
        }
        roots
            .iter()
            .copied()
            .filter(|id| {
                let entry = &self.entries[*id];
                entry.volatile
                    || self.precedent_areas(entry).any(|area| {
                        let start = merged.partition_point(|(sheet, _, last)| {
                            (*sheet, *last) < (area.sheets.0, area.rows.0)
                        });
                        merged[start..]
                            .iter()
                            .take_while(|(sheet, _, _)| *sheet <= area.sheets.1)
                            .any(|(_, first, last)| *first <= area.rows.1 && *last >= area.rows.0)
                    })
            })
            .collect()
    }

    /// The formulas `roots` and those that read them, directly or through others.
    fn dependents_of(&self, roots: &[usize]) -> Vec<(usize, CellPos)> {
        let mut reached = vec![false; self.entries.len()];
        let mut open: Vec<usize> = roots
            .iter()
            .copied()
            .filter(|id| self.entries[*id].live())
            .collect();
        if open.is_empty() {
            return Vec::new();
        }
        for id in &open {
            reached[*id] = true;
        }
        let mut readers: Vec<Vec<usize>> = vec![Vec::new(); self.entries.len()];
        for id in 0..self.entries.len() {
            if !self.entries[id].live() {
                continue;
            }
            for read in self.reads(id) {
                readers[read].push(id);
            }
        }
        while let Some(id) = open.pop() {
            for reader in &readers[id] {
                if !reached[*reader] {
                    reached[*reader] = true;
                    open.push(*reader);
                }
            }
        }
        self.entries
            .iter()
            .zip(reached)
            .filter(|(_, reached)| *reached)
            .map(|(entry, _)| (entry.sheet(), entry.pos))
            .collect()
    }

    /// Whether a group of nodes that read each other reaches its readers, and whether it is due, given
    /// whether something it read does reach its readers. The formulas that read each other reach their
    /// readers like the volatile ones.
    fn settle(&self, group: &[usize], reads_dirty: bool) -> (bool, bool) {
        let is_dirty = if let [member] = group {
            match self.entries.get(*member) {
                Some(entry) => entry.flagged || entry.volatile || reads_dirty,
                None => reads_dirty,
            }
        } else {
            true
        };
        let is_stale = group
            .iter()
            .any(|member| self.entries.get(*member).is_some_and(|entry| entry.stale));
        (is_dirty, is_dirty || is_stale)
    }

    /// The formulas that are due: the stale ones, the volatile ones, and those that read a
    /// volatile formula, a loop of formulas or a flagged formula, directly or not. A formula that
    /// is stale without being flagged does not make its readers due. A group of formulas that read each other is due when any of them
    /// is.
    fn due(&self) -> Vec<bool> {
        let count = self.entries.len();
        let mut due = vec![false; count];
        self.walk_groups(|group, reads_dirty| {
            let (is_dirty, is_due) = self.settle(group, reads_dirty);
            for member in group.iter().filter(|member| **member < count) {
                due[*member] = is_due;
            }
            is_dirty
        });
        due
    }

    /// The groups of formulas that read each other, directly or through others; a formula that
    /// reads only itself is a group of its own. Such a formula reads its cell through a
    /// rectangle, and the walk puts the two in one group of two nodes.
    pub(crate) fn find_circular_groups(&self) -> Vec<Vec<usize>> {
        let count = self.entries.len();
        let mut groups = Vec::new();
        self.walk_groups(|group, _| {
            if group.len() > 1 {
                groups.push(
                    group
                        .iter()
                        .copied()
                        .filter(|member| *member < count)
                        .collect(),
                );
            }
            true
        });
        groups
    }

    /// Calls `settle` with each group of nodes that read each other, after the groups it reads,
    /// and whether a group it reads reaches its readers; `settle` returns whether this one does.
    fn walk_groups(&self, mut settle: impl FnMut(&[usize], bool) -> bool) {
        // The walk goes over formulas and over the rectangles that formulas read, which are the
        // nodes after the formulas: a formula reads the rectangles of its text, and a rectangle
        // reads the formulas that hold its cells. A rectangle that many formulas read is walked
        // once, where one edge for each formula and each cell would walk it once for each formula.
        // Two formulas read each other exactly when they are in a group of nodes that read each
        // other, and a formula that reads itself is in a group with the rectangle that holds it.
        enum Walk {
            Formula { at: usize, end: usize },
            Area(Cursor),
        }
        struct Visit {
            node: usize,
            walk: Walk,
            low: u32,
            /// Whether a formula it read, other than itself, is one that reaches its readers.
            reads_dirty: bool,
        }
        let count = self.entries.len();
        let nodes = count + self.areas.len();
        let unvisited = u32::MAX;
        let mut number = vec![unvisited; nodes];
        let mut done = vec![false; nodes];
        let mut dirty = vec![false; nodes];
        let mut counter = 0_u32;
        let mut open: Vec<usize> = Vec::new();
        let walk_of = |node: usize| {
            if node < count {
                let places = self.entries[node].precedents();
                Walk::Formula {
                    at: places.start,
                    end: places.end,
                }
            } else {
                Walk::Area(Cursor::over(node - count))
            }
        };
        for start in 0..count {
            if number[start] != unvisited || !self.entries[start].live() {
                continue;
            }
            number[start] = counter;
            counter += 1;
            open.push(start);
            let mut stack = vec![Visit {
                node: start,
                walk: walk_of(start),
                low: number[start],
                reads_dirty: false,
            }];
            while let Some(top) = stack.last_mut() {
                let read = match &mut top.walk {
                    Walk::Formula { at, end } => (*at < *end).then(|| {
                        let place = usize::try_from(self.area_ids[*at]).unwrap_or(usize::MAX);
                        *at += 1;
                        count + place
                    }),
                    Walk::Area(cursor) => self.next_read(cursor),
                };
                if let Some(read) = read {
                    if number[read] == unvisited {
                        number[read] = counter;
                        counter += 1;
                        open.push(read);
                        stack.push(Visit {
                            node: read,
                            walk: walk_of(read),
                            low: number[read],
                            reads_dirty: false,
                        });
                    } else if done[read] {
                        top.reads_dirty |= dirty[read];
                    } else {
                        top.low = top.low.min(number[read]);
                    }
                    continue;
                }
                let Some(finished) = stack.pop() else { break };
                if let Some(parent) = stack.last_mut() {
                    parent.low = parent.low.min(finished.low);
                }
                if finished.low != number[finished.node] {
                    continue;
                }
                // `finished` leads a group of nodes that read each other.
                let first = open
                    .iter()
                    .rposition(|member| *member == finished.node)
                    .unwrap_or(0);
                let group: Vec<usize> = open.split_off(first);
                let is_dirty = settle(&group, finished.reads_dirty);
                for member in group {
                    done[member] = true;
                    dirty[member] = is_dirty;
                }
                // The node that read this group learns whether it reaches its readers.
                if let Some(parent) = stack.last_mut() {
                    parent.reads_dirty |= is_dirty;
                }
            }
        }
    }

    /// Calculates the formulas that are due, each when another reads it or in turn, and puts
    /// their results in the workbook.
    pub(crate) fn run(&self, workbook: &mut Workbook, options: Options) -> Result<Report, Error> {
        let due = if options.all {
            self.entries.iter().map(Entry::live).collect()
        } else {
            self.due()
        };
        self.run_due(
            workbook,
            options.now,
            &due,
            if options.all {
                Pass::Everything
            } else {
                Pass::Opening
            },
        )
    }

    /// The formulas that are due when the cells in `changed`, given as a sheet, rows and columns,
    /// have changed: those the graph keeps due, the formulas that read a changed cell and those
    /// that read these, directly or not.
    ///
    /// With `edited`, the cells were changed by an operation: the formulas that are due whatever changes
    /// are due too, and so is each dynamic array that a changed cell could block or free, which is
    /// one at the top left of it. Without it, the cells are those that the spill of a dynamic array
    /// gained or lost, and only their readers are due.
    pub(crate) fn due_after(
        &self,
        workbook: &Workbook,
        changed: &[Rect],
        edited: bool,
    ) -> Vec<bool> {
        let reverse = self.reverse.get_or_init(|| Reverse::of(self));
        let count = self.entries.len();
        let mut due = if !edited {
            vec![false; count]
        } else if let Some(base) = &self.base {
            let mut due = vec![false; count];
            for id in base {
                if let Some(slot) = due.get_mut(usize::try_from(*id).unwrap_or(usize::MAX)) {
                    *slot = true;
                }
            }
            due
        } else {
            self.due()
        };
        let mut reached = vec![false; count];
        let mut next: Vec<usize> = Vec::new();
        let visit =
            |id: u32, reached: &mut Vec<bool>, due: &mut Vec<bool>, next: &mut Vec<usize>| {
                let id = usize::try_from(id).unwrap_or(usize::MAX);
                if !reached[id] && self.entries[id].live() {
                    reached[id] = true;
                    due[id] = true;
                    next.push(id);
                }
            };
        for (sheet, rows, columns) in changed {
            reverse.owners(*sheet, *rows, *columns, &mut |id| {
                visit(id, &mut reached, &mut due, &mut next);
            });
        }
        // The area of a dynamic array is the one its spill has in the workbook, which the calculation
        // that gave it the area is the only one to know.
        let mut spilled: HashMap<usize, (CellPos, CellPos)> = HashMap::new();
        for (sheet, view) in workbook.sheets().enumerate() {
            let areas = areas_by_first(&view);
            for pos in view.dynamic_arrays() {
                let Some(id) = self.find(sheet, *pos).filter(|id| self.entries[*id].live()) else {
                    continue;
                };
                if let Some(area) = areas.get(pos) {
                    spilled.insert(id, *area);
                }
                if edited
                    && changed.iter().any(|(changed_sheet, rows, columns)| {
                        *changed_sheet == sheet && rows.1 >= pos.row && columns.1 >= pos.col
                    })
                {
                    let id32 = u32::try_from(id).unwrap_or(u32::MAX);
                    visit(id32, &mut reached, &mut due, &mut next);
                }
            }
        }
        // The formulas reached are followed a wave at a time: the cells of a wave that are next to
        // each other are asked about as one rectangle, so that a formula that reads many of them
        // is found once and not once for each.
        let mut wave: Vec<(usize, u32, u32, u32)> = Vec::new();
        while !next.is_empty() {
            wave.clear();
            for id in next.drain(..) {
                let entry = &self.entries[id];
                match spilled.get(&id).copied().or_else(|| self.array_extent(id)) {
                    None => wave.push((entry.sheet(), entry.pos.col, entry.pos.row, entry.pos.row)),
                    Some((first, last)) => {
                        for col in first.col..=last.col {
                            wave.push((entry.sheet(), col, first.row, last.row));
                        }
                    }
                }
            }
            wave.sort_unstable();
            let mut at = 0;
            while at < wave.len() {
                let (sheet, col, first, mut last) = wave[at];
                let mut end = at + 1;
                while end < wave.len()
                    && wave[end].0 == sheet
                    && wave[end].1 == col
                    && wave[end].2 <= last.saturating_add(1)
                {
                    last = last.max(wave[end].3);
                    end += 1;
                }
                reverse.owners(sheet, (first, last), (col, col), &mut |id| {
                    visit(id, &mut reached, &mut due, &mut next);
                });
                at = end;
            }
        }
        due
    }

    /// The formulas that read a cell of any of the rectangles, by the sheet and the cell they hold.
    pub(crate) fn readers_of_any(&self, rectangles: &[Rect]) -> Vec<(usize, CellPos)> {
        let reverse = self.reverse.get_or_init(|| Reverse::of(self));
        let mut seen = vec![false; self.entries.len()];
        let mut found = Vec::new();
        for (sheet, rows, columns) in rectangles {
            reverse.owners(*sheet, *rows, *columns, &mut |id| {
                let id = usize::try_from(id).unwrap_or(usize::MAX);
                if !seen[id] && self.entries[id].live() {
                    seen[id] = true;
                    found.push((self.entries[id].sheet(), self.entries[id].pos));
                }
            });
        }
        found
    }

    /// Calculates the formulas of `due`, which has one place for each formula of the graph, and then
    /// those that read the cells that the spill of a dynamic array gained or lost, which the
    /// calculation knows only once it has the result of the array.
    pub(crate) fn run_due(
        &self,
        workbook: &mut Workbook,
        now: crate::Clock,
        due: &[bool],
        pass: Pass<'_>,
    ) -> Result<Report, Error> {
        let (mut report, mut respilled) = self.run_pass(workbook, now, due, pass)?;
        if respilled.is_empty() {
            return Ok(report);
        }
        // The graph that knows the areas of the spills is read once and then follows them.
        let mut graph = Graph::of(workbook);
        // Each pass settles at least one more array of a chain of arrays that read each other's spills, so
        // the passes that a chain needs are at most the arrays there are; more means the spills never settle.
        let most = workbook
            .sheets()
            .map(|view| view.dynamic_arrays().len())
            .sum::<usize>()
            + 1;
        let mut passes = 0;
        while !respilled.is_empty() && passes < most {
            passes += 1;
            let rectangles: Vec<Rect> = respilled.iter().map(|spill| spill.area).collect();
            let mut due = graph.due_after(workbook, &rectangles, false);
            // An array that the last pass gave its area keeps its result, unless it reads the spill of another.
            for spill in &respilled {
                if let Some(id) = graph.find(spill.area.0, spill.first)
                    && !graph.reads_any_but(id, &rectangles, spill.area)
                {
                    due[id] = false;
                }
            }
            let (next, again) = graph.run_pass(workbook, now, &due, pass)?;
            report.calculated += next.calculated;
            for warning in next.warnings {
                if !report.warnings.contains(&warning) {
                    report.warnings.push(warning);
                }
            }
            respilled = again;
            if !respilled.is_empty() && !graph.refresh(workbook) {
                graph = Graph::of(workbook);
            }
        }
        Ok(report)
    }

    /// What a calculation did, but for the formulas it calculated: `looped` tells which formulas read
    /// themselves, and `loops` are the first ones that were found.
    fn build_report(&self, looped: &[bool], loops: Vec<Vec<usize>>) -> Report {
        Report {
            formulas: self.entries.iter().filter(|entry| entry.live()).count(),
            stale: self
                .entries
                .iter()
                .filter(|entry| entry.live() && entry.stale)
                .count(),
            calculated: 0,
            circular: looped.iter().filter(|looped| **looped).count(),
            unread: self
                .unreadable
                .iter()
                .filter(|id| self.entries[**id].live())
                .count(),
            loops: loops
                .into_iter()
                .map(|ids| {
                    ids.into_iter()
                        .map(|id| (self.entries[id].sheet(), self.entries[id].pos))
                        .collect()
                })
                .collect(),
            circular_at: looped
                .iter()
                .enumerate()
                .filter(|(_, looped)| **looped)
                .map(|(id, _)| (self.entries[id].sheet(), self.entries[id].pos))
                .collect(),
            warnings: Vec::new(),
        }
    }

    /// Calculates the formulas of `due`, once, and returns the dynamic arrays whose spill changed.
    fn run_pass(
        &self,
        workbook: &mut Workbook,
        now: crate::Clock,
        due: &[bool],
        pass: Pass<'_>,
    ) -> Result<(Report, Vec<Respilled>), Error> {
        let sheets: Vec<String> = workbook
            .sheets()
            .map(|view| view.name().to_owned())
            .collect();
        let names: Vec<String> = workbook
            .names()
            .iter()
            .map(|name| name.name.clone())
            .collect();
        let sheet_names: Vec<&str> = sheets.iter().map(String::as_str).collect();
        let name_refs: Vec<&str> = names.iter().map(String::as_str).collect();
        let source: &Workbook = workbook;
        let system = source.date_system();
        let trouble = Arc::new(ClockTrouble::default());
        // A chain of formulas that read each other is calculated one inside the other.
        let calculate = || {
            // The clock is read in each call of `NOW` and `TODAY`.
            let (fixed, live) = match now {
                crate::Clock::Fixed(serial) => (serial, None),
                clock => {
                    let read = ClockTrouble::reading(&trouble, clock, system);
                    (0.0, Some(read))
                }
            };
            let resolution = Resolution {
                graph: self,
                workbook: source,
                sheets: &sheet_names,
                now: fixed,
                live,
                due,
                reader: RefCell::new(Reader::new(
                    source,
                    Context {
                        names: &name_refs,
                        sheets: Some(&sheet_names),
                    },
                )),
                states: RefCell::new(vec![State::Waiting; self.entries.len()]),
                results: RefCell::new(vec![Slot::Unset; self.entries.len()]),
                looped: RefCell::new(vec![false; self.entries.len()]),
                spills: RefCell::new(HashMap::new()),
                formats: RefCell::new(HashMap::new()),
                general: "General".into(),
                deduction: RefCell::new(ResultFormats::new(source.locale())),
                spill_indexes: RefCell::new(HashMap::new()),
                stack: RefCell::new(Vec::new()),
                too_long: std::cell::Cell::new(false),
                loops: RefCell::new(Vec::new()),
                cycles: RefCell::new(std::collections::HashMap::new()),
                round: RefCell::new(None),
                minimum_calculations: std::cell::Cell::new(3),
                hard: matches!(pass, Pass::Everything),
                edited: pass.touched(),
            };
            for (id, is_due) in due.iter().enumerate() {
                if *is_due {
                    resolution.ensure(id);
                }
            }
            (!resolution.too_long.get()).then(|| {
                (
                    resolution.results.into_inner(),
                    resolution.looped.into_inner(),
                    resolution.loops.into_inner(),
                    resolution.spills.into_inner(),
                    resolution.formats.into_inner(),
                )
            })
        };
        // A target with threads gives the calculation a stack of its own; one without them runs it on
        // the stack of the caller, which is the one that its linker setting sizes.
        #[cfg(not(target_family = "wasm"))]
        let finished = std::thread::scope(|scope| -> Result<_, Error> {
            let handle = std::thread::Builder::new()
                .stack_size(CALCULATION_STACK)
                .spawn_scoped(scope, calculate)
                .map_err(Error::Thread)?;
            match handle.join() {
                Ok(finished) => Ok(finished),
                Err(panic) => std::panic::resume_unwind(panic),
            }
        })?;
        #[cfg(target_family = "wasm")]
        let finished = calculate();
        let Some((results, looped, loops, spills, formats)) = finished else {
            return Err(Error::ChainTooLong);
        };
        if trouble.failed.load(Ordering::Relaxed) {
            return Err(Error::Clock);
        }
        let mut report = self.build_report(&looped, loops);
        if trouble.fell_to_utc.load(Ordering::Relaxed) {
            report.warnings.push(crate::LOCAL_CLOCK_WARNING.to_owned());
        }
        let (calculated, respilled) = self.store(workbook, results, &spills, pass)?;
        report.calculated = calculated;
        // The cells of a column in order, which the runs of the styles take at their end.
        let mut formats: Vec<_> = formats.into_iter().collect();
        formats.sort_unstable_by_key(|((sheet, pos), _)| (*sheet, pos.col, pos.row));
        workbook.set_result_formats(formats);
        Ok((report, respilled))
    }

    /// Puts the results of the formulas in the workbook; returns how many formulas had one and the
    /// dynamic arrays whose spill changed. A dynamic array takes the area of its result, in the order
    /// of the formulas, so that of two whose spills cross the later one holds the cells they share.
    fn store(
        &self,
        workbook: &mut Workbook,
        results: Vec<Slot>,
        spills: &HashMap<usize, (usize, usize)>,
        pass: Pass<'_>,
    ) -> Result<(usize, Vec<Respilled>), Error> {
        let mut frozen = Vec::new();
        let stored = self.store_unsealed(workbook, results, spills, pass, &mut frozen);
        workbook.seal();
        for (sheet, firsts) in frozen.iter().enumerate() {
            workbook.freeze_spills(sheet, firsts);
        }
        stored
    }

    /// [`Graph::store`] that leaves the cells that the spills gained pending in the workbook and gives the arrays that
    /// froze, by sheet, instead of freezing them.
    fn store_unsealed(
        &self,
        workbook: &mut Workbook,
        results: Vec<Slot>,
        spills: &HashMap<usize, (usize, usize)>,
        pass: Pass<'_>,
        frozen: &mut Vec<Vec<CellPos>>,
    ) -> Result<(usize, Vec<Respilled>), Error> {
        frozen.resize_with(workbook.sheets().len(), Vec::new);
        let mut calculated = 0;
        let mut respilled = Vec::new();
        // The area that each array has before its spill is stored; a spill resizes only its own array.
        let areas: Vec<HashMap<CellPos, (CellPos, CellPos)>> = workbook
            .sheets()
            .map(|view| areas_by_first(&view))
            .collect();
        for (id, slot) in results.into_iter().enumerate() {
            let entry = &self.entries[id];
            if let (Some((rows, columns)), false) = (spills.get(&id), matches!(slot, Slot::Unset)) {
                calculated += 1;
                let last = CellPos {
                    row: entry.pos.row + u32::try_from(rows - 1).unwrap_or(0),
                    col: entry.pos.col + u32::try_from(columns - 1).unwrap_or(0),
                };
                let before = areas
                    .get(entry.sheet())
                    .and_then(|areas| areas.get(&entry.pos))
                    .map_or(entry.pos, |(_, last)| *last);
                workbook.resize_array_unsealed(entry.sheet(), entry.pos, last)?;
                if before != last {
                    // A spill that grows when the document is calculated, and not after an edit, is frozen.
                    if !matches!(pass, Pass::Edit(_))
                        && let Some(firsts) = frozen.get_mut(entry.sheet())
                    {
                        firsts.push(entry.pos);
                    }
                    respilled.push(Respilled {
                        first: entry.pos,
                        area: (
                            entry.sheet(),
                            (entry.pos.row, before.row.max(last.row)),
                            (entry.pos.col, before.col.max(last.col)),
                        ),
                    });
                }
                let width = columns;
                for (at, value) in slot.into_values().into_iter().enumerate() {
                    let pos = CellPos {
                        row: entry.pos.row + u32::try_from(at / width).unwrap_or(0),
                        col: entry.pos.col + u32::try_from(at % width).unwrap_or(0),
                    };
                    workbook.set_result(entry.sheet(), pos, &value)?;
                }
                continue;
            }
            match slot {
                Slot::Unset => {}
                Slot::One(value) if self.array_extent(id).is_none() => {
                    calculated += 1;
                    workbook.set_result(entry.sheet(), entry.pos, &value)?;
                }
                other => {
                    calculated += 1;
                    for (pos, value) in self
                        .cells_filled_by(id)
                        .into_iter()
                        .zip(other.into_values())
                    {
                        workbook.set_result(entry.sheet(), pos, &value)?;
                    }
                }
            }
        }
        Ok((calculated, respilled))
    }
}

/// What a calculation is for, which decides how a dynamic array that was frozen and how a loop are calculated.
#[derive(Clone, Copy)]
pub(crate) enum Pass<'a> {
    /// The calculation that opens a document, and the one of the inputs of a run.
    Opening,
    /// The calculation of every formula, which goes on from the numbers that a loop holds.
    Everything,
    /// The calculation after an edit of cells, with the dynamic arrays whose area the edited cells touch (one place for
    /// each formula): a frozen dynamic array that is not one of them answers the edit in its first cell.
    Edit(&'a [bool]),
}

impl<'a> Pass<'a> {
    fn touched(self) -> Option<&'a [bool]> {
        match self {
            Self::Edit(touched) => Some(touched),
            _ => None,
        }
    }
}

/// A dynamic array whose spill changed: the cell of the formula and the rectangle that the spill
/// had and has, as a sheet, rows and columns.
struct Respilled {
    first: CellPos,
    area: Rect,
}

/// How much stack the calculation has: a formula that reads another is calculated inside it.
#[cfg(not(target_family = "wasm"))]
const CALCULATION_STACK: usize = 2 << 30;

/// The error of a loop that iteration does not bring under the minimum change.
fn not_converged() -> Value {
    Value::Error(sheetrs_core::ErrorKind::Other("Err:523".into()))
}

/// The greatest change between two rounds of the values of a loop; a value that is not a number
/// changes by nothing or by all.
fn change(before: &[Vec<Value>], after: &[Vec<Value>]) -> f64 {
    let number = |value: &Value| match value {
        Value::Number(n) => Some(*n),
        Value::EmptyResult | Value::Empty => Some(0.0),
        _ => None,
    };
    before
        .iter()
        .flatten()
        .zip(after.iter().flatten())
        .map(|(a, b)| match (number(a), number(b)) {
            (Some(x), Some(y)) => (x - y).abs(),
            _ if a == b => 0.0,
            _ => f64::INFINITY,
        })
        .fold(0.0, f64::max)
}

/// The error of a dynamic array whose spill is blocked.
const SPILL_ERROR: &str = "#SPILL!";

/// How many loops are kept, to show how formulas read themselves.
const FIRST_LOOPS: usize = 5;

/// The most formulas that read each other in a row that the calculation follows. Outside a browser
/// they fit the stack with room and are more than the rows of a column. Where the calculation runs on the stack
/// of the caller (a target without threads), the stack is the 256 MiB that the linker setting
/// gives, and a chain of 1 000 000 fits it while one of 1 099 999 overflows it. A browser target
/// recurses on the stack of the engine that runs it, which a module cannot size: how far a chain
/// reaches depends on how much each formula nests and on the engine.
const LONGEST_CHAIN: usize = if cfg!(all(target_arch = "wasm32", target_os = "unknown")) {
    200
} else if cfg!(target_family = "wasm") {
    400_000
} else {
    1_100_000
};

/// What a calculation gave for a formula: nothing yet, the one value of a formula of one cell, or
/// the values of the cells of an array. A formula of one cell keeps its value without a table.
#[derive(Clone, Default)]
enum Slot {
    #[default]
    Unset,
    One(Value),
    Many(Vec<Value>),
}

impl Slot {
    /// The slot that holds `values`; none for no value.
    fn of(mut values: Vec<Value>) -> Self {
        match values.len() {
            0 => Self::Unset,
            1 => values.pop().map_or(Self::Unset, Self::One),
            _ => Self::Many(values),
        }
    }

    fn as_slice(&self) -> Option<&[Value]> {
        match self {
            Self::Unset => None,
            Self::One(value) => Some(std::slice::from_ref(value)),
            Self::Many(values) => Some(values),
        }
    }

    fn into_values(self) -> Vec<Value> {
        match self {
            Self::Unset => Vec::new(),
            Self::One(value) => vec![value],
            Self::Many(values) => values,
        }
    }
}

#[derive(Clone, Copy, PartialEq)]
enum State {
    Waiting,
    Calculating,
    Done,
}

/// What the reads of the clock of a calculation found, set from the closure that the calls of `NOW` and `TODAY`
/// share with the calculation.
#[derive(Default)]
struct ClockTrouble {
    /// A reading failed: the time is not a date of the workbook.
    failed: AtomicBool,
    /// The local clock read UTC because the platform has no time zone.
    fell_to_utc: AtomicBool,
}

impl ClockTrouble {
    /// The reading of `clock` that each call of `NOW` and `TODAY` makes, which notes in `this` what it finds.
    fn reading(
        this: &Arc<Self>,
        clock: crate::Clock,
        system: sheetrs_core::DateSystem,
    ) -> Rc<dyn Fn() -> f64> {
        let trouble = Arc::clone(this);
        Rc::new(move || {
            let Ok((serial, fell_to_utc)) = clock.serial(system) else {
                trouble.failed.store(true, Ordering::Relaxed);
                return 0.0;
            };
            if fell_to_utc {
                trouble.fell_to_utc.store(true, Ordering::Relaxed);
            }
            serial
        })
    }
}

/// The number formats that a calculation changes, by sheet and cell; `None` where the result has
/// none.
type Formats = HashMap<(usize, CellPos), Option<Arc<str>>>;

/// The calculation in progress: what each formula that is due has given, and the formulas being
/// calculated, which is how a formula that reads itself is found.
struct Resolution<'a> {
    graph: &'a Graph,
    workbook: &'a Workbook,
    sheets: &'a [&'a str],
    /// The moment that every call of `NOW` and `TODAY` gives when `live` is `None`, as a serial date of the date
    /// system of the workbook.
    now: f64,
    /// The reading of the clock that each call of `NOW` and `TODAY` makes.
    live: Option<Rc<dyn Fn() -> f64>>,
    due: &'a [bool],
    reader: RefCell<Reader<'a>>,
    states: RefCell<Vec<State>>,
    results: RefCell<Vec<Slot>>,
    looped: RefCell<Vec<bool>>,
    /// The rows and columns of the spill of each dynamic array that was calculated: one of each when
    /// its result is one item or does not fit.
    spills: RefCell<HashMap<usize, (usize, usize)>>,
    /// See [`Formats`].
    formats: RefCell<Formats>,
    general: Arc<str>,
    deduction: RefCell<ResultFormats>,
    /// The areas and spills of the dynamic arrays of each sheet, read when a sheet first needs them: the
    /// workbook is not written while it is calculated.
    spill_indexes: RefCell<HashMap<usize, Rc<SpillIndex<'a>>>>,
    stack: RefCell<Vec<usize>>,
    /// Whether a chain of formulas was longer than the calculation follows.
    too_long: std::cell::Cell<bool>,
    /// The first loops found, as the formulas on the stack from the one that is read again.
    loops: RefCell<Vec<Vec<usize>>>,
    /// With iteration on, the formulas that make each loop, by the one that is read again, in the
    /// order they were opened.
    cycles: RefCell<std::collections::HashMap<usize, Vec<usize>>>,
    /// The round of the loop that is being iterated, if one is.
    round: RefCell<Option<Round>>,
    /// How many times each formula of the loop that is being iterated is calculated before the round may
    /// end.
    minimum_calculations: std::cell::Cell<usize>,
    /// Whether every formula is calculated, as a forced calculation does, which goes on from the numbers
    /// that a loop holds.
    hard: bool,
    /// After an edit of cells, which formulas are dynamic arrays whose area the edited cells touch; a frozen dynamic
    /// array that is not one of them answers the edit in its first cell. `None` when the calculation does not follow an
    /// edit.
    edited: Option<&'a [bool]>,
}

/// A round of the iteration of a loop: the formulas of the loop, in the order they were opened, how many
/// times each was calculated, and whether the change of its last calculation was under the minimum.
struct Round {
    members: Vec<usize>,
    counts: Vec<usize>,
    small: Vec<bool>,
    /// Whether every formula of the loop was calculated enough times and changed by less than the
    /// minimum, which ends the round where it is.
    done: bool,
}

impl std::fmt::Debug for Resolution<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("Resolution")
    }
}

impl Resolution<'_> {
    /// Calculates a formula that is due, unless it is being calculated or already was.
    fn ensure(&self, id: usize) {
        let state = self.states.borrow()[id];
        match state {
            State::Done => return,
            State::Calculating => {
                if self.reads_its_own_spill(id) {
                    return;
                }
                // A formula of the loop that a round is calculating is read as it was.
                if self
                    .round
                    .borrow()
                    .as_ref()
                    .is_some_and(|round| round.members.contains(&id))
                {
                    return;
                }
                // The formulas from this one to the last being calculated read themselves.
                let stack = self.stack.borrow();
                let from = stack.iter().rposition(|open| *open == id).unwrap_or(0);
                if self.workbook.config().iteration.enabled {
                    let mut cycles = self.cycles.borrow_mut();
                    let members = cycles.entry(id).or_default();
                    for open in &stack[from..] {
                        if !members.contains(open) {
                            members.push(*open);
                        }
                    }
                    return;
                }
                let mut looped = self.looped.borrow_mut();
                for open in &stack[from..] {
                    looped[*open] = true;
                }
                let mut loops = self.loops.borrow_mut();
                if loops.len() < FIRST_LOOPS {
                    loops.push(stack[from..].to_vec());
                }
                return;
            }
            State::Waiting => {
                let member = self
                    .round
                    .borrow()
                    .as_ref()
                    .is_some_and(|round| round.members.contains(&id));
                if member {
                    self.calculate_in_round(id);
                    return;
                }
            }
        }
        if self.stack.borrow().len() >= LONGEST_CHAIN {
            self.too_long.set(true);
            return;
        }
        self.states.borrow_mut()[id] = State::Calculating;
        self.stack.borrow_mut().push(id);
        let calculated = self.calculate(id);
        self.stack.borrow_mut().pop();
        self.results.borrow_mut()[id] = if self.looped.borrow()[id] {
            if let Some(spill) = self.spills.borrow_mut().get_mut(&id) {
                *spill = (1, 1);
            }
            let cells = self.cells_filled_by(id).len();
            Slot::of(vec![circular(); cells])
        } else {
            calculated.unwrap_or_default()
        };
        self.states.borrow_mut()[id] = State::Done;
        let members = self.cycles.borrow_mut().remove(&id);
        if let Some(members) = members {
            self.iterate(id, members);
        }
    }

    /// Calculates the formulas of a loop again and again, each round from the formula `start` where the loop
    /// closed, which calculates what it reads first, until each formula changed by less than the minimum
    /// change the last time it was calculated, as `LibreOffice` does when iteration is on. The first
    /// calculation reads the formulas of the loop as 0, and as what they held when everything is calculated
    /// again and the loop was calculated before; a formula is calculated at least three times in the first case and at least twice
    /// in the other; a loop that is not under the minimum change after the most steps (one more calculation
    /// than steps) is `Err:523`. A round that finds every formula under the minimum ends where it is.
    fn iterate(&self, start: usize, mut members: Vec<usize>) {
        let settings = self.workbook.config().iteration;
        let steps = usize::from(settings.steps);
        // A loop that held no number before is read as 0, and so is one that a calculation of the formulas due
        // finds: only a calculation of everything goes on from the numbers of a loop that was calculated.
        let fresh = !self.hard
            || members
                .iter()
                .any(|member| self.graph.entries[*member].stale);
        members.dedup();
        let before = |member: &usize| {
            let cells = self.cells_filled_by(*member);
            let entry = &self.graph.entries[*member];
            let view = self.workbook.sheets().nth(entry.sheet());
            cells
                .into_iter()
                .map(|pos| {
                    if fresh {
                        return Value::Number(0.0);
                    }
                    view.as_ref()
                        .and_then(|view| view.get(pos))
                        .map_or(Value::Number(0.0), |cell| cell.to_cell().value)
                })
                .collect::<Vec<Value>>()
        };
        let small: Vec<bool> = members
            .iter()
            .map(|member| {
                let now = self.results.borrow()[*member].clone().into_values();
                change(&[before(member)], &[now]) <= settings.minimum_change
            })
            .collect();
        let minimum = if fresh { 3 } else { 2 };
        let outer = self.round.replace(Some(Round {
            counts: vec![1; members.len()],
            small,
            members: members.clone(),
            done: false,
        }));
        // A loop that goes on from its values has no calculation that reads it as 0, so it has one round less.
        let rounds = if fresh {
            steps.max(1)
        } else {
            steps.saturating_sub(1)
        };
        let mut done = false;
        for _ in 0..rounds {
            for member in &members {
                self.states.borrow_mut()[*member] = State::Waiting;
            }
            self.minimum_calculations.set(minimum);
            self.calculate_in_round(start);
            for member in &members {
                if self.states.borrow()[*member] == State::Waiting {
                    self.calculate_in_round(*member);
                }
            }
            done = self.round.borrow().as_ref().is_some_and(|round| round.done);
            if done {
                break;
            }
            if let Some(round) = self.round.borrow_mut().as_mut() {
                round.done = false;
            }
        }
        let converged = done
            || self
                .round
                .borrow()
                .as_ref()
                .is_some_and(|round| round.small.iter().all(|small| *small));
        if !converged {
            for member in &members {
                let cells = self.cells_filled_by(*member).len();
                self.results.borrow_mut()[*member] = Slot::of(vec![not_converged(); cells]);
                self.looped.borrow_mut()[*member] = true;
            }
        }
        self.round.replace(outer);
    }

    /// Calculates formula `id` of the loop that is being iterated, unless the round is over, from the values
    /// that the other formulas of the loop have now.
    fn calculate_in_round(&self, id: usize) {
        if self.states.borrow()[id] != State::Waiting {
            return;
        }
        if self.round.borrow().as_ref().is_none_or(|round| round.done) {
            self.states.borrow_mut()[id] = State::Done;
            return;
        }
        self.states.borrow_mut()[id] = State::Calculating;
        self.stack.borrow_mut().push(id);
        let calculated = self.calculate(id);
        self.stack.borrow_mut().pop();
        // A formula that was being calculated when what it read ended the round keeps what it had.
        if self.round.borrow().as_ref().is_none_or(|round| round.done) {
            self.states.borrow_mut()[id] = State::Done;
            return;
        }
        let values = calculated.map_or_default(Slot::into_values);
        let minimum_change = self.workbook.config().iteration.minimum_change;
        let before = self.results.borrow()[id].clone().into_values();
        self.results.borrow_mut()[id] = Slot::of(values.clone());
        self.states.borrow_mut()[id] = State::Done;
        if let Some(round) = self.round.borrow_mut().as_mut()
            && let Some(at) = round.members.iter().position(|member| *member == id)
        {
            round.small[at] = change(&[before], &[values]) <= minimum_change;
            round.counts[at] += 1;
            let enough = self.minimum_calculations.get();
            round.done = round.counts.iter().all(|count| *count >= enough)
                && round.small.iter().all(|small| *small);
        }
    }

    /// The value of a formula of one cell, whose result gives its number format to a cell that
    /// takes it.
    fn single_value(
        &self,
        compiled: &sheetrs_formula::Compiled,
        expression: &Expr,
        site: &Site<'_>,
    ) -> Value {
        // Only a cell that takes a format keeps what the calculation chose.
        let takes = self.takes_format(site.sheet, site.cell);
        let (value, choices) = if takes {
            compiled.evaluate_choosing(site)
        } else {
            (compiled.evaluate_unfilled(site), Choices::default())
        };
        let value = match value {
            Value::Empty => Value::EmptyResult,
            value => value,
        };
        // The cells that the formula reads are calculated by now, with their formats.
        if takes {
            self.deduce_format(expression, &choices, &value, site);
        }
        self.round_result(site.sheet, site.cell, value)
    }

    /// Whether the cell takes the number format of its result: one of the `General` format, or
    /// one that holds the format of an earlier result.
    fn takes_format(&self, sheet: usize, pos: CellPos) -> bool {
        self.workbook.has_result_format(sheet, pos)
            || self.workbook.number_format_of(sheet, pos) == "General"
    }

    /// Keeps the number format of the result of `expression` in a cell that takes it.
    fn deduce_format(&self, expression: &Expr, choices: &Choices, value: &Value, site: &Site<'_>) {
        let cell = (site.sheet, site.cell);
        // A text has no number format, whatever the cells it comes from have.
        let code = (!matches!(value, Value::Text(_))).then(|| {
            self.deduction
                .borrow_mut()
                .of(expression, choices, site, self.sheets, &|sheet, pos| {
                    self.format_now(sheet, pos)
                })
        });
        let code = code.flatten();
        // A format that the cell holds already is left as it is.
        let held = &self.workbook.cell_style_of(cell.0, cell.1).number_format;
        if &**held == code.as_deref().unwrap_or("General") {
            // An earlier round of a loop may have given another.
            self.formats.borrow_mut().remove(&cell);
        } else {
            self.formats.borrow_mut().insert(cell, code);
        }
    }

    /// The number format of the cell at `pos`, with what this calculation gave it.
    fn format_now(&self, sheet: usize, pos: CellPos) -> Arc<str> {
        match self.formats.borrow().get(&(sheet, pos)) {
            Some(Some(code)) => Arc::clone(code),
            Some(None) => Arc::clone(&self.general),
            None => Arc::clone(&self.workbook.cell_style_of(sheet, pos).number_format),
        }
    }

    /// The values of a formula, one for each of its cells; `None` when its text is not read.
    fn calculate(&self, id: usize) -> Option<Slot> {
        let entry = &self.graph.entries[id];
        let view = self.workbook.sheets().nth(entry.sheet())?;
        let formula = view.get(entry.pos)?.formula?;
        let Some(expression) =
            self.reader
                .borrow_mut()
                .read(&view, entry.sheet(), entry.pos, formula)
        else {
            return self
                .reader
                .borrow()
                .unreadable_error(&view, formula)
                .map(|text| Slot::One(Value::Error(sheetrs_core::ErrorKind::from_text(text))));
        };
        let compiled = compile(&expression, self.sheets, entry.sheet());
        let site = Site {
            workbook: self.workbook,
            sheet: entry.sheet(),
            cell: entry.pos,
            now: self.now,
            resolver: Some(self),
        };
        let extent = self.graph.array_extent(id);
        let Some((first, last)) = extent else {
            return Some(Slot::One(self.single_value(&compiled, &expression, &site)));
        };
        let array = compiled.evaluate_array(&site);
        let index = self.spill_index(entry.sheet())?;
        // A dynamic array that reads its own cells and gets only the circular error is that error in its cell.
        if array.values.len() > 1
            && index.is_dynamic(entry.pos)
            && array.values.iter().all(|value| *value == circular())
        {
            self.spills.borrow_mut().insert(id, (1, 1));
            return Some(Slot::One(circular()));
        }
        let columns = array.columns.max(1);
        let rows = array.values.len() / columns;
        // A formula that the file marks as dynamic spills a result of several items over the cells
        // next to it, and is the area of its result. Once it spilled, and while its area holds only
        // the cells that the spill filled, it is calculated over that area as any array is.
        let (first, last) = if index.is_dynamic(entry.pos) {
            // After an edit a frozen array is calculated in its first cell only.
            if self.edited.is_some_and(|touched| !touched[id])
                && view.frozen_spills().contains(&entry.pos)
            {
                let first = array.values.first().cloned().unwrap_or(Value::Empty);
                return Some(Slot::One(self.round_result(
                    entry.sheet(),
                    entry.pos,
                    first,
                )));
            }
            if let Some(held) = Self::find_held_spill(&view, &index, entry.pos) {
                let (rows, columns) = (held.row - entry.pos.row + 1, held.col - entry.pos.col + 1);
                self.spills.borrow_mut().insert(
                    id,
                    (
                        usize::try_from(rows).unwrap_or(1),
                        usize::try_from(columns).unwrap_or(1),
                    ),
                );
                (entry.pos, held)
            } else {
                let spills = array.values.len() > 1;
                if spills && self.spill_blocked(id, rows, columns) {
                    self.spills.borrow_mut().insert(id, (1, 1));
                    return Some(Slot::One(Value::Error(sheetrs_core::ErrorKind::Other(
                        SPILL_ERROR.into(),
                    ))));
                }
                let (rows, columns) = if spills { (rows, columns) } else { (1, 1) };
                self.spills.borrow_mut().insert(id, (rows, columns));
                // The area of a result of more cells than the store holds is refused when the results are
                // stored ([`sheetrs_core::LimitError::ArrayCells`]), so its cells are not made.
                if u64::try_from(rows * columns)
                    .map_or(true, |cells| cells > sheetrs_core::max_array_cells())
                {
                    let first = array.values.first().cloned().unwrap_or(Value::Empty);
                    return Some(Slot::One(first));
                }
                (
                    entry.pos,
                    CellPos {
                        row: entry.pos.row + u32::try_from(rows - 1).unwrap_or(0),
                        col: entry.pos.col + u32::try_from(columns - 1).unwrap_or(0),
                    },
                )
            }
        } else {
            (first, last)
        };
        Some(self.fill_area(entry, (first, last), &array, (rows, columns)))
    }

    /// The values of the cells from `first` to `last` of the array of formula `entry`, whose result is `array` of
    /// `rows` and `columns`.
    fn fill_area(
        &self,
        entry: &Entry,
        (first, last): (CellPos, CellPos),
        array: &sheetrs_formula::Array,
        (rows, columns): (usize, usize),
    ) -> Slot {
        let width = usize::try_from(last.col - first.col + 1).unwrap_or(usize::MAX);
        let count = width * usize::try_from(last.row - first.row + 1).unwrap_or(usize::MAX);
        Slot::of(
            (0..count)
                .map(|at| {
                    let (row, column) = (at / width, at % width);
                    let value = if array.values.len() == 1 {
                        array.values[0].clone()
                    } else {
                        // A result of one row or one column is repeated over the rows or the
                        // columns of the area; any other cell it does not reach is `#N/A`.
                        let (source_row, source_column) = (
                            if rows == 1 { 0 } else { row },
                            if columns == 1 { 0 } else { column },
                        );
                        if source_row < rows && source_column < columns {
                            array.values[source_row * columns + source_column].clone()
                        } else {
                            Value::Error(sheetrs_core::ErrorKind::Na)
                        }
                    };
                    // An empty cell of an array of several items is an empty result; an array of
                    // one item is not measured and keeps what the evaluation gave.
                    let value = if array.values.len() > 1 && value == Value::Empty {
                        Value::EmptyResult
                    } else {
                        value
                    };
                    let pos = CellPos {
                        row: first.row + u32::try_from(row).unwrap_or(0),
                        col: first.col + u32::try_from(column).unwrap_or(0),
                    };
                    self.round_result(entry.sheet(), pos, value)
                })
                .collect(),
        )
    }
}

impl<'a> Resolution<'a> {
    /// The areas and spills of the dynamic arrays of `sheet`.
    fn spill_index(&self, sheet: usize) -> Option<Rc<SpillIndex<'a>>> {
        if let Some(found) = self.spill_indexes.borrow().get(&sheet) {
            return Some(Rc::clone(found));
        }
        let view = self.workbook.sheets().nth(sheet)?;
        let index = Rc::new(SpillIndex::of(&view));
        self.spill_indexes
            .borrow_mut()
            .insert(sheet, Rc::clone(&index));
        Some(index)
    }

    /// The last cell of the area that the spill of the dynamic array at `first` holds, when the area
    /// is more than the cell of the formula and every other cell of it still holds the text that
    /// the spill filled it with.
    fn find_held_spill(
        view: &sheetrs_core::SheetView<'_>,
        index: &SpillIndex<'_>,
        first: CellPos,
    ) -> Option<CellPos> {
        let last = index.last_of(first)?;
        if last == first {
            return None;
        }
        let formula = view.get(first)?.formula?;
        let whole = (first.col..=last.col).all(|col| {
            (first.row..=last.row).all(|row| {
                let pos = CellPos { row, col };
                pos == first
                    || view
                        .get(pos)
                        .is_some_and(|cell| cell.formula == Some(formula))
            })
        });
        whole.then_some(last)
    }

    /// Whether the rectangle that a dynamic array of `rows` and `columns` would spill over passes the last
    /// row or column of the sheet, or one of its cells other than the cell of the formula holds a value or
    /// a formula. The cells that the spill of a dynamic array holds, its own from the last calculation
    /// or another's, hold the formula of that array and do not count.
    fn spill_blocked(&self, id: usize, rows: usize, columns: usize) -> bool {
        let entry = &self.graph.entries[id];
        let Some(view) = self.workbook.sheets().nth(entry.sheet()) else {
            return false;
        };
        let rows = u32::try_from(rows).unwrap_or(u32::MAX);
        let columns = u32::try_from(columns).unwrap_or(u32::MAX);
        // A result that passes the last row or the last column of the sheet has no room to spill.
        if entry.pos.row.saturating_add(rows) > sheetrs_core::MAX_ROWS
            || entry.pos.col.saturating_add(columns) > sheetrs_core::MAX_COLS
        {
            return true;
        }
        let index = self.spill_index(entry.sheet());
        let spilled = |pos: CellPos, formula: sheetrs_core::FormulaRef<'_>| {
            index
                .as_ref()
                .is_some_and(|index| index.is_spilled(pos, formula))
        };
        (0..rows).any(|row| {
            (0..columns).any(|column| {
                let pos = CellPos {
                    row: entry.pos.row.saturating_add(row),
                    col: entry.pos.col.saturating_add(column),
                };
                pos != entry.pos
                    && view.get(pos).is_some_and(|cell| match cell.formula {
                        Some(formula) => !spilled(pos, formula),
                        None => cell.value != ValueRef::Empty,
                    })
            })
        })
    }

    /// The number that the cell at `pos` shows when the document calculates with precision as shown, and
    /// `value` otherwise.
    fn round_result(&self, sheet: usize, pos: CellPos, value: Value) -> Value {
        match value {
            Value::Number(number) if self.workbook.config().precision_as_shown => Value::Number(
                sheetrs_formula::round_as_shown(&self.format_now(sheet, pos), number),
            ),
            other => other,
        }
    }

    /// What a formula of a loop that has no result yet is read as: 0 when the loop was never calculated,
    /// and the number its cell holds otherwise.
    fn read_unsettled(&self, id: usize, sheet: usize, pos: CellPos) -> Value {
        let held = (self.hard && !self.graph.entries[id].stale)
            .then(|| {
                self.workbook
                    .sheets()
                    .nth(sheet)
                    .and_then(|view| view.get(pos))
                    .and_then(|cell| match cell.value {
                        ValueRef::Number(number) => Some(number),
                        _ => None,
                    })
            })
            .flatten();
        Value::Number(held.unwrap_or(0.0))
    }

    /// Whether the formula being calculated is the dynamic array `id`, which reads the cells of its own
    /// spill and finds there what they held before, where any other formula that reads itself is a loop.
    fn reads_its_own_spill(&self, id: usize) -> bool {
        let entry = &self.graph.entries[id];
        self.stack.borrow().last() == Some(&id)
            && self
                .spill_index(entry.sheet())
                .is_some_and(|index| index.is_dynamic(entry.pos))
    }

    /// The cells that formula `id` fills in this calculation: its own, or those of its array, which for a dynamic array
    /// are the ones of its spill (see [`Resolution::find_extent`]).
    fn cells_filled_by(&self, id: usize) -> Vec<CellPos> {
        match self.find_extent(id) {
            None => vec![self.graph.entries[id].pos],
            Some((first, last)) => (first.row..=last.row)
                .flat_map(|row| (first.col..=last.col).map(move |col| CellPos { row, col }))
                .collect(),
        }
    }

    /// The first and the last cell of the array that formula `id` fills in this calculation: the area of
    /// the spill that a dynamic array has now, or what the graph holds.
    fn find_extent(&self, id: usize) -> Option<(CellPos, CellPos)> {
        let spill = self.spills.borrow().get(&id).copied();
        match spill {
            Some((rows, columns)) => {
                let first = self.graph.entries[id].pos;
                Some((
                    first,
                    CellPos {
                        row: first.row + u32::try_from(rows - 1).unwrap_or(0),
                        col: first.col + u32::try_from(columns - 1).unwrap_or(0),
                    },
                ))
            }
            None => self.graph.array_extent(id),
        }
    }
}

impl Resolver for Resolution<'_> {
    fn clock(&self) -> Option<Rc<dyn Fn() -> f64>> {
        self.live.clone()
    }

    fn table_operation(
        &self,
        formula: sheetrs_formula::Place,
        pairs: &[sheetrs_formula::Replacement],
    ) -> Option<Value> {
        Some(table::Table::new(self, pairs).target(formula))
    }

    fn resolve(&self, sheet: usize, pos: CellPos) -> Option<Value> {
        let id = self.graph.find(sheet, pos)?;
        if !self.due[id] {
            return None;
        }
        self.ensure(id);
        let results = self.results.borrow();
        let Some(values) = results[id].as_slice() else {
            // It is being calculated, or its text is not read; in a loop that is iterated its first
            // value is 0. A dynamic array that reads its own cells finds the circular error there, which
            // each function takes as it takes any error (`COUNT` leaves it out).
            return (self.states.borrow()[id] == State::Calculating).then(|| {
                if self.reads_its_own_spill(id) {
                    circular()
                } else if self.workbook.config().iteration.enabled {
                    self.read_unsettled(id, sheet, pos)
                } else {
                    circular()
                }
            });
        };
        let at = match self.find_extent(id) {
            None => 0,
            Some((first, last)) => {
                if pos.row > last.row || pos.col > last.col {
                    return None;
                }
                let width = usize::try_from(last.col - first.col + 1).ok()?;
                let row = usize::try_from(pos.row.checked_sub(first.row)?).ok()?;
                let column = usize::try_from(pos.col.checked_sub(first.col)?).ok()?;
                row * width + column
            }
        };
        values.get(at).cloned()
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, Formula, NamedExpression, SharedMember};

    use super::*;

    /// A reader reads each text as a fresh parse does while it looks for shapes, while it does not
    /// and when it looks for them again.
    #[test]
    fn a_reader_that_skips_shapes_reads_what_a_parse_reads() {
        let workbook = Workbook::default();
        let context = Context::default();
        let mut reader = Reader::new(&workbook, context);
        let mut skipped = false;
        for row in 0..SHAPES_SAMPLED + SHAPES_SKIPPED + 3 {
            let body = format!("A{}+{row}", row + 1);
            let pos = CellPos { row, col: 1 };
            let read = reader.parse_once(&body, pos);
            skipped |= reader.unshaped > 0;
            assert_eq!(
                read,
                Reader::parse_loaded(&workbook, reader.dialect, context, &body)
            );
        }
        assert!(skipped);
        // The shape of the formula that ended the first sample, and those of the three after the skip.
        assert_eq!((reader.unshaped, reader.shapes.len()), (0, 4));
    }

    #[test]
    fn the_extents_of_arrays_survive_the_frozen_form() {
        let mut workbook = Workbook::new();
        let mut builder = workbook.sheet_builder("S");
        builder
            .fill_array(
                CellPos { row: 0, col: 0 },
                CellPos { row: 2, col: 0 },
                "ROW(1:3)",
            )
            .expect("the array fits");
        let cell = Cell {
            value: Value::Number(1.0),
            formula: Some(Formula::Text("A1".to_owned())),
            stale: false,
        };
        builder
            .set(CellPos { row: 0, col: 1 }, &cell)
            .expect("one cell fits");
        builder.finish();
        let graph = Graph::of(&workbook);
        assert_eq!(graph.array_extents.len(), 1);
        let read = Graph::from_bytes(&graph.to_bytes(), 1).expect("the bytes read back");
        assert_eq!(read.array_extents, graph.array_extents);
    }

    /// A count of shared groups past the ones a reader keeps, so that it empties its cache at least once.
    fn shared_groups() -> u32 {
        u32::try_from(GROUPS_KEPT).expect("a small number") + 76
    }

    /// A sheet of `shared_groups()` groups, each an anchor that reads the cell below it and a member that
    /// reads the cell below its own.
    fn workbook_of_shared_groups() -> Workbook {
        let groups = shared_groups();
        let mut workbook = Workbook::new();
        let mut builder = workbook.sheet_builder("S");
        for group in 0..groups {
            let anchor = CellPos {
                row: 2 * group,
                col: 0,
            };
            let text = format!("B{}", 2 * group + 1);
            builder
                .load_view(
                    anchor,
                    &ValueRef::Number(0.0),
                    Some(FormulaRef::Text(&text)),
                    false,
                    Some(SharedMember {
                        group,
                        anchor_covers_itself: Some(true),
                    }),
                )
                .expect("the anchor fits");
            builder.set_shared_anchor(group, anchor);
            builder
                .load_view(
                    CellPos {
                        row: 2 * group + 1,
                        col: 0,
                    },
                    &ValueRef::Number(0.0),
                    Some(FormulaRef::Shared { index: group }),
                    false,
                    Some(SharedMember {
                        group,
                        anchor_covers_itself: None,
                    }),
                )
                .expect("the member fits");
        }
        builder.finish_loaded();
        workbook
    }

    #[test]
    fn a_shared_member_reads_the_cell_below_its_anchors() {
        let workbook = workbook_of_shared_groups();
        let graph = Graph::of(&workbook);
        for group in 0..shared_groups() {
            let row = 2 * group + 1;
            assert_eq!(
                graph.readers_of(0, (row, row), (1, 1)),
                vec![(0, CellPos { row, col: 0 })],
                "the member of group {group} reads the cell below its anchor's"
            );
        }
    }

    #[test]
    fn a_reader_reads_every_member_of_more_groups_than_its_limit() {
        let workbook = workbook_of_shared_groups();
        let view = workbook.sheet("S").expect("the sheet");
        let mut reader = Reader::new(
            &workbook,
            Context {
                names: &[],
                sheets: Some(&["S"]),
            },
        );
        for group in 0..shared_groups() {
            let member = CellPos {
                row: 2 * group + 1,
                col: 0,
            };
            assert!(
                reader
                    .read(&view, 0, member, FormulaRef::Shared { index: group })
                    .is_some(),
                "group {group}"
            );
        }
    }

    #[test]
    fn a_reader_keeps_no_more_groups_than_its_limit() {
        let workbook = workbook_of_shared_groups();
        let view = workbook.sheet("S").expect("the sheet");
        let mut reader = Reader::new(
            &workbook,
            Context {
                names: &[],
                sheets: Some(&["S"]),
            },
        );
        for group in 0..shared_groups() {
            let member = CellPos {
                row: 2 * group + 1,
                col: 0,
            };
            let _ = reader.read(&view, 0, member, FormulaRef::Shared { index: group });
            assert!(reader.groups.len() <= GROUPS_KEPT, "group {group}");
        }
    }

    fn workbook() -> Workbook {
        let mut workbook = Workbook::new();
        let cell = |value, formula: Option<&str>| Cell {
            value,
            formula: formula.map(|text| Formula::Text(text.to_owned())),
            stale: false,
        };
        let mut first = workbook.sheet_builder("S1");
        for row in 0..3 {
            first
                .set(
                    CellPos { row, col: 0 },
                    &cell(Value::Number(f64::from(row)), None),
                )
                .expect("a cell");
        }
        for (row, text) in [
            "SUM(A1:A3)",
            "ROW(A1)",
            "ROWS(A1:A2)+COLUMN(C3)",
            "tot+1",
            "S2!A1+S2!B2",
            "SUM(S1:S2!A1:A2)",
            "SUM(A:A)",
            "SUM(2:2)",
            "B1+LET(x,A2,x)",
            "ROW(tot)",
        ]
        .iter()
        .enumerate()
        {
            first
                .set(
                    CellPos {
                        row: u32::try_from(row).expect("small"),
                        col: 1,
                    },
                    &cell(Value::Number(0.0), Some(text)),
                )
                .expect("a cell");
        }
        first.finish();
        let mut second = workbook.sheet_builder("S2");
        second
            .set(
                CellPos { row: 0, col: 0 },
                &cell(Value::Number(1.0), Some("S1!B1")),
            )
            .expect("a cell");
        second.finish();
        workbook.define_name(NamedExpression {
            name: "tot".to_owned(),
            scope: None,
            expression: "S1!$A$1:$A$2".to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
        workbook
    }

    #[test]
    fn the_readers_of_a_rectangle_are_those_of_its_cells_one_by_one() {
        let workbook = workbook();
        let graph = Graph::of(&workbook);
        for sheet in 0..2 {
            for first_row in 0..11 {
                for last_row in first_row..11 {
                    for first_col in 0..3 {
                        for last_col in first_col..3 {
                            let (rows, columns) = ((first_row, last_row), (first_col, last_col));
                            let mut found = graph.readers_of(sheet, rows, columns);
                            found.sort_unstable();
                            found.dedup();
                            let mut expected = direct_readers(&workbook, sheet, rows, columns);
                            expected.sort_unstable();
                            expected.dedup();
                            assert_eq!(found, expected, "{sheet} {rows:?} {columns:?}");
                        }
                    }
                }
            }
        }
    }

    #[test]
    fn a_refresh_of_a_graph_that_has_not_changed_is_a_success() {
        let workbook = workbook();
        let mut graph = Graph::of(&workbook);
        assert!(graph.refresh(&workbook));
    }

    #[test]
    fn a_refresh_of_a_graph_that_has_not_changed_keeps_every_formula_live() {
        let workbook = workbook();
        let mut graph = Graph::of(&workbook);
        let _ = graph.refresh(&workbook);
        assert_eq!(
            graph.entries.iter().filter(|entry| entry.live()).count(),
            11
        );
    }

    /// The workbook with the formula of B1 cleared and the one of B9 stale, and the graph refreshed to it.
    fn refreshed_after_a_clearing_and_a_stale_mark() -> (Graph, Graph) {
        let mut workbook = workbook();
        let mut graph = Graph::of(&workbook);
        workbook
            .clear_formula(0, CellPos { row: 0, col: 1 })
            .expect("a formula");
        workbook
            .mark_formula_stale(0, CellPos { row: 8, col: 1 })
            .expect("a formula");
        assert!(graph.refresh(&workbook));
        (graph, Graph::of(&workbook))
    }

    #[test]
    fn a_refresh_drops_the_formula_that_was_cleared() {
        let (graph, _) = refreshed_after_a_clearing_and_a_stale_mark();
        assert_eq!(
            graph.entries.iter().filter(|entry| entry.live()).count(),
            10
        );
    }

    #[test]
    fn a_refresh_makes_due_the_formulas_that_a_new_graph_makes_due() {
        let (graph, fresh) = refreshed_after_a_clearing_and_a_stale_mark();
        assert_eq!(
            graph.due().iter().filter(|due| **due).count(),
            fresh.due().iter().filter(|due| **due).count()
        );
    }

    #[test]
    fn a_refresh_finds_the_readers_that_a_new_graph_finds() {
        let (graph, fresh) = refreshed_after_a_clearing_and_a_stale_mark();
        for (rows, columns) in [((0, 0), (0, 0)), ((0, 2), (0, 0)), ((0, 9), (0, 2))] {
            let mut kept = graph.readers_of(0, rows, columns);
            kept.sort_unstable();
            let mut read = fresh.readers_of(0, rows, columns);
            read.sort_unstable();
            assert_eq!(kept, read);
        }
    }

    impl Graph {
        /// The formulas that are due, found by walking from each formula to the formulas that it reads, one
        /// by one: what `due` finds through the rectangles.
        fn due_by_formulas(&self) -> Vec<bool> {
            struct Visit {
                id: usize,
                cursor: Cursor,
                low: usize,
                /// Whether a formula it read, other than itself, is one that reaches its readers, or
                /// it reads itself.
                reads_dirty: bool,
            }
            let count = self.entries.len();
            let unvisited = usize::MAX;
            let mut number = vec![unvisited; count];
            let mut done = vec![false; count];
            let mut due = vec![false; count];
            let mut dirty = vec![false; count];
            let mut counter = 0;
            let mut open: Vec<usize> = Vec::new();
            for start in 0..count {
                if number[start] != unvisited || !self.entries[start].live() {
                    continue;
                }
                number[start] = counter;
                counter += 1;
                open.push(start);
                let mut stack = vec![Visit {
                    id: start,
                    cursor: self.cursor(start),
                    low: number[start],
                    reads_dirty: false,
                }];
                while let Some(top) = stack.last_mut() {
                    let read = self.next_read(&mut top.cursor);
                    if let Some(read) = read {
                        if read == top.id {
                            top.reads_dirty = true;
                        } else if number[read] == unvisited {
                            number[read] = counter;
                            counter += 1;
                            open.push(read);
                            stack.push(Visit {
                                id: read,
                                cursor: self.cursor(read),
                                low: number[read],
                                reads_dirty: false,
                            });
                        } else if done[read] {
                            top.reads_dirty |= dirty[read];
                        } else {
                            top.low = top.low.min(number[read]);
                        }
                        continue;
                    }
                    let Some(finished) = stack.pop() else { break };
                    if let Some(parent) = stack.last_mut() {
                        parent.low = parent.low.min(finished.low);
                    }
                    if finished.low != number[finished.id] {
                        continue;
                    }
                    // `finished` leads a group of formulas that read each other.
                    let first = open
                        .iter()
                        .rposition(|member| *member == finished.id)
                        .unwrap_or(0);
                    let group: Vec<usize> = open.split_off(first);
                    // The formulas that read each other reach their readers like the volatile ones.
                    let is_dirty = if let [member] = group.as_slice() {
                        let entry = &self.entries[*member];
                        entry.flagged || entry.volatile || finished.reads_dirty
                    } else {
                        true
                    };
                    let is_stale = group.iter().any(|member| self.entries[*member].stale);
                    let is_due = is_dirty || is_stale;
                    for member in group {
                        done[member] = true;
                        dirty[member] = is_dirty;
                        due[member] = is_due;
                    }
                    // The formula that read this group learns whether it reaches its readers.
                    if let Some(parent) = stack.last_mut() {
                        parent.reads_dirty |= is_dirty;
                    }
                }
            }
            due
        }
    }

    /// A workbook of formulas that read each other in the ways the walk has to tell: chains, ranges
    /// that many formulas read, a formula that reads itself, two that read each other, a volatile one
    /// and stale cells.
    fn crowded() -> Workbook {
        let mut workbook = Workbook::new();
        let cell = |value, formula: Option<String>, stale| Cell {
            value,
            formula: formula.map(Formula::Text),
            stale,
        };
        let mut first = workbook.sheet_builder("S1");
        for row in 0..300_u32 {
            let at = |col| CellPos { row, col };
            first
                .set(at(0), &cell(Value::Number(f64::from(row)), None, false))
                .expect("a cell");
            let rows = row + 1;
            for (col, text, stale) in [
                (1, format!("A{rows}*2"), row % 17 == 0),
                (2, format!("SUM(B1:B{rows})"), false),
                (3, format!("SUM($B$1:$B$300)+C{rows}"), row % 41 == 0),
                (4, format!("IF(A{rows}>5,E{},1)", row.max(1)), false),
            ] {
                first
                    .set(at(col), &cell(Value::Number(0.0), Some(text), stale))
                    .expect("a formula");
            }
        }
        for (col, row, text) in [
            (6, 0, "H1+1"),
            (7, 0, "G1"),
            (8, 0, "NOW()"),
            (9, 0, "SUM(I1:I2)"),
        ] {
            first
                .set(
                    CellPos { row, col },
                    &cell(Value::Number(0.0), Some(text.to_owned()), false),
                )
                .expect("a formula");
        }
        first.finish();
        let mut second = workbook.sheet_builder("S2");
        for row in 0..50_u32 {
            second
                .set(
                    CellPos { row, col: 0 },
                    &cell(
                        Value::Number(0.0),
                        Some(format!("SUM(S1!B1:B{})", row + 1)),
                        false,
                    ),
                )
                .expect("a formula");
        }
        second.finish();
        workbook
    }

    #[test]
    fn the_walk_over_rectangles_finds_what_the_walk_over_formulas_finds() {
        let graph = Graph::of(&crowded());
        assert_eq!(graph.due(), graph.due_by_formulas());
    }

    /// Flagged formulas, and formulas whose cell no longer holds one, reach their readers or not as before.
    #[test]
    fn the_walks_agree_for_flagged_formulas_and_for_cells_that_no_longer_hold_one() {
        let mut graph = Graph::of(&crowded());
        for id in (0..graph.entries.len()).step_by(37) {
            graph.entries[id].flagged = true;
        }
        for id in (5..graph.entries.len()).step_by(101) {
            graph.entries[id].holds = Holds::Value;
        }
        assert_eq!(graph.due(), graph.due_by_formulas());
        assert!(graph.due().iter().any(|due| *due));
        assert!(graph.due().iter().any(|due| !*due));
    }

    // A target without threads cannot start the second one.
    #[cfg(not(target_family = "wasm"))]
    // A target without threads cannot start the second one.
    #[cfg(not(target_family = "wasm"))]
    fn graphs_of_one_and_of_two_threads() -> (Graph, Graph) {
        let workbook = crowded();
        (
            Graph::build(&workbook, Some(1)),
            Graph::build(&workbook, Some(2)),
        )
    }

    // A target without threads cannot start the second one.
    #[cfg(not(target_family = "wasm"))]
    #[test]
    fn the_threads_that_read_the_formulas_do_not_change_the_entries() {
        let (one, two) = graphs_of_one_and_of_two_threads();
        let shape = |graph: &Graph| {
            graph
                .entries
                .iter()
                .map(|entry| {
                    (
                        entry.sheet,
                        entry.pos,
                        entry.precedents,
                        entry.stale,
                        entry.flagged,
                        entry.volatile,
                    )
                })
                .collect::<Vec<_>>()
        };
        assert_eq!(shape(&one), shape(&two));
    }

    // A target without threads cannot start the second one.
    #[cfg(not(target_family = "wasm"))]
    #[test]
    fn the_threads_that_read_the_formulas_do_not_change_the_areas() {
        let (one, two) = graphs_of_one_and_of_two_threads();
        assert_eq!(one.areas, two.areas);
    }

    // A target without threads cannot start the second one.
    #[cfg(not(target_family = "wasm"))]
    #[test]
    fn the_threads_that_read_the_formulas_do_not_change_the_ids_of_the_areas() {
        let (one, two) = graphs_of_one_and_of_two_threads();
        assert_eq!(one.area_ids, two.area_ids);
    }

    // A target without threads cannot start the second one.
    #[cfg(not(target_family = "wasm"))]
    #[test]
    fn the_threads_that_read_the_formulas_do_not_change_the_index() {
        let (one, two) = graphs_of_one_and_of_two_threads();
        assert_eq!(one.index, two.index);
    }

    // A target without threads cannot start the second one.
    #[cfg(not(target_family = "wasm"))]
    #[test]
    fn the_threads_that_read_the_formulas_do_not_change_the_places() {
        let (one, two) = graphs_of_one_and_of_two_threads();
        assert_eq!(one.places, two.places);
    }

    // A target without threads cannot start the second one.
    #[cfg(not(target_family = "wasm"))]
    #[test]
    fn the_threads_that_read_the_formulas_do_not_change_the_unreadable_texts() {
        let (one, two) = graphs_of_one_and_of_two_threads();
        assert_eq!(one.unreadable, two.unreadable);
    }

    // A target without threads cannot start the second one.
    #[cfg(not(target_family = "wasm"))]
    #[test]
    fn the_threads_that_read_the_formulas_do_not_change_the_formulas_that_are_due() {
        let (one, two) = graphs_of_one_and_of_two_threads();
        assert_eq!(one.due(), two.due());
    }
}
