//! The formulas of a workbook, the cells they read, and the calculation of those that are due.

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};

use sheetrs_core::{CellPos, FormulaRef, SheetView, Value, ValueRef, Workbook};
use sheetrs_formula::ast::Expr;
use sheetrs_formula::{
    Context, Defined, Resolved, Resolver, Site, compile, parse, parse_name, print, reads, shift,
};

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
}

/// What the results of some formulas depend on.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Cone {
    /// The rectangles of cells that the formulas read, directly or through other formulas.
    pub areas: Vec<Resolved>,
    /// Whether a formula depends on more than the values of those rectangles: it is volatile, its
    /// text is not read, or it calls a function that looks at where cells are or at the sheets of
    /// the workbook.
    pub opaque: bool,
    /// Whether a formula depends on which rows are hidden or filtered.
    pub reads_hidden: bool,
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

/// A formula, which is in one cell or in the cells of an array.
struct Entry {
    sheet: usize,
    pos: CellPos,
    /// The first and last cell of the array that the formula fills.
    extent: Option<(CellPos, CellPos)>,
    stale: bool,
    /// Whether an operation flagged it stale, so that the formulas that read it are due too, as
    /// when `LibreOffice` flags a formula and tells those that listen to it. A formula that is
    /// stale only because of what its file held when it was loaded does not.
    flagged: bool,
    /// Whether it calls a function that is calculated again on every load, which makes the
    /// formulas that read it due even when its result is the one it cached.
    volatile: bool,
    /// Where its precedents are among the rectangles of the graph.
    precedents: (usize, usize),
}

pub(crate) struct Graph {
    entries: Vec<Entry>,
    areas: Vec<Resolved>,
    /// The cells that hold a formula, as their keys and the formula they hold, in order.
    index: Vec<(u64, u32)>,
    unread: usize,
    /// The formulas whose text is not read, which have no precedents on the graph.
    unreadable: Vec<usize>,
    /// The formulas whose result depends on which rows are hidden by hand: they call `SUBTOTAL` or
    /// `AGGREGATE` in a way that leaves them out.
    hidden_rows: Vec<usize>,
    /// The formulas whose result depends on which rows a filter hides.
    filtered_rows: Vec<usize>,
}

/// The formulas of `workbook` that read a cell of the rectangle of `rows` and `columns` of the
/// sheet at `target`, found one formula at a time without keeping the dependencies.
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
    let mut reader = Reader::new(dialect(workbook), &owned);
    let defined: Vec<Defined> = workbook
        .names()
        .iter()
        .filter_map(|name| {
            Some(Defined {
                name: name.name.clone(),
                scope: name.scope,
                expression: parse_name(
                    &name.expression,
                    reader.dialect,
                    Context {
                        names: reader.names,
                    },
                )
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
            let mut touches = reads(&expression, &sheets, sheet, &defined)
                .areas
                .iter()
                .any(overlaps);
            // `LibreOffice` also tells the formulas that only use the place of a reference
            // (`ROW(A1)`, `ROWS(A1:B2)`), whose cells they do not read.
            sheetrs_formula::visit(&expression, &mut |kind| {
                if let sheetrs_formula::ast::Kind::Reference(reference) = kind
                    && let Some(resolved) = sheetrs_formula::resolve(reference, &sheets, sheet)
                {
                    touches |= overlaps(&resolved);
                }
            });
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

/// Reads the text of the formulas of a workbook.
struct Reader<'a> {
    dialect: sheetrs_formula::Dialect,
    names: &'a [&'a str],
    /// The formulas that the cells of a shared group take, before they are shifted, by group.
    groups: HashMap<(usize, u32), Option<Expr>>,
}

impl<'a> Reader<'a> {
    fn new(dialect: sheetrs_formula::Dialect, names: &'a [&'a str]) -> Self {
        Self {
            dialect,
            names,
            groups: HashMap::new(),
        }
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

    fn read(
        &mut self,
        view: &SheetView<'_>,
        sheet: usize,
        pos: CellPos,
        formula: FormulaRef<'_>,
    ) -> Option<Expr> {
        let context = Context { names: self.names };
        match formula {
            FormulaRef::Text(text) => parse(self.body(text)?, self.dialect, context).ok(),
            FormulaRef::Shared { index } => {
                let anchor = view.shared_anchor(index)?;
                let base = self.groups.entry((sheet, index)).or_insert_with(|| {
                    let FormulaRef::Text(text) = view.get(anchor)?.formula? else {
                        return None;
                    };
                    parse(Self::body_in(self.dialect, text)?, self.dialect, context).ok()
                });
                Some(shift(
                    base.as_ref()?,
                    i64::from(pos.row) - i64::from(anchor.row),
                    i64::from(pos.col) - i64::from(anchor.col),
                ))
            }
        }
    }
}

impl Graph {
    pub(crate) fn of(workbook: &Workbook) -> Self {
        let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
        let owned: Vec<&str> = workbook
            .names()
            .iter()
            .map(|name| name.name.as_str())
            .collect();
        let mut reader = Reader::new(dialect(workbook), &owned);
        let defined: Vec<Defined> = workbook
            .names()
            .iter()
            .filter_map(|name| {
                Some(Defined {
                    name: name.name.clone(),
                    scope: name.scope,
                    expression: parse_name(
                        &name.expression,
                        reader.dialect,
                        Context {
                            names: reader.names,
                        },
                    )
                    .ok()?,
                })
            })
            .collect();
        let mut graph = Self {
            entries: Vec::new(),
            areas: Vec::new(),
            index: Vec::new(),
            unread: 0,
            unreadable: Vec::new(),
            hidden_rows: Vec::new(),
            filtered_rows: Vec::new(),
        };
        for (sheet, view) in workbook.sheets().enumerate() {
            graph.add_sheet(&view, sheet, &sheets, &defined, &mut reader);
        }
        graph.index.sort_unstable();
        graph
    }

    fn add_sheet(
        &mut self,
        view: &SheetView<'_>,
        sheet: usize,
        sheets: &[&str],
        defined: &[Defined],
        reader: &mut Reader<'_>,
    ) {
        let members = view.array_members();
        let mut anchors: HashMap<CellPos, usize> = HashMap::new();
        let areas = view.array_areas();
        for (pos, cell) in view.cells_by_column() {
            let Some(formula) = cell.formula else {
                continue;
            };
            if members.contains(&pos) {
                continue;
            }
            let id = self.entries.len();
            let extent = areas.iter().copied().find(|(first, _)| *first == pos);
            let start = self.areas.len();
            let mut volatile = false;
            let mut hidden_rows = false;
            let mut filtered_rows = false;
            if let Some(expression) = reader.read(view, sheet, pos, formula) {
                let found = reads(&expression, sheets, sheet, defined);
                volatile = found.volatile;
                hidden_rows = found.hand_hidden;
                filtered_rows = found.filtered;
                self.areas.extend(found.areas);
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
                sheet,
                pos,
                extent,
                stale: cell.stale,
                flagged: cell.stale && !cell.from_load,
                volatile,
                precedents: (start, self.areas.len()),
            });
            let id32 = u32::try_from(id).unwrap_or(u32::MAX);
            self.index.push((key(sheet, pos.col, pos.row), id32));
            if extent.is_some() {
                anchors.insert(pos, id);
            }
        }
        for member in members {
            let Some((first, _)) = areas.iter().find(|(first, last)| {
                (first.row..=last.row).contains(&member.row)
                    && (first.col..=last.col).contains(&member.col)
            }) else {
                continue;
            };
            let Some(id) = anchors.get(first).copied() else {
                continue;
            };
            if let Some(cell) = view.get(member).filter(|cell| cell.stale) {
                self.entries[id].stale = true;
                self.entries[id].flagged |= !cell.from_load;
            }
            let id32 = u32::try_from(id).unwrap_or(u32::MAX);
            self.index.push((key(sheet, member.col, member.row), id32));
        }
    }

    /// The formula that holds the cell at `pos`.
    fn find(&self, sheet: usize, pos: CellPos) -> Option<usize> {
        let wanted = key(sheet, pos.col, pos.row);
        let at = self
            .index
            .binary_search_by_key(&wanted, |(found, _)| *found)
            .ok()?;
        usize::try_from(self.index[at].1).ok()
    }

    /// The formulas that hold a cell of the rectangle.
    fn inside(&self, area: &Resolved) -> impl Iterator<Item = u32> + '_ {
        let (rows, columns, sheets) = (area.rows, area.columns, area.sheets);
        (sheets.0..=sheets.1).flat_map(move |sheet| {
            (columns.0..=columns.1).flat_map(move |col| {
                let low = key(sheet, col, rows.0);
                let high = key(sheet, col, rows.1);
                let start = self.index.partition_point(|(found, _)| *found < low);
                let end = self.index.partition_point(|(found, _)| *found <= high);
                self.index[start..end].iter().map(|(_, id)| *id)
            })
        })
    }

    /// The formulas that a formula reads, each once.
    fn reads(&self, id: usize) -> Vec<usize> {
        let (start, end) = self.entries[id].precedents;
        let mut reads: Vec<usize> = self.areas[start..end]
            .iter()
            .flat_map(|area| self.inside(area))
            .filter_map(|read| usize::try_from(read).ok())
            .collect();
        reads.sort_unstable();
        reads.dedup();
        reads
    }

    /// What the results of the formulas in `rows` and `columns` of the sheet at `sheet` depend on,
    /// found by following the cells they read through the formulas that hold them.
    pub(crate) fn cone(
        &self,
        workbook: &Workbook,
        sheet: usize,
        rows: (u32, u32),
        columns: (u32, u32),
    ) -> Cone {
        let names: Vec<&str> = workbook
            .names()
            .iter()
            .map(|name| name.name.as_str())
            .collect();
        let positional_names: Vec<String> = workbook
            .names()
            .iter()
            .filter(|name| by_position(&name.expression))
            .map(|name| name.name.to_lowercase())
            .collect();
        let mut reader = Reader::new(dialect(workbook), &names);
        let hidden: HashSet<usize> = self
            .hidden_rows
            .iter()
            .chain(&self.filtered_rows)
            .copied()
            .collect();
        let unreadable: HashSet<usize> = self.unreadable.iter().copied().collect();
        let mut cone = Cone::default();
        let mut visited = vec![false; self.entries.len()];
        let mut open: Vec<usize> = self
            .inside(&Resolved {
                sheets: (sheet, sheet),
                rows,
                columns,
            })
            .filter_map(|id| usize::try_from(id).ok())
            .collect();
        while let Some(id) = open.pop() {
            if std::mem::replace(&mut visited[id], true) {
                continue;
            }
            let entry = &self.entries[id];
            cone.opaque |= unreadable.contains(&id) || entry.volatile;
            cone.reads_hidden |= hidden.contains(&id);
            if let Some(view) = workbook.sheets().nth(entry.sheet)
                && let Some(formula) = view.get(entry.pos).and_then(|cell| cell.formula)
                && let Some(expression) = reader.read(&view, entry.sheet, entry.pos, formula)
            {
                let text = print(&expression, sheetrs_formula::Dialect::Ooxml);
                cone.opaque |= by_position(&text)
                    || positional_names
                        .iter()
                        .any(|name| text.to_lowercase().contains(name.as_str()));
            }
            let (start, end) = entry.precedents;
            for area in &self.areas[start..end] {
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
    /// on which rows are hidden and those that read them, directly or through others.
    pub(crate) fn hidden_rows_dependents(&self) -> Vec<(usize, CellPos)> {
        self.dependents_of(&self.hidden_rows)
    }

    /// The formulas whose result changes when a filter hides or shows rows: those that depend on
    /// which rows are filtered and those that read them, directly or through others.
    pub(crate) fn filtered_rows_dependents(&self) -> Vec<(usize, CellPos)> {
        self.dependents_of(&self.filtered_rows)
    }

    /// The formulas `roots` and those that read them, directly or through others.
    fn dependents_of(&self, roots: &[usize]) -> Vec<(usize, CellPos)> {
        let mut reached = vec![false; self.entries.len()];
        if roots.is_empty() {
            return Vec::new();
        }
        let mut open = roots.to_vec();
        for id in &open {
            reached[*id] = true;
        }
        let mut readers: Vec<Vec<usize>> = vec![Vec::new(); self.entries.len()];
        for id in 0..self.entries.len() {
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
            .map(|(entry, _)| (entry.sheet, entry.pos))
            .collect()
    }

    /// The formulas that are due: the stale ones, the volatile ones, and those that read a
    /// volatile formula, a loop of formulas or a formula that an operation flagged stale, directly
    /// or not. A formula that is stale only because of what its file held when it loaded does
    /// not make its readers due. A group of formulas that read each other is due when any of them
    /// is.
    fn due(&self) -> Vec<bool> {
        struct Visit {
            id: usize,
            reads: Vec<usize>,
            next: usize,
            low: usize,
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
            if number[start] != unvisited {
                continue;
            }
            number[start] = counter;
            counter += 1;
            open.push(start);
            let mut stack = vec![Visit {
                id: start,
                reads: self.reads(start),
                next: 0,
                low: number[start],
            }];
            while let Some(top) = stack.last_mut() {
                if let Some(read) = top.reads.get(top.next).copied() {
                    top.next += 1;
                    if number[read] == unvisited {
                        number[read] = counter;
                        counter += 1;
                        open.push(read);
                        stack.push(Visit {
                            id: read,
                            reads: self.reads(read),
                            next: 0,
                            low: number[read],
                        });
                    } else if !done[read] {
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
                let member_reads: Vec<Vec<usize>> =
                    group.iter().map(|member| self.reads(*member)).collect();
                // The formulas that read each other reach their readers like the volatile ones.
                let is_dirty = group.len() > 1
                    || group.iter().any(|member| self.entries[*member].flagged)
                    || group.iter().zip(&member_reads).any(|(member, reads)| {
                        self.entries[*member].volatile
                            || reads.iter().any(|read| {
                                read == member || (!group.contains(read) && dirty[*read])
                            })
                    });
                let is_stale = group.iter().any(|member| self.entries[*member].stale);
                let is_due = is_dirty || is_stale;
                for member in group {
                    done[member] = true;
                    dirty[member] = is_dirty;
                    due[member] = is_due;
                }
            }
        }
        due
    }

    /// Calculates the formulas that are due, each when another reads it or in turn, and puts
    /// their results in the workbook.
    pub(crate) fn run(&self, workbook: &mut Workbook, options: Options) -> Result<Report, Error> {
        let due = if options.all {
            vec![true; self.entries.len()]
        } else {
            self.due()
        };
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
        let now = options.now.serial(source.date_system())?;
        // A chain of formulas that read each other is calculated one inside the other.
        let finished = std::thread::scope(|scope| -> Result<_, Error> {
            let handle = std::thread::Builder::new()
                .stack_size(CALCULATION_STACK)
                .spawn_scoped(scope, || {
                    let resolution = Resolution {
                        graph: self,
                        workbook: source,
                        sheets: &sheet_names,
                        now,
                        due: &due,
                        reader: RefCell::new(Reader::new(dialect(source), &name_refs)),
                        states: RefCell::new(vec![State::Waiting; self.entries.len()]),
                        results: RefCell::new(vec![None; self.entries.len()]),
                        looped: RefCell::new(vec![false; self.entries.len()]),
                        stack: RefCell::new(Vec::new()),
                        too_long: std::cell::Cell::new(false),
                        loops: RefCell::new(Vec::new()),
                        cycles: RefCell::new(std::collections::HashMap::new()),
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
                        )
                    })
                })
                .map_err(Error::Thread)?;
            match handle.join() {
                Ok(finished) => Ok(finished),
                Err(panic) => std::panic::resume_unwind(panic),
            }
        })?;
        let Some((results, looped, loops)) = finished else {
            return Err(Error::ChainTooLong);
        };
        let mut report = Report {
            formulas: self.entries.len(),
            stale: self.entries.iter().filter(|entry| entry.stale).count(),
            calculated: 0,
            circular: looped.iter().filter(|looped| **looped).count(),
            unread: self.unread,
            loops: loops
                .into_iter()
                .map(|ids| {
                    ids.into_iter()
                        .map(|id| (self.entries[id].sheet, self.entries[id].pos))
                        .collect()
                })
                .collect(),
            circular_at: looped
                .iter()
                .enumerate()
                .filter(|(_, looped)| **looped)
                .map(|(id, _)| (self.entries[id].sheet, self.entries[id].pos))
                .collect(),
        };
        for (id, values) in results.into_iter().enumerate() {
            let Some(values) = values else { continue };
            report.calculated += 1;
            let entry = &self.entries[id];
            for (pos, value) in cells_of(entry).into_iter().zip(values) {
                workbook.set_result(entry.sheet, pos, &value)?;
            }
        }
        Ok(report)
    }
}

/// How much stack the calculation has: a formula that reads another is calculated inside it.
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

/// The most formulas that read each other in a row that the calculation follows, which fit the
/// stack with room, and more than the rows of a column.
const LONGEST_CHAIN: usize = 1_100_000;

/// The cells a formula fills: its own, or those of its array.
fn cells_of(entry: &Entry) -> Vec<CellPos> {
    match entry.extent {
        None => vec![entry.pos],
        Some((first, last)) => (first.row..=last.row)
            .flat_map(|row| (first.col..=last.col).map(move |col| CellPos { row, col }))
            .collect(),
    }
}

#[derive(Clone, Copy, PartialEq)]
enum State {
    Waiting,
    Calculating,
    Done,
}

/// The calculation in progress: what each formula that is due has given, and the formulas being
/// calculated, which is how a formula that reads itself is found.
struct Resolution<'a> {
    graph: &'a Graph,
    workbook: &'a Workbook,
    sheets: &'a [&'a str],
    /// The moment of the calculation as a serial date of the date system of the workbook.
    now: f64,
    due: &'a [bool],
    reader: RefCell<Reader<'a>>,
    states: RefCell<Vec<State>>,
    results: RefCell<Vec<Option<Vec<Value>>>>,
    looped: RefCell<Vec<bool>>,
    stack: RefCell<Vec<usize>>,
    /// Whether a chain of formulas was longer than the calculation follows.
    too_long: std::cell::Cell<bool>,
    /// The first loops found, as the formulas on the stack from the one that is read again.
    loops: RefCell<Vec<Vec<usize>>>,
    /// With iteration on, the formulas that make each loop, by the one that is read again, in the
    /// order they were opened.
    cycles: RefCell<std::collections::HashMap<usize, Vec<usize>>>,
}

impl std::fmt::Debug for Resolution<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("Resolution")
    }
}

impl Resolution<'_> {
    /// Calculates a formula that is due, unless it is being calculated or already was.
    fn ensure(&self, id: usize) {
        match self.states.borrow()[id] {
            State::Done => return,
            State::Calculating => {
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
            State::Waiting => {}
        }
        if self.stack.borrow().len() >= LONGEST_CHAIN {
            self.too_long.set(true);
            return;
        }
        self.states.borrow_mut()[id] = State::Calculating;
        self.stack.borrow_mut().push(id);
        let entry = &self.graph.entries[id];
        let calculated = self.calculate(entry);
        self.stack.borrow_mut().pop();
        let mut values = calculated.unwrap_or_default();
        if self.looped.borrow()[id] {
            values = vec![circular(); cells_of(entry).len()];
        }
        self.results.borrow_mut()[id] = if values.is_empty() {
            None
        } else {
            Some(values)
        };
        self.states.borrow_mut()[id] = State::Done;
        let members = self.cycles.borrow_mut().remove(&id);
        if let Some(mut members) = members {
            // The loop is iterated in the order of its formulas in the sheet.
            members.sort_unstable();
            self.iterate(&members);
        }
    }

    /// Calculates the formulas of a loop again and again, each from the values the others have,
    /// until each one changed by less than the minimum change the last time it was calculated, as
    /// `LibreOffice` does when iteration is on: the first calculation reads the formulas of the
    /// loop as 0, a formula is calculated at least three times, and a loop that is not under the
    /// minimum change after the most steps (one more calculation than steps) is `Err:523`.
    fn iterate(&self, members: &[usize]) {
        let settings = self.workbook.config().iteration;
        let steps = usize::from(settings.steps);
        let zeros =
            |member: &usize| vec![Value::Number(0.0); cells_of(&self.graph.entries[*member]).len()];
        let mut previous: Vec<Vec<Value>> = members.iter().map(zeros).collect();
        let mut small: Vec<bool> = members
            .iter()
            .enumerate()
            .map(|(at, member)| {
                let now = self.results.borrow()[*member].clone().unwrap_or_default();
                change(&previous[at..=at], &[now]) <= settings.minimum_change
            })
            .collect();
        previous = members
            .iter()
            .map(|member| self.results.borrow()[*member].clone().unwrap_or_default())
            .collect();
        let mut calculations = 1_usize;
        loop {
            for (at, member) in members.iter().enumerate() {
                let values = self
                    .calculate(&self.graph.entries[*member])
                    .unwrap_or_default();
                small[at] = change(&previous[at..=at], std::slice::from_ref(&values))
                    <= settings.minimum_change;
                previous[at].clone_from(&values);
                self.results.borrow_mut()[*member] = (!values.is_empty()).then_some(values);
                if calculations >= 2 && small.iter().all(|small| *small) {
                    return;
                }
            }
            calculations += 1;
            if calculations > steps {
                if !small.iter().all(|small| *small) {
                    for member in members {
                        let cells = cells_of(&self.graph.entries[*member]).len();
                        self.results.borrow_mut()[*member] = Some(vec![not_converged(); cells]);
                        self.looped.borrow_mut()[*member] = true;
                    }
                }
                return;
            }
        }
    }

    /// The values of a formula, one for each of its cells; `None` when its text is not read.
    fn calculate(&self, entry: &Entry) -> Option<Vec<Value>> {
        let view = self.workbook.sheets().nth(entry.sheet)?;
        let formula = view.get(entry.pos)?.formula?;
        let expression = self
            .reader
            .borrow_mut()
            .read(&view, entry.sheet, entry.pos, formula)?;
        let compiled = compile(&expression, self.sheets, entry.sheet);
        let site = Site {
            workbook: self.workbook,
            sheet: entry.sheet,
            cell: entry.pos,
            now: self.now,
            resolver: Some(self),
        };
        let Some((first, last)) = entry.extent else {
            return Some(vec![match compiled.evaluate_unfilled(&site) {
                Value::Empty => Value::EmptyResult,
                value => value,
            }]);
        };
        let array = compiled.evaluate_array(&site);
        let columns = array.columns.max(1);
        let rows = array.values.len() / columns;
        // A formula of one cell that the file marks as dynamic spills a result of several items over
        // the cells next to it.
        let dynamic = entry.extent.is_some_and(|(first, last)| {
            first == last && view.dynamic_arrays().contains(&entry.pos)
        });
        if dynamic && array.values.len() > 1 && self.spill_blocked(entry, rows, columns) {
            return Some(vec![Value::Error(sheetrs_core::ErrorKind::Other(
                SPILL_ERROR.into(),
            ))]);
        }
        let width = usize::try_from(last.col - first.col + 1).unwrap_or(usize::MAX);
        let count = cells_of(entry).len();
        Some(
            (0..count)
                .map(|at| {
                    let (row, column) = (at / width, at % width);
                    let value = if array.values.len() == 1 {
                        array.values[0].clone()
                    } else if row < rows && column < columns {
                        array.values[row * columns + column].clone()
                    } else {
                        Value::Error(sheetrs_core::ErrorKind::Na)
                    };
                    // An empty cell of an array of several items is an empty result; an array of
                    // one item is not measured and keeps what the evaluation gave.
                    if array.values.len() > 1 && value == Value::Empty {
                        Value::EmptyResult
                    } else {
                        value
                    }
                })
                .collect(),
        )
    }
}

impl Resolution<'_> {
    /// Whether a cell of the rectangle that a dynamic array of `rows` and `columns` would spill
    /// over, other than the cell of the formula, holds a value or a formula.
    fn spill_blocked(&self, entry: &Entry, rows: usize, columns: usize) -> bool {
        let Some(view) = self.workbook.sheets().nth(entry.sheet) else {
            return false;
        };
        let rows = u32::try_from(rows).unwrap_or(u32::MAX);
        let columns = u32::try_from(columns).unwrap_or(u32::MAX);
        (0..rows).any(|row| {
            (0..columns).any(|column| {
                let pos = CellPos {
                    row: entry.pos.row.saturating_add(row),
                    col: entry.pos.col.saturating_add(column),
                };
                pos != entry.pos
                    && view
                        .get(pos)
                        .is_some_and(|cell| cell.formula.is_some() || cell.value != ValueRef::Empty)
            })
        })
    }
}

impl Resolver for Resolution<'_> {
    fn resolve(&self, sheet: usize, pos: CellPos) -> Option<Value> {
        let id = self.graph.find(sheet, pos)?;
        if !self.due[id] {
            return None;
        }
        self.ensure(id);
        let entry = &self.graph.entries[id];
        let results = self.results.borrow();
        let Some(values) = results[id].as_ref() else {
            // It is being calculated, or its text is not read; in a loop that is iterated its first
            // value is 0.
            return (self.states.borrow()[id] == State::Calculating).then(|| {
                if self.workbook.config().iteration.enabled {
                    Value::Number(0.0)
                } else {
                    circular()
                }
            });
        };
        let at = match entry.extent {
            None => 0,
            Some((first, last)) => {
                let width = usize::try_from(last.col - first.col + 1).ok()?;
                let row = usize::try_from(pos.row.checked_sub(first.row)?).ok()?;
                let column = usize::try_from(pos.col.checked_sub(first.col)?).ok()?;
                row * width + column
            }
        };
        values.get(at).cloned()
    }
}
