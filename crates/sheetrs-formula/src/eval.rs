//! The value of an expression: [`compile`] makes the tree into closures, which are run for each
//! calculation.

use crate::fmath;
use crate::functions::text_value;
use std::borrow::Cow;
use std::sync::Arc;

use sheetrs_core::{
    AxisRef, CellPos, ErrorKind, FormulaGrammar, LineVisibility, Value, ValueRef, Workbook,
};

use crate::ast::{Area, Binary, Cell, Expr, Function, Kind, Link, Reference, Unary};
use crate::resolve::{Resolved, find_name, resolve};
use crate::{Context, Dialect};

/// How close to an odd integer the reciprocal of a fractional exponent must be for a negative
/// base to have a root. The oracle takes `0.333333333333333` and not `0.3333333`; the limit between
/// them is not observed.
const ROOT_TOLERANCE: f64 = 1e-12;

/// The relative size under which two numbers that are added or compared are taken as equal: the
/// result of a subtraction that small is zero.
const EQUAL_UNDER: f64 = 1.0 / (16_777_216.0 * 16_777_216.0);
/// The widest relative difference that the comparison of two numbers considers: `2^-44`.
const EQUAL_WIDE: f64 = EQUAL_UNDER * 16.0;
/// The numbers below `2^53` are the ones where every whole number is exactly represented.
const EXACT_WHOLE: f64 = 9_007_199_254_740_992.0;

/// Gives the value of a formula cell that is not calculated yet, calculating it, or says the cell
/// keeps the value the workbook holds.
/// A cell of a workbook: the position of its sheet and the cell.
pub type Place = (usize, CellPos);

/// A cell that a `MULTIPLE.OPERATIONS` replaces and the cell that holds the value it takes.
pub type Replacement = (Place, Place);

pub trait Resolver: std::fmt::Debug {
    /// The value of the formula cell at `pos` of the sheet at index `sheet`, or `None` when the
    /// value in the workbook stands.
    fn resolve(&self, sheet: usize, pos: CellPos) -> Option<Value>;

    /// While a `MULTIPLE.OPERATIONS` is being calculated, the value that stands for the cell at `pos`
    /// of the sheet at `sheet` when the call replaces it; `None` for any other cell.
    fn replaced(&self, _sheet: usize, _pos: CellPos) -> Option<Value> {
        None
    }

    /// While a `MULTIPLE.OPERATIONS` is being calculated, the cells that its calls replace and that a
    /// range read makes an error when it holds one of them.
    fn replaced_cells(&self) -> Vec<Place> {
        Vec::new()
    }

    /// The value of the cell `formula` when each cell of the first of a pair of `pairs` is replaced
    /// by the cell of the second (the replacement is read where the formula is calculated), or
    /// `None` when the resolver does not calculate it.
    fn table_operation(&self, _formula: Place, _pairs: &[Replacement]) -> Option<Value> {
        None
    }

    /// The reading of the clock that `NOW` and `TODAY` make in each call, as a serial date of the workbook;
    /// `None` when every call gives [`Site::now`].
    fn clock(&self) -> Option<std::rc::Rc<dyn Fn() -> f64>> {
        None
    }
}

/// The place where a formula is calculated: the workbook, and the sheet and cell that hold it.
#[derive(Debug, Clone, Copy)]
pub struct Site<'a> {
    /// The workbook whose cells the formula reads.
    pub workbook: &'a Workbook,
    /// The position of the sheet of the formula.
    pub sheet: usize,
    /// The cell of the formula.
    pub cell: CellPos,
    /// The moment of the calculation, as a serial date of the date system of the workbook with
    /// the time as its fraction, which `TODAY` and `NOW` give when the resolver reads no clock.
    pub now: f64,
    /// Where the value of a formula cell comes from when it is not the one in the workbook.
    pub resolver: Option<&'a dyn Resolver>,
}

/// What a calculation carries from node to node: the names being expanded, which tell a cycle,
/// and whether the operators work on every item of a rectangle.
#[derive(Debug, Default)]
pub(crate) struct Frame {
    pub(crate) trail: Vec<usize>,
    pub(crate) array: bool,
    /// Whether the array mode is the one that a function that folds its arguments forces: an array
    /// written in the call is calculated item by item, and a range gives the cell that meets the cell
    /// of the formula, as it does outside any array mode.
    pub(crate) inline_only: bool,
    /// Whether an array written in the call that a function walked holds a text.
    pub(crate) array_text: bool,
    /// The names that `LET` binds, with what they stand for, the innermost last.
    pub(crate) bindings: Vec<(String, Operand)>,
    /// The argument that the function that is being calculated took, when it chooses one.
    pub(crate) taken: Option<usize>,
    /// What the functions that choose gave, when the calculation keeps it.
    pub(crate) choices: Option<Choices>,
}

/// What the functions that choose gave in one calculation of a formula, which tells the number
/// format of its result: the cells that each call gave, or the argument that it took.
#[derive(Debug, Default)]
pub struct Choices(Vec<Choice>);

#[derive(Debug)]
struct Choice {
    /// The address of the arguments of the call, or of the steps of a chain with a `:`, which
    /// tells it apart in the tree.
    call: usize,
    area: Option<Resolved>,
    taken: Option<usize>,
}

impl Choices {
    /// What the call of `arguments` gave the last time it was calculated.
    fn of<T>(&self, parts: &[T]) -> Option<&Choice> {
        let call = parts.as_ptr() as usize;
        self.0.iter().rev().find(|choice| choice.call == call)
    }

    /// The cells that the call of the arguments `parts`, or the chain of the steps `parts`, gave.
    pub(crate) fn area<T>(&self, parts: &[T]) -> Option<Resolved> {
        self.of(parts)?.area
    }

    pub(crate) fn taken(&self, arguments: &[crate::ast::Argument]) -> Option<usize> {
        self.of(arguments)?.taken
    }
}

/// A rectangle of values written in an expression, row by row.
#[derive(Debug, Clone, PartialEq)]
pub struct Array {
    /// The number of columns.
    pub columns: usize,
    /// The values, row by row.
    pub values: Vec<Value>,
}

/// What an expression stands for before it is made a single value.
#[derive(Debug, Clone, PartialEq)]
pub enum Operand {
    /// A single value.
    Scalar(Value),
    /// The cells of one rectangle.
    Area(Resolved),
    /// The cells of several rectangles, as a union makes them.
    Areas(Vec<Resolved>),
    /// A constant array.
    Array(Array),
}

pub(crate) fn error(kind: ErrorKind) -> Operand {
    Operand::Scalar(Value::Error(kind))
}

pub(crate) fn owned(value: ValueRef<'_>) -> Value {
    match value {
        ValueRef::Empty => Value::Empty,
        ValueRef::Number(number) => Value::Number(number),
        ValueRef::Bool(flag) => Value::Bool(flag),
        ValueRef::Text(text) => Value::Text(Arc::from(text)),
        ValueRef::Error(kind) => Value::Error(kind),
    }
}

impl Site<'_> {
    /// Where `NOW` and `TODAY` take the moment of the calculation from.
    fn moment(&self) -> crate::datetext::Moment {
        match self.resolver.and_then(Resolver::clock) {
            Some(read) => crate::datetext::Moment::Live(read),
            None => crate::datetext::Moment::Fixed(self.now),
        }
    }

    pub(crate) fn cell_value(&self, sheet: usize, row: u32, column: u32) -> Value {
        let pos = CellPos { row, col: column };
        if let Some(value) = self
            .resolver
            .and_then(|resolver| resolver.replaced(sheet, pos))
        {
            return value;
        }
        let cell = self
            .workbook
            .sheets()
            .nth(sheet)
            .and_then(|view| view.get(pos));
        self.value_of(sheet, pos, cell.as_ref())
    }

    /// The value that `cell`, which is at `pos`, gives to a formula that reads it.
    fn value_of(
        &self,
        sheet: usize,
        pos: CellPos,
        cell: Option<&sheetrs_core::CellView<'_>>,
    ) -> Value {
        cell.map_or(Value::Empty, |cell| {
            self.read_as_shown(sheet, pos, cell)
                .unwrap_or_else(|| owned(cell.value.clone()))
        })
    }

    /// Whether `area` has more than one cell and one of them is replaced by a `MULTIPLE.OPERATIONS`.
    pub(crate) fn reads_replaced(&self, area: Resolved) -> bool {
        let Some(resolver) = self.resolver else {
            return false;
        };
        if area.rows.0 == area.rows.1
            && area.columns.0 == area.columns.1
            && area.sheets.0 == area.sheets.1
        {
            return false;
        }
        resolver.replaced_cells().iter().any(|(sheet, pos)| {
            (area.sheets.0..=area.sheets.1).contains(sheet)
                && (area.rows.0..=area.rows.1).contains(&pos.row)
                && (area.columns.0..=area.columns.1).contains(&pos.col)
        })
    }

    /// The value of a cell that holds a formula, when it is not the one in the workbook.
    pub(crate) fn resolved(
        &self,
        sheet: usize,
        pos: CellPos,
        cell: &sheetrs_core::CellView<'_>,
    ) -> Option<Value> {
        if let Some(value) = self
            .resolver
            .and_then(|resolver| resolver.replaced(sheet, pos))
        {
            return Some(value);
        }
        cell.formula?;
        self.resolver?.resolve(sheet, pos)
    }

    /// The value of a cell that holds a formula, when it is not the one in the workbook, or its number as
    /// the cell shows it when the document calculates with precision as shown. `None` when the value in
    /// the workbook stands.
    pub(crate) fn read_as_shown(
        &self,
        sheet: usize,
        pos: CellPos,
        cell: &sheetrs_core::CellView<'_>,
    ) -> Option<Value> {
        let found = self.resolved(sheet, pos, cell);
        if !self.workbook.config().precision_as_shown {
            return found;
        }
        let number = match (&found, &cell.value) {
            (Some(Value::Number(number)), _) | (None, ValueRef::Number(number)) => *number,
            _ => return found,
        };
        Some(Value::Number(crate::format::round_as_shown(
            self.workbook.number_format_of(sheet, pos),
            number,
        )))
    }

    /// Whether a cell is one of those that an array formula fills.
    pub(crate) fn in_array(&self, sheet: usize, row: u32, column: u32) -> bool {
        self.workbook.sheets().nth(sheet).is_some_and(|view| {
            view.array_areas().iter().any(|(first, last)| {
                (first.row..=last.row).contains(&row) && (first.col..=last.col).contains(&column)
            })
        })
    }

    /// Whether a cell holds a formula.
    pub(crate) fn holds_formula(&self, sheet: usize, row: u32, column: u32) -> bool {
        self.workbook
            .sheets()
            .nth(sheet)
            .and_then(|view| view.get(CellPos { row, col: column }))
            .is_some_and(|cell| cell.formula.is_some())
    }

    /// The runs of rows of a sheet that have a row in `rows` and are hidden by hand when
    /// `hand_hidden` and hidden by a filter when `filtered`, as first and last row, in order. The
    /// cost follows the runs in `rows`, not those of the sheet.
    pub(crate) fn hidden_row_runs(
        &self,
        sheet: usize,
        rows: (u32, u32),
        hand_hidden: bool,
        filtered: bool,
    ) -> Vec<(u32, u32)> {
        self.workbook.sheets().nth(sheet).map_or_default(|view| {
            view.row_attrs_between(rows.0, rows.1)
                .filter(|(_, _, attrs)| match attrs.visibility {
                    LineVisibility::Shown => false,
                    LineVisibility::Hidden => hand_hidden,
                    LineVisibility::Filtered => filtered,
                })
                .map(|(first, last, _)| (first, last))
                .collect()
        })
    }

    /// Whether a cell holds a formula that calls `SUBTOTAL` or `AGGREGATE`, which the functions
    /// of the same two leave out of the cells they add up.
    pub(crate) fn holds_subtotal(&self, sheet: usize, row: u32, column: u32) -> bool {
        let Some(view) = self.workbook.sheets().nth(sheet) else {
            return false;
        };
        let text = match view
            .get(CellPos { row, col: column })
            .and_then(|cell| cell.formula)
        {
            Some(sheetrs_core::FormulaRef::Text(text)) => text,
            Some(sheetrs_core::FormulaRef::Shared { index }) => {
                let Some(sheetrs_core::FormulaRef::Text(text)) = view
                    .shared_anchor(index)
                    .and_then(|anchor| view.get(anchor))
                    .and_then(|cell| cell.formula)
                else {
                    return false;
                };
                text
            }
            None => return false,
        };
        let upper = text.to_ascii_uppercase();
        if !upper.contains("SUBTOTAL") && !upper.contains("AGGREGATE") {
            return false;
        }
        let body = match self.dialect() {
            Dialect::Ooxml => text,
            Dialect::OpenFormula => match text.strip_prefix("of:=") {
                Some(body) => body,
                None => return false,
            },
        };
        let names: Vec<&str> = self
            .workbook
            .names()
            .iter()
            .map(|n| n.name.as_str())
            .collect();
        let sheets: Vec<&str> = self.workbook.sheets().map(|view| view.name()).collect();
        let context = Context {
            names: &names,
            sheets: Some(&sheets),
        };
        crate::parse_as_loaded(body, self.dialect(), context)
            .is_ok_and(|expression| crate::deps::calls_any(&expression, &["SUBTOTAL", "AGGREGATE"]))
    }

    /// The text of the formula of a cell, in the syntax `LibreOffice` shows (see [`formula_text`]).
    pub(crate) fn formula_text(&self, sheet: usize, row: u32, column: u32) -> Option<String> {
        formula_text(self.workbook, sheet, CellPos { row, col: column })
    }

    fn dialect(&self) -> Dialect {
        dialect_of(self.workbook)
    }

    /// The value a single cell or a row or column of cells has where the formula is, by implicit
    /// intersection; any other rectangle has none.
    pub(crate) fn intersect_here(&self, area: Resolved) -> Value {
        if area.sheets.0 != area.sheets.1 {
            return Value::Error(ErrorKind::Value);
        }
        let sheet = area.sheets.0;
        let (rows, columns) = (area.rows, area.columns);
        let row = if rows.0 == rows.1 {
            Some(rows.0)
        } else if columns.0 == columns.1 && (rows.0..=rows.1).contains(&self.cell.row) {
            Some(self.cell.row)
        } else {
            None
        };
        let column = if columns.0 == columns.1 {
            Some(columns.0)
        } else if rows.0 == rows.1 && (columns.0..=columns.1).contains(&self.cell.col) {
            Some(self.cell.col)
        } else {
            None
        };
        match (row, column) {
            (Some(row), Some(column)) => self.read_cell(sheet, row, column),
            _ if crate::labels::is_read(&area) => Value::Error(ErrorKind::Ref),
            _ => Value::Error(ErrorKind::Value),
        }
    }

    /// The value of a cell read by itself: a text that the cell holds as a constant loses its line
    /// feeds and carriage returns.
    pub(crate) fn read_cell(&self, sheet: usize, row: u32, column: u32) -> Value {
        let pos = CellPos { row, col: column };
        // The cell is looked for once, for its value and for whether it holds a formula.
        let cell = self
            .workbook
            .sheets()
            .nth(sheet)
            .and_then(|view| view.get(pos));
        let replaced = self
            .resolver
            .and_then(|resolver| resolver.replaced(sheet, pos));
        let value = replaced.unwrap_or_else(|| self.value_of(sheet, pos, cell.as_ref()));
        if cell.is_some_and(|cell| cell.formula.is_some())
            || self.workbook.config().cell_line_breaks == sheetrs_core::CellLineBreaks::Kept
        {
            return value;
        }
        without_line_breaks(value)
    }

    pub(crate) fn scalar(&self, operand: Operand) -> Value {
        match operand {
            Operand::Scalar(value) => value,
            Operand::Area(area) => self.intersect_here(area),
            Operand::Areas(_) => Value::Error(ErrorKind::Value),
            Operand::Array(array) => array.values.into_iter().next().unwrap_or(Value::Empty),
        }
    }
}

/// The constant array of rows of values, whose short rows end in `#N/A`.
pub(crate) fn assemble(rows: Vec<Vec<Value>>) -> Operand {
    let columns = rows.iter().map(Vec::len).max().unwrap_or(0);
    let mut values = Vec::with_capacity(columns * rows.len());
    for mut row in rows {
        row.resize(columns, Value::Error(ErrorKind::Na));
        values.extend(row);
    }
    Operand::Array(Array { columns, values })
}

pub(crate) fn name(text: &str, site: &Site<'_>, frame: &mut Frame) -> Operand {
    // The names of a `LET` do mind their case.
    if let Some((_, bound)) = frame.bindings.iter().rev().find(|(bound, _)| bound == text) {
        return bound.clone();
    }
    let names = site.workbook.names();
    let defined: Vec<(&str, Option<usize>)> = names
        .iter()
        .map(|name| (name.name.as_str(), name.scope))
        .collect();
    let Some(found) = find_name(text, site.sheet, &defined) else {
        // The name of a table alone is all its cells.
        if let Some(kind) = crate::structured::table_range(site.workbook, text) {
            let sheets: Vec<&str> = site.workbook.sheets().map(|view| view.name()).collect();
            let expression = Expr {
                before: String::new(),
                kind,
            };
            return node(&expression, &sheets, site.sheet)(site, frame);
        }
        // A label is a name for the cells next to it, but for the cell of the formula.
        return match crate::labels::find_label(site.workbook, site.sheet, site.cell, text) {
            Some(crate::labels::Label::Cells(area)) => {
                crate::labels::mark(area);
                Operand::Area(area)
            }
            Some(crate::labels::Label::Nothing) => error(ErrorKind::Ref),
            None => error(ErrorKind::Name),
        };
    };
    if frame.trail.contains(&found) {
        return error(ErrorKind::Other("Err:522".into()));
    }
    let sheets: Vec<&str> = site.workbook.sheets().map(|view| view.name()).collect();
    let Ok(expression) = crate::parse_name_as_loaded(
        &names[found].expression,
        site.dialect(),
        Context {
            names: &defined.iter().map(|(name, _)| *name).collect::<Vec<_>>(),
            sheets: Some(&sheets),
        },
    ) else {
        // The error of the text, as of a formula that is not read.
        return error(
            crate::unreadable_error(&names[found].expression, site.dialect())
                .map_or(ErrorKind::Name, |code| ErrorKind::Other(code.into())),
        );
    };
    // A reference of a name that is not absolute is written as the base cell of the name sees
    // it, and moves with the cell that uses the name.
    let base = names[found].base;
    let expression = crate::shift(
        &expression,
        i64::from(site.cell.row) - i64::from(base.row),
        i64::from(site.cell.col) - i64::from(base.col),
    );
    let body = node(&expression, &sheets, site.sheet);
    // The body of a name does not see the names that a `LET` of the formula binds.
    let bound = std::mem::take(&mut frame.bindings);
    frame.trail.push(found);
    let result = body(site, frame);
    frame.trail.pop();
    frame.bindings = bound;
    result
}

fn percent_value(value: &Value) -> Value {
    match number_of(value) {
        Ok(number) if !number.is_finite() => Value::Error(ErrorKind::Num),
        Ok(number) => Value::Number(number / 100.0),
        Err(kind) => Value::Error(kind),
    }
}

fn unary_value(unary: Unary, value: Value) -> Value {
    match unary {
        Unary::Plus => value,
        Unary::Negate => match number_of(&value) {
            Ok(number) if !number.is_finite() => Value::Error(ErrorKind::Num),
            Ok(number) => Value::Number(-number),
            Err(kind) => Value::Error(kind),
        },
    }
}

/// The result of an operator on its two operands; where `array` is set, an operand that is a
/// rectangle of more than one value makes the result a rectangle, an item for each.
fn combine(
    op: Binary,
    first: Operand,
    second: Operand,
    site: &Site<'_>,
    (array, inline_only): (bool, bool),
) -> Operand {
    match op {
        Binary::Intersection => return intersection(&first, &second),
        Binary::Union => return union(&first, &second, site.workbook.formula_grammar()),
        Binary::Range => return spanning(first, second),
        Binary::List => return left_apart(&second),
        _ => {}
    }
    if matches!(first, Operand::Areas(_)) || matches!(second, Operand::Areas(_)) {
        return error(ErrorKind::Other("Err:504".into()));
    }
    let sensitive = site.workbook.config().case_sensitive;
    if array
        && let Some(result) = broadcast(&first, &second, site, inline_only, |a, b| {
            combine_values(op, a, b, sensitive)
        })
    {
        return result;
    }
    // An error in a cell is found when the operator reads the cell, the last operand first; an error
    // that an operand calculated was found when it was calculated, the first operand first, and
    // before any of those that the operator finds.
    let deferred = (
        matches!(first, Operand::Area(_)),
        matches!(second, Operand::Area(_)),
    );
    let (a, b) = (site.scalar(first), site.scalar(second));
    if let (Value::Error(_), Value::Error(_)) = (&a, &b)
        && prefers_second_error(deferred)
    {
        return Operand::Scalar(b);
    }
    Operand::Scalar(combine_values(op, &a, &b, sensitive))
}

/// Whether, of two operands that are both errors, the second one gives the error of the operation,
/// where `deferred` tells for each whether it is a reference whose cell the operation reads.
pub(crate) fn prefers_second_error(deferred: (bool, bool)) -> bool {
    deferred.0
}

/// The result of an operator on two values; the first error of them is the result.
fn combine_values(op: Binary, a: &Value, b: &Value, sensitive: bool) -> Value {
    if let Value::Error(kind) = a {
        return Value::Error(kind.clone());
    }
    if let Value::Error(kind) = b {
        return Value::Error(kind.clone());
    }
    match op {
        Binary::Concat => text_value(format!("{}{}", text_of(a), text_of(b))),
        Binary::Equal => Value::Bool(compare(a, b, sensitive).is_eq()),
        Binary::NotEqual => Value::Bool(compare(a, b, sensitive).is_ne()),
        Binary::Less => Value::Bool(order(a, b, sensitive).is_lt()),
        Binary::LessEqual => Value::Bool(order(a, b, sensitive).is_le()),
        Binary::Greater => Value::Bool(order(a, b, sensitive).is_gt()),
        Binary::GreaterEqual => Value::Bool(order(a, b, sensitive).is_ge()),
        _ => match arithmetic(op, a, b) {
            Ok(number) => Value::Number(number),
            Err(kind) => Value::Error(kind),
        },
    }
}

/// A rectangle of values, row by row.
pub(crate) struct Grid {
    pub(crate) rows: usize,
    pub(crate) columns: usize,
    pub(crate) values: Vec<Value>,
}

impl Grid {
    pub(crate) fn item(&self, row: usize, column: usize) -> &Value {
        let row = if self.rows == 1 { 0 } else { row };
        let column = if self.columns == 1 { 0 } else { column };
        &self.values[row * self.columns + column]
    }

    /// The item at a place, where a single row or column stretches and a place past the rectangle
    /// is `#N/A`.
    pub(crate) fn item_or_unavailable(&self, row: usize, column: usize) -> Value {
        let row = if self.rows == 1 { 0 } else { row };
        let column = if self.columns == 1 { 0 } else { column };
        if row < self.rows && column < self.columns {
            self.values[row * self.columns + column].clone()
        } else {
            Value::Error(ErrorKind::Na)
        }
    }
}

/// The values an operand stands for as a rectangle, when it is one of more than one value.
pub(crate) fn grid_of(site: &Site<'_>, operand: &Operand) -> Option<Grid> {
    match operand {
        Operand::Area(area) if area.sheets.0 == area.sheets.1 => {
            let rows = usize::try_from(area.rows.1 - area.rows.0 + 1).ok()?;
            let columns = usize::try_from(area.columns.1 - area.columns.0 + 1).ok()?;
            (rows * columns > 1).then(|| Grid {
                rows,
                columns,
                values: ordered_values(site, *area, true),
            })
        }
        Operand::Array(array) => {
            let columns = array.columns.max(1);
            (array.values.len() > 1).then(|| Grid {
                rows: array.values.len() / columns,
                columns,
                values: array.values.clone(),
            })
        }
        Operand::Area(_) | Operand::Scalar(_) | Operand::Areas(_) => None,
    }
}

/// The rectangle that an operand is for the calculation item by item: in the array mode that a
/// function that folds forces, a range is not one (see [`Frame::inline_only`]).
pub(crate) fn grid_mapped(site: &Site<'_>, operand: &Operand, inline_only: bool) -> Option<Grid> {
    if inline_only && matches!(operand, Operand::Area(_) | Operand::Areas(_)) {
        return None;
    }
    grid_of(site, operand)
}

/// The size of a dimension where two rectangles meet: a single item stretches to the other.
pub(crate) fn stretch(a: usize, b: usize) -> Option<usize> {
    if a == b || b == 1 {
        Some(a)
    } else if a == 1 {
        Some(b)
    } else {
        None
    }
}

/// Applies `apply` to the items of two operands as rectangles; `None` when neither is more than
/// one value.
pub(crate) fn broadcast(
    first: &Operand,
    second: &Operand,
    site: &Site<'_>,
    inline_only: bool,
    apply: impl Fn(&Value, &Value) -> Value,
) -> Option<Operand> {
    let (left, right) = (
        grid_mapped(site, first, inline_only),
        grid_mapped(site, second, inline_only),
    );
    if left.is_none() && right.is_none() {
        return None;
    }
    let single = |operand: &Operand| Grid {
        rows: 1,
        columns: 1,
        values: vec![site.scalar(operand.clone())],
    };
    let (left, right) = (
        left.unwrap_or_else(|| single(first)),
        right.unwrap_or_else(|| single(second)),
    );
    let (Some(rows), Some(columns)) = (
        stretch(left.rows, right.rows),
        stretch(left.columns, right.columns),
    ) else {
        return Some(error(ErrorKind::Value));
    };
    let mut values = Vec::with_capacity(rows * columns);
    for row in 0..rows {
        for column in 0..columns {
            values.push(apply(left.item(row, column), right.item(row, column)));
        }
    }
    Some(Operand::Array(Array { columns, values }))
}

/// Applies `apply` to the items of an operand that is a rectangle of more than one value.
pub(crate) fn map_items(
    operand: &Operand,
    site: &Site<'_>,
    inline_only: bool,
    apply: impl Fn(&Value) -> Value,
) -> Option<Operand> {
    let grid = grid_mapped(site, operand, inline_only)?;
    Some(Operand::Array(Array {
        columns: grid.columns,
        values: grid.values.iter().map(apply).collect(),
    }))
}

/// The text of `value` without line feeds and carriage returns; any other value as it is.
fn without_line_breaks(value: Value) -> Value {
    match value {
        Value::Text(text) if text.contains(['\n', '\r']) => {
            Value::Text(text.replace(['\n', '\r'], "").into())
        }
        other => other,
    }
}

/// The values of an area, row by row; every position when `dense`, otherwise only the cells that
/// hold something.
pub(crate) fn ordered_values(site: &Site<'_>, area: Resolved, dense: bool) -> Vec<Value> {
    collect_values(site, area, dense, false)
}

/// The values of an area as [`ordered_values`] gives them, where each cell is read as a cell by
/// itself: see [`Site::read_cell`].
pub(crate) fn ordered_values_read(site: &Site<'_>, area: Resolved, dense: bool) -> Vec<Value> {
    collect_values(site, area, dense, true)
}

fn collect_values(site: &Site<'_>, area: Resolved, dense: bool, read: bool) -> Vec<Value> {
    let mut found = Vec::new();
    for sheet in area.sheets.0..=area.sheets.1 {
        if dense {
            for row in area.rows.0..=area.rows.1 {
                for column in area.columns.0..=area.columns.1 {
                    found.push(if read {
                        site.read_cell(sheet, row, column)
                    } else {
                        site.cell_value(sheet, row, column)
                    });
                }
            }
        } else if let Some(view) = site.workbook.sheets().nth(sheet) {
            let first = CellPos {
                row: area.rows.0,
                col: area.columns.0,
            };
            let last = CellPos {
                row: area.rows.1,
                col: area.columns.1,
            };
            let mut cells: Vec<(u32, u32, Value)> = view
                .cells_in(first, last)
                .map(|(pos, cell)| {
                    let value = site
                        .read_as_shown(sheet, pos, &cell)
                        .unwrap_or_else(|| owned(cell.value));
                    let value = if read
                        && cell.formula.is_none()
                        && site.workbook.config().cell_line_breaks
                            == sheetrs_core::CellLineBreaks::Dropped
                    {
                        without_line_breaks(value)
                    } else {
                        value
                    };
                    (pos.row, pos.col, value)
                })
                .collect();
            cells.sort_by_key(|(row, column, _)| (*row, *column));
            found.extend(cells.into_iter().map(|(_, _, value)| value));
        }
    }
    found
}

fn rectangle(operand: &Operand) -> Option<Vec<Resolved>> {
    match operand {
        Operand::Area(area) => Some(vec![*area]),
        Operand::Areas(areas) => Some(areas.clone()),
        Operand::Scalar(_) | Operand::Array(_) => None,
    }
}

fn intersection(first: &Operand, second: &Operand) -> Operand {
    let (Some(left), Some(right)) = (rectangle(first), rectangle(second)) else {
        return error(ErrorKind::Value);
    };
    let mut found = Vec::new();
    for a in &left {
        for b in &right {
            if a.sheets != b.sheets {
                continue;
            }
            let rows = (a.rows.0.max(b.rows.0), a.rows.1.min(b.rows.1));
            let columns = (a.columns.0.max(b.columns.0), a.columns.1.min(b.columns.1));
            if rows.0 <= rows.1 && columns.0 <= columns.1 {
                found.push(Resolved {
                    sheets: a.sheets,
                    rows,
                    columns,
                });
            }
        }
    }
    match found.len() {
        0 => error(ErrorKind::Null),
        1 => Operand::Area(found[0]),
        _ => Operand::Areas(found),
    }
}

/// What is left of two operands that a separator keeps apart: the error of the second, or
/// `Err:509`.
fn left_apart(second: &Operand) -> Operand {
    match second {
        Operand::Scalar(Value::Error(kind)) => error(kind.clone()),
        _ => error(ErrorKind::Other("Err:509".into())),
    }
}

/// The list of the areas of two references. What is no reference is `Err:502`, and an operand
/// that is an error gives its error; an XLSX package keeps the union as a comma, which the office
/// reads beside what is no reference as a missing operator, `Err:509`.
fn union(first: &Operand, second: &Operand, grammar: FormulaGrammar) -> Operand {
    let comma = grammar == FormulaGrammar::Ooxml;
    if let Operand::Scalar(Value::Error(kind)) = second {
        return error(kind.clone());
    }
    if !comma && let Operand::Scalar(Value::Error(kind)) = first {
        return error(kind.clone());
    }
    match (rectangle(first), rectangle(second)) {
        (Some(mut left), Some(right)) => {
            left.extend(right);
            Operand::Areas(left)
        }
        _ => error(ErrorKind::Other(
            if comma { "Err:509" } else { "Err:502" }.into(),
        )),
    }
}

fn spanning(first: Operand, second: Operand) -> Operand {
    match (hull_of_areas(first), hull_of_areas(second)) {
        (Operand::Area(a), Operand::Area(b)) if a.sheets == b.sheets => Operand::Area(Resolved {
            sheets: a.sheets,
            rows: (a.rows.0.min(b.rows.0), a.rows.1.max(b.rows.1)),
            columns: (a.columns.0.min(b.columns.0), a.columns.1.max(b.columns.1)),
        }),
        // An operand that is an error, such as a name that is not found, gives its error.
        (Operand::Scalar(Value::Error(kind)), _) | (_, Operand::Scalar(Value::Error(kind))) => {
            error(kind)
        }
        (Operand::Area(_) | Operand::Areas(_), Operand::Area(_) | Operand::Areas(_)) => {
            error(ErrorKind::Value)
        }
        // Such as a name that stands for a number, or a function that gives one.
        _ => error(ErrorKind::Other("Err:502".into())),
    }
}

/// The one rectangle around the areas of a union in one sheet; any other operand is itself.
fn hull_of_areas(operand: Operand) -> Operand {
    let Operand::Areas(areas) = &operand else {
        return operand;
    };
    let mut areas = areas.iter().copied();
    let Some(first) = areas.next() else {
        return operand;
    };
    areas
        .try_fold(first, |hull, area| {
            (hull.sheets == area.sheets).then(|| Resolved {
                sheets: hull.sheets,
                rows: (hull.rows.0.min(area.rows.0), hull.rows.1.max(area.rows.1)),
                columns: (
                    hull.columns.0.min(area.columns.0),
                    hull.columns.1.max(area.columns.1),
                ),
            })
        })
        .map_or(operand, Operand::Area)
}

/// The number a value stands for in arithmetic.
pub(crate) fn number_of(value: &Value) -> Result<f64, ErrorKind> {
    match value {
        Value::Empty | Value::EmptyResult => Ok(0.0),
        Value::Number(number) => Ok(*number),
        Value::Bool(flag) => Ok(f64::from(u8::from(*flag))),
        Value::Text(text) => crate::conversion::operand(text, text_number),
        Value::Error(kind) => Err(kind.clone()),
    }
}

/// The number a text writes: a decimal number with a sign, an exponent or a percent sign,
/// a word of the locale for true or false, or a date or a time (see `crate::datetext`), and the negative forms of
/// accounting: between parentheses, with the currency before or after them, or with the minus sign
/// after. Only the space and the two no-break spaces surround a number.
pub(crate) fn text_number(text: &str) -> Option<f64> {
    let latin = latinize_digits(text);
    let text = latin.trim_matches(is_number_space);
    let plain = |text: &str| plain_text_number(text).or_else(|| crate::datetext::parse(text));
    let signless = |inner: &str| {
        let inner = inner.trim_matches(is_number_space);
        (!inner.starts_with(['+', '-']) && !inner.ends_with('%'))
            .then(|| {
                plain_text_number(inner).or_else(|| {
                    crate::datetext::parse_parts(inner)
                        .filter(|(_, is_date)| !is_date)
                        .map(|(value, _)| value)
                })
            })
            .flatten()
    };
    if let Some(value) = plain(text).or_else(|| currency_amount(text)) {
        return Some(value);
    }
    let symbol = crate::locale_scope::with(|locale| locale.currency_symbol().to_owned());
    let (percent, body) = match text.strip_suffix('%') {
        Some(body) if body.ends_with(')') => (true, body),
        _ => (false, text),
    };
    let negative = if let Some(inner) = body.strip_prefix('(').and_then(|b| b.strip_suffix(')')) {
        signless(inner)
    } else if let Some(inner) = body
        .strip_prefix(symbol.as_str())
        .and_then(|b| b.strip_prefix('('))
        .and_then(|b| b.strip_suffix(')'))
    {
        signless(inner)
    } else if let Some(inner) = body.strip_suffix('-') {
        if percent { None } else { signless(inner) }
    } else {
        None
    };
    negative.map(|value| if percent { -value / 100.0 } else { -value })
}

/// What typing `text` into a cell with the default format leaves there: nothing for an empty
/// text, the text without its leading apostrophe when it has one, the number that `text_number`
/// reads (a boolean is its number), and the text otherwise. A date without a year takes the one of
/// `now`, a serial date of the workbook. A text that starts with `=` is left as the text it is.
#[must_use]
pub fn typed_input(
    text: &str,
    locale: &std::sync::Arc<sheetrs_core::Locale>,
    system: sheetrs_core::DateSystem,
    now: f64,
) -> Value {
    if text.is_empty() {
        return Value::Empty;
    }
    if let Some(rest) = text.strip_prefix('\'') {
        return Value::Text(rest.into());
    }
    // The settings of this thread are the caller's, so they are put back.
    let dates = crate::datetext::snapshot();
    let before = crate::locale_scope::current();
    crate::datetext::use_system(system);
    crate::datetext::use_now(crate::datetext::Moment::Fixed(now));
    crate::locale_scope::use_locale(locale);
    let typed = match text_number(text).or_else(|| typed_fraction(text)) {
        Some(number) if number.is_finite() => Value::Number(number + 0.0),
        _ => Value::Text(text.into()),
    };
    crate::datetext::restore(dates);
    crate::locale_scope::use_locale(&before);
    typed
}

/// The number that a whole part and a fraction write, as `-1 3/4`, which the office reads in what
/// is typed.
fn typed_fraction(text: &str) -> Option<f64> {
    let text = text.trim_matches(is_number_space);
    let (negative, unsigned) = match text.strip_prefix(['+', '-']) {
        Some(rest) => (text.starts_with('-'), rest),
        None => (false, text),
    };
    let (whole, fraction) = unsigned.split_once(' ')?;
    let (numerator, denominator) = fraction.split_once('/')?;
    let number = |part: &str| {
        (!part.is_empty() && part.bytes().all(|byte| byte.is_ascii_digit()))
            .then(|| part.parse::<f64>().ok())
            .flatten()
    };
    let (whole, numerator, denominator) =
        (number(whole)?, number(numerator)?, number(denominator)?);
    let value = (denominator != 0.0).then_some(whole + numerator / denominator)?;
    Some(if negative { -value } else { value })
}

/// The zeros of the scripts whose digits are read in the locales that read native digits: Arabic,
/// Persian, Devanagari, Bengali, Gurmukhi, Gujarati, Tamil, Telugu, Kannada, Thai, Lao, Tibetan,
/// Myanmar, Khmer, Mongolian and fullwidth.
const DIGIT_ZEROS: [char; 16] = [
    '\u{660}', '\u{6f0}', '\u{966}', '\u{9e6}', '\u{a66}', '\u{ae6}', '\u{be6}', '\u{c66}',
    '\u{ce6}', '\u{e50}', '\u{ed0}', '\u{f20}', '\u{1040}', '\u{17e0}', '\u{1810}', '\u{ff10}',
];

/// The digit that `character` writes in the scripts of [`DIGIT_ZEROS`].
fn native_digit(character: char) -> Option<char> {
    DIGIT_ZEROS.iter().find_map(|&zero| {
        let digit = u32::from(character).checked_sub(u32::from(zero))?;
        char::from_digit(digit, 10)
    })
}

/// Writes in Latin the digits of other scripts of `text`, when it has any and the locale reads
/// them. With them go the Arabic separators of decimals and thousands, as `.` and `,`, unless the
/// locale writes its own numbers with them, and the fullwidth full stop and hyphen-minus.
pub(crate) fn latinize_digits(text: &str) -> Cow<'_, str> {
    if text.is_ascii() || !text.chars().any(|c| native_digit(c).is_some()) {
        return Cow::Borrowed(text);
    }
    let (reads, decimal) =
        crate::locale_scope::with(|locale| (locale.reads_native_digits(), locale.decimal()));
    if !reads {
        return Cow::Borrowed(text);
    }
    let latin = |character: char| match character {
        '\u{66b}' if decimal != '\u{66b}' => '.',
        '\u{66c}' if decimal != '\u{66b}' => ',',
        '\u{ff0e}' => '.',
        '\u{ff0d}' => '-',
        _ => native_digit(character).unwrap_or(character),
    };
    Cow::Owned(text.chars().map(latin).collect())
}

fn is_number_space(character: char) -> bool {
    matches!(character, ' ' | '\u{a0}' | '\u{202f}')
}

/// The number a text writes as a number.
fn plain_text_number(text: &str) -> Option<f64> {
    let text = text.trim_matches(is_number_space);
    if let Some(flag) = crate::locale_scope::with(|locale| locale.boolean_of(text)) {
        return Some(f64::from(u8::from(flag)));
    }
    // The usual case, a plain number, where the locale writes the decimal point as a point.
    let plain = text.strip_prefix(['+', '-']).unwrap_or(text);
    if !plain.is_empty()
        && plain.bytes().any(|byte| byte.is_ascii_digit())
        && plain
            .bytes()
            .all(|byte| byte.is_ascii_digit() || byte == b'.')
        && plain.bytes().filter(|byte| *byte == b'.').count() <= 1
        && crate::locale_scope::with(|locale| locale.decimal() == '.')
    {
        return text.parse().ok();
    }
    let (body, percent) = match text.strip_suffix('%') {
        Some(body) => (trim_number(body), true),
        None => (text, false),
    };
    let (sign, unsigned) = match body.strip_prefix(['+', '-']) {
        Some(rest) => (&body[..1], rest),
        None => ("", body),
    };
    let (decimal, group) = crate::locale_scope::with(|locale| (locale.decimal(), locale.group()));
    let (mantissa, exponent) = match unsigned.find(['e', 'E']) {
        Some(at) => (trim_number(&unsigned[..at]), Some(&unsigned[at + 1..])),
        None => (unsigned, None),
    };
    let digits = |part: &str| part.bytes().all(|byte| byte.is_ascii_digit());
    let (whole, fraction) = mantissa.split_once(decimal).unwrap_or((mantissa, ""));
    let whole = grouped_digits(whole, group)?;
    if (whole.is_empty() && fraction.is_empty()) || !digits(fraction) {
        return None;
    }
    let mut normalized = format!("{sign}{whole}.{fraction}");
    if let Some(exponent) = exponent {
        let digits_of = exponent.strip_prefix(['+', '-']).unwrap_or(exponent);
        if percent || digits_of.is_empty() || !digits(digits_of) {
            return None;
        }
        normalized.push('e');
        normalized.push_str(exponent);
    }
    let parsed: f64 = normalized.parse().ok()?;
    let parsed = if parsed.is_infinite() {
        f64::MAX.copysign(parsed)
    } else {
        parsed
    };
    Some(if percent { parsed / 100.0 } else { parsed })
}

/// `part` without the spaces that a number allows around it.
fn trim_number(part: &str) -> &str {
    part.trim_matches(is_number_space)
}

/// An amount with the symbol of the currency of the locale before or after it: at most one symbol
/// and one sign, which may follow the symbol or close the text, or parentheses around both; no
/// percent, exponent, date or time.
fn currency_amount(text: &str) -> Option<f64> {
    let symbol = crate::locale_scope::with(|locale| locale.currency_symbol().to_owned());
    if !text.contains(symbol.as_str()) {
        return None;
    }
    let parenthesized = text.strip_prefix('(').and_then(|t| t.strip_suffix(')'));
    let mut rest = trim_number(parenthesized.unwrap_or(text));
    let mut signs = u8::from(parenthesized.is_some());
    let mut negative = parenthesized.is_some();
    let mut take_sign = |sign: char, negative: &mut bool| {
        signs += 1;
        *negative |= sign == '-';
    };
    if let Some(body) = rest.strip_suffix('-') {
        take_sign('-', &mut negative);
        rest = trim_number(body);
    }
    if let Some(sign) = rest.chars().next().filter(|c| matches!(c, '+' | '-')) {
        take_sign(sign, &mut negative);
        rest = trim_number(&rest[1..]);
    }
    let amount = if let Some(after) = rest.strip_prefix(symbol.as_str()) {
        let mut after = trim_number(after);
        if let Some(sign) = after.chars().next().filter(|c| matches!(c, '+' | '-')) {
            take_sign(sign, &mut negative);
            after = trim_number(&after[1..]);
        }
        after
    } else {
        trim_number(rest.strip_suffix(symbol.as_str())?)
    };
    let (decimal, group) = crate::locale_scope::with(|locale| (locale.decimal(), locale.group()));
    let (whole, fraction) = amount.split_once(decimal).unwrap_or((amount, ""));
    let whole = grouped_digits(whole, group)?;
    if signs > 1
        || (whole.is_empty() && fraction.is_empty())
        || !fraction.bytes().all(|byte| byte.is_ascii_digit())
    {
        return None;
    }
    let value: f64 = format!("{whole}.{fraction}").parse().ok()?;
    let value = value.min(f64::MAX);
    Some(if negative { -value } else { value })
}

/// The digits of the whole part of a number, without its separators of thousands, which stand
/// between a first group of one to three digits and groups of three; `None` when it is not so.
fn grouped_digits(whole: &str, group: char) -> Option<String> {
    if !whole.contains(group) {
        return whole
            .bytes()
            .all(|byte| byte.is_ascii_digit())
            .then(|| whole.to_owned());
    }
    let mut out = String::new();
    for (at, part) in whole.split(group).enumerate() {
        let size_fits = if at == 0 {
            (1..=3).contains(&part.len())
        } else {
            part.len() == 3
        };
        if !size_fits || !part.bytes().all(|byte| byte.is_ascii_digit()) {
            return None;
        }
        out.push_str(part);
    }
    Some(out)
}

/// The text a value stands for in a concatenation.
pub(crate) fn text_of(value: &Value) -> String {
    match value {
        Value::Empty | Value::Error(_) => String::new(),
        Value::EmptyResult => "0".to_owned(),
        Value::Number(number) if same(*number, 0.0) => "0".to_owned(),
        Value::Number(number) => crate::locale_scope::localized(crate::print::number(*number)),
        Value::Bool(flag) => if *flag { "1" } else { "0" }.to_owned(),
        Value::Text(text) => text.to_string(),
    }
}

pub(crate) fn same(a: f64, b: f64) -> bool {
    a.partial_cmp(&b) == Some(std::cmp::Ordering::Equal)
}

/// Whether two numbers are the same for the oracle's comparisons and additions: they differ by less
/// than a relative `2^-48` of the smaller one, or by less than half a unit of the 15th significant
/// digit of the smaller one. Whole numbers that are exactly represented, with a whole difference, are
/// the same only when they are equal.
#[must_use]
pub fn approx_equal(a: f64, b: f64) -> bool {
    if same(a, b) {
        return true;
    }
    if same(a, 0.0) || same(b, 0.0) {
        return false;
    }
    let distance = (a - b).abs();
    let (x, y) = (a.abs(), b.abs());
    if !distance.is_finite() || distance > x * EQUAL_WIDE || distance > y * EQUAL_WIDE {
        return false;
    }
    let whole = |number: f64| number < EXACT_WHOLE && number.fract() == 0.0;
    if whole(distance) && whole(x) && whole(y) {
        return false;
    }
    (distance < x * EQUAL_UNDER && distance < y * EQUAL_UNDER) || {
        // Under half a unit of the 15th significant digit of the smaller number.
        let exponent = sheetrs_io::fifteen_digits(x.min(y)).map_or(0, |found| found.exponent);
        distance < half_unit(exponent)
    }
}

/// Half a unit of the 15th significant digit of a number whose first digit is the power of ten
/// `exponent`: `5E(exponent - 15)`, from the exact powers of ten that a double holds.
fn half_unit(exponent: i32) -> f64 {
    const POWERS: &[f64] = &[
        1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16,
        1e17, 1e18, 1e19, 1e20, 1e21, 1e22,
    ];
    let power = exponent - 15;
    match usize::try_from(power.unsigned_abs()) {
        Ok(at) if at < POWERS.len() && power >= 0 => 5.0 * POWERS[at],
        Ok(at) if at < POWERS.len() => 5.0 / POWERS[at],
        // Beyond the exact powers, which only numbers far from 1 reach.
        _ => 5.0 * fmath::powi(10.0, power),
    }
}

pub(crate) fn add(a: f64, b: f64) -> f64 {
    if (a < 0.0) != (b < 0.0) && approx_equal(a.abs(), b.abs()) {
        0.0
    } else {
        a + b
    }
}

pub(crate) fn power(base: f64, exponent: f64) -> Result<f64, ErrorKind> {
    if same(base, 0.0) {
        return if same(exponent, 0.0) {
            Ok(1.0)
        } else if exponent < 0.0 {
            Err(ErrorKind::Num)
        } else if same(exponent % 2.0, 1.0) {
            // An odd power keeps the sign of a negative zero.
            Ok(0.0_f64.copysign(base))
        } else {
            Ok(0.0)
        };
    }
    if same(exponent, 0.0) {
        return Ok(1.0);
    }
    let result = if base < 0.0 && exponent.fract() != 0.0 {
        // A negative base has a real root when the exponent is the reciprocal of an odd integer.
        let reciprocal = 1.0 / exponent;
        let nearest = reciprocal.round();
        if (reciprocal - nearest).abs() > ROOT_TOLERANCE || same(nearest % 2.0, 0.0) {
            return Err(ErrorKind::Num);
        }
        -fmath::powf(-base, exponent)
    } else {
        fmath::powf(base, exponent)
    };
    if !result.is_finite() || result.abs() < f64::MIN_POSITIVE {
        return Err(ErrorKind::Num);
    }
    Ok(result)
}

fn arithmetic(op: Binary, a: &Value, b: &Value) -> Result<f64, ErrorKind> {
    let (a, b) = (number_of(a)?, number_of(b)?);
    let result = match op {
        Binary::Add => add(a, b),
        Binary::Subtract => add(a, -b),
        Binary::Multiply => a * b,
        Binary::Divide => {
            if same(b, 0.0) {
                return Err(ErrorKind::DivZero);
            }
            a / b
        }
        Binary::Power => power(a, b)?,
        _ => return Err(ErrorKind::Value),
    };
    if result.is_finite() {
        Ok(result)
    } else {
        Err(ErrorKind::Num)
    }
}

/// The letters of one character folded as the comparison for equality folds them, kept in the iterator so that no
/// text is built.
struct Folded {
    letters: [char; Self::MOST],
    at: usize,
    length: usize,
}

impl Folded {
    /// The most letters that one character folds to: up to three capitals, each up to three letters in lower case.
    const MOST: usize = 9;

    fn of(c: char, turkic: bool) -> Self {
        let mut folded = Self {
            letters: ['\0'; Self::MOST],
            at: 0,
            length: 0,
        };
        let mut push = |letter: char| {
            folded.letters[folded.length] = letter;
            folded.length += 1;
        };
        match c {
            'ß' | 'ẞ' => push('ß'),
            'i' if turkic => push('i'),
            'ı' if turkic => push('ı'),
            _ => {
                for capital in c.to_uppercase() {
                    match capital {
                        'I' if turkic => push('ı'),
                        'İ' if turkic => push('i'),
                        _ => capital.to_lowercase().for_each(&mut push),
                    }
                }
            }
        }
        folded
    }
}

impl Iterator for Folded {
    type Item = char;

    fn next(&mut self) -> Option<char> {
        let letter = self
            .letters
            .get(self.at)
            .filter(|_| self.at < self.length)?;
        self.at += 1;
        Some(*letter)
    }
}

/// The letters of the text folded as the comparison for equality folds them: each character in capitals and then
/// in lower case, with the full mappings (`ﬁ` is `fi`, `K` of Kelvin is `k`), the dotted and the dotless `i` of
/// Turkish and Azeri as their own letters, and `ß` kept apart from `SS`.
fn fold(text: &str, turkic: bool) -> impl Iterator<Item = char> + '_ {
    text.chars().flat_map(move |c| Folded::of(c, turkic))
}

/// How two values order: numbers (booleans are numbers) before texts. Texts that differ only in
/// case are the same order unless `sensitive`, which puts a lower case letter before its capital.
/// Without `sensitive` two texts are equal when they fold to the same letters (`i` and the dotless `ı`, which the
/// collation tells apart) and are not when they do not (`é` and `e` with the acute accent as a mark, which the
/// collation takes as one letter).
pub(crate) fn compare(a: &Value, b: &Value, sensitive: bool) -> std::cmp::Ordering {
    // Spares folding the letters of two texts that are the same.
    if let (Value::Text(x), Value::Text(y)) = (a, b)
        && x == y
    {
        return std::cmp::Ordering::Equal;
    }
    let found = order(a, b, sensitive);
    if let (false, Value::Text(x), Value::Text(y)) = (sensitive, a, b)
        && !(x.is_ascii() && y.is_ascii())
    {
        let turkic = crate::locale_scope::with(|locale| matches!(locale.language(), "tr" | "az"));
        let folded = fold(x, turkic).cmp(fold(y, turkic));
        if folded.is_eq() || found.is_eq() {
            return folded;
        }
    }
    found
}

/// How two values order by the collation of the locale, which is what `<`, `<=`, `>` and `>=` use.
fn order(a: &Value, b: &Value, sensitive: bool) -> std::cmp::Ordering {
    use std::cmp::Ordering;
    match (a, b) {
        (Value::Text(x), Value::Text(y)) => crate::collation::compare(x, y, sensitive),
        (Value::Text(x), Value::Empty | Value::EmptyResult) => {
            crate::collation::compare(x, "", sensitive)
        }
        (Value::Empty | Value::EmptyResult, Value::Text(y)) => {
            crate::collation::compare("", y, sensitive)
        }
        (Value::Text(_), _) => Ordering::Greater,
        (_, Value::Text(_)) => Ordering::Less,
        _ => {
            let (x, y) = (number_of(a).unwrap_or(0.0), number_of(b).unwrap_or(0.0));
            if approx_equal(x, y) {
                Ordering::Equal
            } else {
                x.partial_cmp(&y).unwrap_or(Ordering::Equal)
            }
        }
    }
}

pub(crate) type Node = Box<dyn Fn(&Site<'_>, &mut Frame) -> Operand>;

/// An expression made into closures: the tree is walked and the references are resolved once, in
/// [`compile`]. It calculates what [`evaluate`] does, in the sheet it was compiled for.
pub struct Compiled {
    node: Node,
    sheet: usize,
}

impl Compiled {
    /// The value of the expression in a single cell of `site`.
    #[must_use]
    pub fn evaluate(&self, site: &Site<'_>) -> Value {
        crate::datetext::use_system(site.workbook.date_system());
        crate::datetext::use_now(site.moment());
        crate::locale_scope::use_locale(site.workbook.locale());
        let _scope = crate::functions::begin_cell();
        crate::labels::forget();
        let site = &Site {
            sheet: self.sheet,
            ..*site
        };
        match self.evaluate_unfilled(site) {
            Value::Empty => Value::Number(0.0),
            value => value,
        }
    }

    /// The value of the expression where a reference to an empty cell stays empty, as a formula
    /// that gives one is empty for the formulas that read it.
    #[must_use]
    pub fn evaluate_unfilled(&self, site: &Site<'_>) -> Value {
        self.calculate(site, None).0
    }

    /// [`Compiled::evaluate_unfilled`] with what the functions that choose gave.
    #[must_use]
    pub fn evaluate_choosing(&self, site: &Site<'_>) -> (Value, Choices) {
        let (value, choices) = self.calculate(site, Some(Choices::default()));
        (value, choices.unwrap_or_default())
    }

    /// The value in a single cell, keeping in `choices` what the functions that choose give.
    fn calculate(&self, site: &Site<'_>, choices: Option<Choices>) -> (Value, Option<Choices>) {
        crate::datetext::use_system(site.workbook.date_system());
        crate::datetext::use_now(site.moment());
        crate::locale_scope::use_locale(site.workbook.locale());
        let _scope = crate::functions::begin_cell();
        crate::labels::forget();
        let site = &Site {
            sheet: self.sheet,
            ..*site
        };
        let mut frame = Frame {
            choices,
            ..Frame::default()
        };
        let operand = (self.node)(site, &mut frame);
        (site.scalar(operand), frame.choices)
    }

    /// The values of the expression as an array formula calculates them: the operators and the
    /// functions of values work item by item, and a result that is a single value is an array
    /// of one.
    #[must_use]
    pub fn evaluate_array(&self, site: &Site<'_>) -> Array {
        crate::datetext::use_system(site.workbook.date_system());
        crate::datetext::use_now(site.moment());
        crate::locale_scope::use_locale(site.workbook.locale());
        let _scope = crate::functions::begin_cell();
        crate::labels::forget();
        let site = &Site {
            sheet: self.sheet,
            ..*site
        };
        let mut frame = Frame {
            array: true,
            ..Frame::default()
        };
        let operand = (self.node)(site, &mut frame);
        if let Some(grid) = grid_of(site, &operand) {
            return Array {
                columns: grid.columns,
                values: grid.values,
            };
        }
        let value = match site.scalar(operand) {
            Value::Empty => Value::Number(0.0),
            value => value,
        };
        Array {
            columns: 1,
            values: vec![value],
        }
    }
}

/// The rectangle of cells that `compiled` gives at `site`, when it gives one rectangle.
pub(crate) fn referenced(compiled: &Compiled, site: &Site<'_>) -> Option<Resolved> {
    let _scope = crate::functions::begin_cell();
    let site = &Site {
        sheet: compiled.sheet,
        ..*site
    };
    match (compiled.node)(site, &mut Frame::default()) {
        Operand::Area(area) => Some(area),
        _ => None,
    }
}

/// The value of `expression` in a single cell of `site`, compiled and run once. A formula that is
/// calculated more than once is compiled once with [`compile`].
#[must_use]
pub fn evaluate(expression: &Expr, site: &Site<'_>) -> Value {
    let sheets: Vec<&str> = site.workbook.sheets().map(|view| view.name()).collect();
    compile(expression, &sheets, site.sheet).evaluate(site)
}

/// Compiles `expression`, which is in the sheet at `sheet` of a workbook whose sheets are called
/// `sheets`, in order. The result is valid for as long as the sheets keep their names and places.
#[must_use]
pub fn compile(expression: &Expr, sheets: &[&str], sheet: usize) -> Compiled {
    // An array that is not one is an error of the whole formula, wherever it is written.
    let node = match invalid_array(expression) {
        Some(code) => constant(error(ErrorKind::Other(code.into()))),
        None => node(expression, sheets, sheet),
    };
    Compiled { node, sheet }
}

pub(crate) fn constant(value: Operand) -> Node {
    Box::new(move |_, _| value.clone())
}

/// The value of a reference that is not there (`#REF!` alone, a sheet that the workbook lacks): a
/// name that is not found in XLSX, as `LibreOffice` reads it, and the error of a reference in ODS.
fn read_missing_reference() -> Node {
    Box::new(|site, _| {
        error(if site.dialect() == Dialect::OpenFormula {
            ErrorKind::Ref
        } else {
            ErrorKind::Name
        })
    })
}

/// What a reference to another document reads, from what the file keeps of it.
fn external_cells(reference: &Reference) -> Node {
    let area = reference.area;
    let named = reference
        .sheets
        .as_ref()
        .map_or_else(String::new, |sheets| sheets.first.clone());
    Box::new(move |site, _| {
        let Some((number, sheet)) = crate::linked::link_of(site.workbook, &named) else {
            return error(ErrorKind::Name);
        };
        // A link that the workbook lists without a cache holds no sheet.
        let empty = sheetrs_core::ExternalCache::default();
        let listed = site.workbook.external_link_numbered(number).is_some();
        let cache = site
            .workbook
            .external_cache(number)
            .or(listed.then_some(&empty));
        crate::linked::linked(cache, sheet, area)
    })
}

/// What a structured reference reads, which depends on the tables of the workbook and on the row
/// of the formula; the error of a formula that cannot be read for a table that is not there.
fn table_reference(table: String, specifier: String) -> Node {
    Box::new(move |site, frame| {
        let Some(kind) = crate::structured::expand_table(
            site.workbook,
            &table,
            &specifier,
            (site.cell, crate::structured::Place::Cell),
        ) else {
            return error(ErrorKind::Other("Err:509".into()));
        };
        let sheets: Vec<&str> = site.workbook.sheets().map(|view| view.name()).collect();
        let expression = Expr {
            before: String::new(),
            kind,
        };
        node(&expression, &sheets, site.sheet)(site, frame)
    })
}

fn node(expression: &Expr, sheets: &[&str], sheet: usize) -> Node {
    match &expression.kind {
        Kind::TableReference { table, specifier } => {
            table_reference(table.clone(), specifier.clone())
        }
        Kind::Number(number) => constant(Operand::Scalar(Value::Number(*number))),
        Kind::Text(text) => constant(Operand::Scalar(Value::Text(Arc::from(text.as_str())))),
        Kind::Boolean(flag) => constant(Operand::Scalar(Value::Bool(*flag))),
        Kind::Error(text) if text == "#REF!" => read_missing_reference(),
        Kind::Error(text) => constant(error(ErrorKind::from_text(text))),
        // `Missing!#REF!` is a name that is not found when the workbook has no such sheet.
        Kind::ReferenceError(Some(named)) => {
            let probe = Reference {
                sheets: Some(named.clone()),
                area: Area::Cell(Cell {
                    col: AxisRef {
                        index: 0,
                        absolute: false,
                    },
                    row: AxisRef {
                        index: 0,
                        absolute: false,
                    },
                }),
            };
            constant(error(if resolve(&probe, sheets, sheet).is_some() {
                ErrorKind::Ref
            } else {
                ErrorKind::Name
            }))
        }
        Kind::ReferenceError(None) => constant(error(ErrorKind::Ref)),
        Kind::Missing => constant(Operand::Scalar(Value::Empty)),
        Kind::Reference(reference) => match resolve(reference, sheets, sheet) {
            None if reference
                .sheets
                .as_ref()
                .is_some_and(|named| crate::linked::is_linked(&named.first)) =>
            {
                external_cells(reference)
            }
            None => read_missing_reference(),
            Some(area) => Box::new(move |site, _| {
                // A range that holds a cell that a `MULTIPLE.OPERATIONS` replaces is an error where it
                // is read.
                if site.reads_replaced(area) {
                    return error(ErrorKind::Other("Err:504".into()));
                }
                Operand::Area(area)
            }),
        },
        Kind::Name { text, .. } => {
            let text = text.clone();
            Box::new(move |site, frame| name(&text, site, frame))
        }
        Kind::Group(inner, _) => node(inner, sheets, sheet),
        Kind::Array(rows, _) => array_node(rows, sheets, sheet),
        Kind::Unary(signs, inner) => {
            // The sign next to the operand is applied first.
            let signs: Vec<_> = signs.iter().rev().map(|sign| sign.operator).collect();
            let inner = node(inner, sheets, sheet);
            Box::new(move |site, frame| {
                signs.iter().fold(inner(site, frame), |operand, &unary| {
                    if frame.array
                        && let Some(result) =
                            map_items(&operand, site, frame.inline_only, |value| {
                                unary_value(unary, value.clone())
                            })
                    {
                        return result;
                    }
                    Operand::Scalar(unary_value(unary, site.scalar(operand)))
                })
            })
        }
        Kind::Percent(inner, signs) => {
            let (inner, count) = (node(inner, sheets, sheet), signs.len());
            Box::new(move |site, frame| {
                (0..count).fold(inner(site, frame), |operand, _| {
                    if frame.array
                        && let Some(result) =
                            map_items(&operand, site, frame.inline_only, percent_value)
                    {
                        return result;
                    }
                    Operand::Scalar(percent_value(&site.scalar(operand)))
                })
            })
        }
        Kind::Chain { first, links } => {
            keeping_range(chain_node(first, links, sheets, sheet), links)
        }
        Kind::Call {
            function,
            arguments,
            ..
        } => choosing(
            call_node(function, arguments, sheets, sheet),
            function,
            arguments,
        ),
    }
}

/// `chain`, keeping the cells it gives when a `:` builds a range in it.
fn keeping_range(chain: Node, links: &[Link]) -> Node {
    if links.iter().any(|link| link.operator == Binary::Range) {
        keeping(chain, links.as_ptr() as usize)
    } else {
        chain
    }
}

/// What a step of a chain does with the value of the steps before it.
enum Step {
    /// The operator is applied to that value and the one of the operand.
    Apply {
        operator: Binary,
        operand: Node,
        /// Whether the chain so far is a name that is not found at the start of a union.
        unknown_first: bool,
    },
    /// A number or an error written as an operand of an intersection is a missing operator.
    MissingOperator,
}

/// The node of a chain of operators, which applies its steps one after another.
fn chain_node(first: &Expr, links: &[Link], sheets: &[&str], sheet: usize) -> Node {
    let mut steps = Vec::with_capacity(links.len());
    // The operand before the operator, which only the first step has as it was written.
    let mut written = Some(first);
    for link in links {
        let (operator, right) = (link.operator, &link.operand);
        let left = written.take();
        if operator == Binary::Intersection
            && (left.is_some_and(Expr::is_number_or_error) || right.is_number_or_error())
        {
            steps.push(Step::MissingOperator);
            continue;
        }
        // A name that is not found at the start of a union is `#NAME?`, where an error written
        // there is a missing operator.
        let unknown_first = matches!(operator, Binary::Union | Binary::List)
            && left.is_some_and(|left| match &left.kind {
                Kind::Name { defined: false, .. } | Kind::ReferenceError(None) => true,
                Kind::Error(text) => text == "#REF!",
                _ => false,
            });
        steps.push(Step::Apply {
            operator,
            operand: node(right, sheets, sheet),
            unknown_first,
        });
    }
    let first = node(first, sheets, sheet);
    Box::new(move |site, frame| {
        steps
            .iter()
            .fold(first(site, frame), |so_far, step| match step {
                Step::MissingOperator => error(ErrorKind::Other("Err:509".into())),
                Step::Apply {
                    operator,
                    operand,
                    unknown_first,
                } => {
                    let second = operand(site, frame);
                    if *unknown_first && !matches!(second, Operand::Scalar(Value::Error(_))) {
                        return error(ErrorKind::Name);
                    }
                    combine(
                        *operator,
                        so_far,
                        second,
                        site,
                        (frame.array, frame.inline_only),
                    )
                }
            })
    })
}

/// The error of an array written in a formula that is not one: `Err:533` when it holds another anywhere in it, and
/// `Err:539` when its rows differ in size or an item is an error or is not a constant.
fn array_fault(rows: &[Vec<(Expr, String)>]) -> Option<&'static str> {
    let mut items = rows.iter().flatten().map(|(item, _)| item);
    let holds_array = |item: &Expr| {
        let mut found = false;
        crate::visit(item, &mut |kind| found |= matches!(kind, Kind::Array(..)));
        found
    };
    if items.clone().any(holds_array) {
        return Some("Err:533");
    }
    let uneven = rows.windows(2).any(|pair| pair[0].len() != pair[1].len());
    (uneven || items.any(|item| matches!(item.kind, Kind::Error(_)) || !is_array_constant(item)))
        .then_some("Err:539")
}

/// The error of the first array that is not one anywhere in `expression`: the oracle cannot compile
/// it, so the calls that look at errors do not catch it.
fn invalid_array(expression: &Expr) -> Option<&'static str> {
    match &expression.kind {
        Kind::Call { arguments, .. } => arguments
            .iter()
            .find_map(|argument| invalid_array(&argument.value)),
        Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => {
            invalid_array(inner)
        }
        Kind::Chain { first, links } => invalid_array(first)
            .or_else(|| links.iter().find_map(|link| invalid_array(&link.operand))),
        Kind::Array(rows, _) => array_fault(rows),
        _ => None,
    }
}

/// The arguments of a call of `name` that the oracle compiles as the ones that look at errors and
/// types: the first of `IFERROR` and of the functions of one value that test a kind (`ISNUMBER`,
/// `TYPE`, `ERROR.TYPE`), and every one of `COUNT` and `COUNTA`; `None` for any other function.
fn trapped_arguments<'a>(
    name: &str,
    arguments: &'a [crate::ast::Argument],
) -> Option<&'a [crate::ast::Argument]> {
    match name {
        "IFERROR" | "ISERROR" | "ISNA" | "ISERR" | "ISNUMBER" | "ISTEXT" | "ISLOGICAL"
        | "ISREF" | "ISNONTEXT" | "ISBLANK" | "ISFORMULA" | "ERROR.TYPE" | "ERRORTYPE" | "TYPE" => {
            Some(&arguments[..arguments.len().min(1)])
        }
        "COUNT" | "COUNTA" => Some(arguments),
        _ => None,
    }
}

/// Whether `expression` has, anywhere in it, what the oracle cannot compile inside the calls that
/// look at errors: a function that does not exist called with arguments, a union with an error
/// written as one of its operands, or an intersection with a number or an error written as one.
fn compiles_to_trap(expression: &Expr) -> bool {
    calls_unknown_with_arguments(expression) || has_misplaced_operand(expression)
}

fn has_misplaced_operand(expression: &Expr) -> bool {
    match &expression.kind {
        Kind::Call { arguments, .. } => arguments
            .iter()
            .any(|argument| has_misplaced_operand(&argument.value)),
        Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => {
            has_misplaced_operand(inner)
        }
        Kind::Chain { first, links } => {
            let mut written = Some(first.as_ref());
            has_misplaced_operand(first)
                || links.iter().any(|link| {
                    let (left, right) = (written.take(), &link.operand);
                    (matches!(link.operator, Binary::Union | Binary::List)
                        && (left.is_some_and(|left| matches!(left.kind, Kind::Error(_)))
                            || matches!(right.kind, Kind::Error(_))))
                        || (link.operator == Binary::Intersection
                            && (left.is_some_and(Expr::is_number_or_error)
                                || right.is_number_or_error()))
                        || has_misplaced_operand(right)
                })
        }
        _ => false,
    }
}

/// Whether `expression` has a function that does not exist, or a name that is not found, that is not
/// inside a call that the oracle compiles as one that looks at errors.
fn reads_unknown_outside_traps(expression: &Expr) -> bool {
    match &expression.kind {
        Kind::Name { defined: false, .. } => true,
        Kind::Call {
            function,
            arguments,
            ..
        } => match function {
            Function::Unknown(_) => true,
            Function::Known(name) if trapped_arguments(name, arguments).is_some() => false,
            _ => arguments
                .iter()
                .any(|argument| reads_unknown_outside_traps(&argument.value)),
        },
        Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => {
            reads_unknown_outside_traps(inner)
        }
        Kind::Chain { first, links } => {
            reads_unknown_outside_traps(first)
                || links
                    .iter()
                    .any(|link| reads_unknown_outside_traps(&link.operand))
        }
        _ => false,
    }
}

/// Whether `expression` calls, anywhere in it, a function that does not exist with arguments.
fn calls_unknown_with_arguments(expression: &Expr) -> bool {
    match &expression.kind {
        Kind::Call {
            function,
            arguments,
            ..
        } => {
            (matches!(function, Function::Unknown(_)) && !arguments.is_empty())
                || arguments
                    .iter()
                    .any(|argument| calls_unknown_with_arguments(&argument.value))
        }
        Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => {
            calls_unknown_with_arguments(inner)
        }
        Kind::Chain { first, links } => {
            calls_unknown_with_arguments(first)
                || links
                    .iter()
                    .any(|link| calls_unknown_with_arguments(&link.operand))
        }
        Kind::Array(rows, _) => rows
            .iter()
            .flatten()
            .any(|(item, _)| calls_unknown_with_arguments(item)),
        _ => false,
    }
}

/// Whether the last operator of `expression` is an intersection with `#REF!` written as one of its
/// operands.
fn intersects_a_reference_error(expression: &Expr) -> bool {
    let is_reference_error =
        |side: &Expr| matches!(&side.kind, Kind::Error(text) if text == "#REF!");
    let Kind::Chain { first, links } = &expression.kind else {
        return false;
    };
    links.split_last().is_some_and(|(last, before)| {
        last.operator == Binary::Intersection
            && (is_reference_error(&last.operand) || before.is_empty() && is_reference_error(first))
    })
}

/// Whether an expression is an operator or a call of a function of one value, which write an array
/// item by item when an operand is one.
fn writes_items(expression: &Expr) -> bool {
    match &expression.kind {
        Kind::Unary(..) | Kind::Percent(..) | Kind::Chain { .. } => true,
        Kind::Group(inner, _) => writes_items(inner),
        Kind::Call {
            function: Function::Known(name),
            ..
        } => crate::functions::lookup(name).is_some_and(|spec| spec.maps),
        _ => false,
    }
}

/// Whether the function `name` folds what its arguments stand for, so that the oracle calculates the arrays
/// written in them item by item (see [`Frame::inline_only`]).
fn folds_arrays(name: &str) -> bool {
    matches!(
        name,
        "SUM"
            | "CONCAT"
            | "TEXTJOIN"
            | "SUMSQ"
            | "PRODUCT"
            | "AVERAGE"
            | "MIN"
            | "MAX"
            | "COUNT"
            | "COUNTA"
            | "MEDIAN"
            | "STDEV"
            | "STDEVP"
            | "VAR"
            | "VARP"
            | "SUBTOTAL"
            | "GEOMEAN"
            | "LARGE"
            | "SMALL"
            | "STDEV.S"
            | "STDEV.P"
            | "VAR.S"
            | "VAR.P"
            | "STDEVA"
            | "STDEVPA"
            | "VARA"
            | "VARPA"
            | "AVEDEV"
            | "DEVSQ"
            | "HARMEAN"
            | "KURT"
            | "SKEW"
            | "SKEWP"
            | "AVERAGEA"
            | "MAXA"
            | "MINA"
            | "MODE"
            | "MODE.SNGL"
            | "TRIMMEAN"
            | "PERCENTILE"
            | "PERCENTILE.INC"
            | "PERCENTILE.EXC"
            | "QUARTILE"
            | "QUARTILE.INC"
            | "QUARTILE.EXC"
            | "PERCENTRANK"
            | "PERCENTRANK.INC"
            | "PERCENTRANK.EXC"
            | "CORREL"
            | "PEARSON"
            | "SLOPE"
            | "INTERCEPT"
            | "RSQ"
            | "COVAR"
            | "COVARIANCE.P"
            | "COVARIANCE.S"
            | "STEYX"
    )
}

/// The sheet of the reference to another document that `expression` is, in parentheses or not.
fn linked_sheet_of(expression: &Expr) -> Option<String> {
    match &expression.kind {
        Kind::Group(inner, _) => linked_sheet_of(inner),
        Kind::Reference(reference) => reference
            .sheets
            .as_ref()
            .filter(|named| crate::linked::is_linked(&named.first))
            .map(|named| named.first.clone()),
        _ => None,
    }
}

fn call_node(
    function: &Function,
    arguments: &[crate::ast::Argument],
    sheets: &[&str],
    sheet: usize,
) -> Node {
    let name = match function {
        Function::Known(name) => name,
        // A function that Excel did not know is an add-in that is not there in XLSX, and a name
        // that is not found in ODS, which has no add-in for it.
        Function::UserDefined(_) => {
            return Box::new(|site, _| {
                error(if site.dialect() == Dialect::OpenFormula {
                    ErrorKind::Name
                } else {
                    ErrorKind::Other("#ADDIN?".into())
                })
            });
        }
        Function::Unknown(_) => return constant(error(ErrorKind::Name)),
    };
    if name == "LET" {
        return let_node(arguments, sheets, sheet);
    }
    // The oracle gives the type of a number for any reference to another document, whatever it holds.
    // A number that no link has is an error to it.
    if name == "TYPE"
        && let [argument] = arguments
        && let Some(named) = linked_sheet_of(&argument.value)
    {
        return Box::new(move |site, _| {
            let listed =
                crate::linked::link_of(site.workbook, &named).is_some_and(|(number, _)| {
                    site.workbook.external_link_numbered(number).is_some()
                        || site.workbook.external_cache(number).is_some()
                });
            Operand::Scalar(Value::Number(if listed { 1.0 } else { 16.0 }))
        });
    }
    // `#REF!` as an operand of an intersection that is the argument of a call is a wrong parameter.
    if arguments
        .iter()
        .any(|argument| intersects_a_reference_error(&argument.value))
    {
        return constant(error(ErrorKind::Other("Err:508".into())));
    }
    // The oracle cannot compile a function that does not exist, called with arguments, or a union with
    // an error among its operands, inside the calls that look at what their arguments are: the whole
    // formula is a missing operator. A name or a function that does not exist after the first argument
    // of `IFERROR` is read first and gives `#NAME?`.
    if let Some(looked_at) = trapped_arguments(name, arguments)
        && looked_at
            .iter()
            .any(|argument| compiles_to_trap(&argument.value))
        && !(name == "IFERROR"
            && arguments
                .get(1)
                .is_some_and(|argument| reads_unknown_outside_traps(&argument.value)))
    {
        return constant(error(ErrorKind::Other("Err:509".into())));
    }
    // An error written in the call is a wrong parameter for these functions, where the error of a cell or of a
    // calculation is the error of the call; the fourth argument of `XLOOKUP` is read only when it is needed.
    if matches!(
        name.as_str(),
        "ISEVEN" | "ISODD" | "XMATCH" | "LOOKUP" | "XLOOKUP"
    ) && arguments.iter().enumerate().any(|(at, argument)| {
        // The error `#REF!` as a constant is a `#ref!` that was loaded: a name that is not found.
        // `XLOOKUP` takes it as any error.
        matches!(&argument.value.kind, Kind::Error(text) if text != "#REF!" || name == "XLOOKUP")
            && !(name == "XLOOKUP" && at == 3)
    }) {
        return constant(error(ErrorKind::Other("Err:504".into())));
    }
    let Some(spec) = crate::functions::lookup(name) else {
        return constant(error(ErrorKind::Name));
    };
    let nodes: Vec<Node> = arguments
        .iter()
        .map(|argument| node(&argument.value, sheets, sheet))
        .collect();
    let missing: Vec<bool> = arguments
        .iter()
        .map(|argument| matches!(argument.value.kind, Kind::Missing))
        .collect();
    // The functions that fold what their arguments stand for evaluate them in array mode: a function
    // of one value called with an array writes an array, which the fold then takes item by item.
    // `ROWS`, `COLUMNS` and `INDEX` take what a function of one value or an operator writes for an array
    // as the array it is.
    let forces_array = folds_arrays(name)
        || (matches!(name.as_str(), "ROWS" | "COLUMNS" | "INDEX")
            && arguments
                .first()
                .is_some_and(|argument| writes_items(&argument.value)));
    let forces_all = name == "SUMPRODUCT";
    Box::new(move |site, frame| {
        let (outer, outer_inline) = (frame.array, frame.inline_only);
        if forces_all {
            frame.array = true;
            frame.inline_only = false;
        } else if forces_array && !outer {
            frame.array = true;
            frame.inline_only = true;
        }
        let result = crate::functions::call(
            &spec,
            &mut crate::functions::Args {
                site,
                nodes: &nodes,
                missing: &missing,
                fixed: &[],
                frame,
            },
        );
        frame.array = outer;
        frame.inline_only = outer_inline;
        result
    })
}

/// `node`, the call of `function`, keeping what it gave when the function chooses it.
fn choosing(node: Node, function: &Function, arguments: &[crate::ast::Argument]) -> Node {
    let chooses = matches!(function, Function::Known(name) if matches!(
        name.as_str(),
        "IF" | "IFS" | "SWITCH" | "IFERROR" | "IFNA" | "CHOOSE" | "INDEX" | "OFFSET" | "INDIRECT"
            | "XLOOKUP"
    ));
    if chooses {
        keeping(node, arguments.as_ptr() as usize)
    } else {
        node
    }
}

/// `node`, keeping what it gives under the key `call` in the choices of the calculation.
fn keeping(node: Node, call: usize) -> Node {
    Box::new(move |site, frame| {
        let result = node(site, frame);
        let taken = frame.taken.take();
        if let Some(choices) = &mut frame.choices {
            let area = match &result {
                Operand::Area(area) => Some(*area),
                _ => None,
            };
            choices.0.push(Choice { call, area, taken });
        }
        result
    })
}

/// `LET`: the names and the values bound to them, then the expression that uses them. A first
/// argument of a pair that is not a name binds nothing.
fn let_node(arguments: &[crate::ast::Argument], sheets: &[&str], sheet: usize) -> Node {
    let count = arguments.len();
    if count < 3 || count.is_multiple_of(2) {
        return constant(error(ErrorKind::Other("Err:511".into())));
    }
    let bindings: Vec<(Option<String>, Node)> = arguments[..count - 1]
        .chunks(2)
        .map(|pair| {
            let name = match &pair[0].value.kind {
                Kind::Name { text, .. } => Some(text.clone()),
                _ => None,
            };
            (name, node(&pair[1].value, sheets, sheet))
        })
        .collect();
    let body = node(&arguments[count - 1].value, sheets, sheet);
    Box::new(move |site, frame| {
        let outer = frame.bindings.len();
        for (name, value) in &bindings {
            let operand = value(site, frame);
            if let Some(name) = name {
                frame.bindings.push((name.clone(), operand));
            }
        }
        let result = body(site, frame);
        frame.bindings.truncate(outer);
        result
    })
}

/// Whether an item of an array written in a formula is a constant: a number with a sign, a text, a
/// boolean or nothing. Any other expression is not allowed there.
fn is_array_constant(expression: &Expr) -> bool {
    match &expression.kind {
        Kind::Number(_) | Kind::Text(_) | Kind::Boolean(_) | Kind::Missing => true,
        Kind::Unary(signs, inner) => signs.len() == 1 && matches!(inner.kind, Kind::Number(_)),
        Kind::Call {
            function: Function::Known(name),
            arguments,
            ..
        } => arguments.is_empty() && matches!(name.as_str(), "TRUE" | "FALSE"),
        _ => false,
    }
}

/// The node of an inline array.
fn array_node(rows: &[Vec<(Expr, String)>], sheets: &[&str], sheet: usize) -> Node {
    if let Some(code) = array_fault(rows) {
        return constant(error(ErrorKind::Other(code.into())));
    }
    let rows: Vec<Vec<Node>> = rows
        .iter()
        .map(|row| {
            row.iter()
                .map(|(item, _)| node(item, sheets, sheet))
                .collect()
        })
        .collect();
    Box::new(move |site, frame| {
        assemble(
            rows.iter()
                .map(|row| {
                    row.iter()
                        .map(|item| {
                            let operand = item(site, frame);
                            site.scalar(operand)
                        })
                        .collect()
                })
                .collect(),
        )
    })
}

/// The text of the formula of the cell at `pos` of the sheet `sheet`, in the syntax `LibreOffice`
/// shows it in (`SUM(A1,B1)`, `$Sheet2.A1`, `SUM(A1;1,5)` in a locale with a decimal comma),
/// without the `=`; `None` for a cell that holds no formula or whose formula is not read.
#[must_use]
pub fn formula_text(workbook: &Workbook, sheet: usize, pos: CellPos) -> Option<String> {
    let view = workbook.sheets().nth(sheet)?;
    let cell = view.get(pos)?;
    let (text, rows, columns) = match cell.formula? {
        sheetrs_core::FormulaRef::Text(text) => (text, 0, 0),
        sheetrs_core::FormulaRef::Shared { index } => {
            let anchor = view.shared_anchor(index)?;
            let sheetrs_core::FormulaRef::Text(text) = view.get(anchor)?.formula? else {
                return None;
            };
            (
                text,
                i64::from(pos.row) - i64::from(anchor.row),
                i64::from(pos.col) - i64::from(anchor.col),
            )
        }
    };
    let names: Vec<&str> = workbook.names().iter().map(|n| n.name.as_str()).collect();
    let dialect = dialect_of(workbook);
    let body = match workbook.formula_grammar() {
        FormulaGrammar::Ooxml => text,
        FormulaGrammar::Native => text.strip_prefix('=').unwrap_or(text),
        FormulaGrammar::OpenFormula => text.strip_prefix("of:=")?,
    };
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let expression = crate::parse_as_loaded(body, dialect, context).ok()?;
    Some(crate::print::print_native_with(
        &crate::shift(&expression, rows, columns),
        workbook.locale().decimal(),
    ))
}

/// The dialect that the formulas of `workbook` are written in.
fn dialect_of(workbook: &Workbook) -> Dialect {
    match workbook.formula_grammar() {
        FormulaGrammar::OpenFormula => Dialect::OpenFormula,
        FormulaGrammar::Ooxml | FormulaGrammar::Native => Dialect::Ooxml,
    }
}

#[cfg(test)]
mod half_unit_tests {
    use super::half_unit;

    fn close(value: f64, expected: f64) -> bool {
        (value - expected).abs() <= expected * 1e-14
    }

    /// The three ways of reaching the unit: a power of ten of the table above 1, one below 1, and one past
    /// the table on each side.
    #[test]
    fn half_unit_of_the_exponent_15_is_5() {
        assert!(half_unit(15).to_bits() == 5.0_f64.to_bits(), "1E15");
    }

    #[test]
    fn half_unit_of_the_exponent_20_is_5e5() {
        assert!(half_unit(20).to_bits() == 5e5_f64.to_bits(), "1E20");
    }

    #[test]
    fn half_unit_of_the_exponent_10_is_5e_5() {
        assert!(half_unit(10).to_bits() == 5e-5_f64.to_bits(), "1E10");
    }

    #[test]
    fn half_unit_of_a_negative_exponent_is_close_to_its_value() {
        assert!(close(half_unit(-20), 5e-35), "1E-20");
    }

    #[test]
    fn half_unit_of_an_exponent_beyond_the_table_is_close_to_its_value() {
        assert!(close(half_unit(40), 5e25), "1E40");
    }
}

#[cfg(test)]
mod order_tests {
    use std::cmp::Ordering;
    use std::sync::Arc;

    use sheetrs_core::{Locale, Value};

    use super::compare;

    /// Every text of up to `length` letters of `alphabet`, the empty one included.
    fn texts(alphabet: &[&str], length: usize) -> Vec<String> {
        let mut found = vec![String::new()];
        let mut last = vec![String::new()];
        for _ in 0..length {
            last = last
                .iter()
                .flat_map(|text| alphabet.iter().map(move |letter| format!("{text}{letter}")))
                .collect();
            found.extend(last.iter().cloned());
        }
        found
    }

    /// How each text orders against each other, by `order`.
    fn matrix(words: &[String], order: &dyn Fn(&str, &str) -> Ordering) -> Vec<Vec<Ordering>> {
        words
            .iter()
            .map(|a| words.iter().map(|b| order(a, b)).collect())
            .collect()
    }

    /// What breaks the laws of an order.
    struct Breaks {
        pairs: Vec<(usize, usize)>,
        triples: Vec<(usize, usize, usize)>,
    }

    /// The pairs of `matrix` that are not the same order both ways, and the triples with `a <= b <= c` and
    /// `a > c`, as the indexes of the texts.
    fn broken(matrix: &[Vec<Ordering>]) -> Breaks {
        let mut pairs = Vec::new();
        let mut triples = Vec::new();
        for (a, row) in matrix.iter().enumerate() {
            for (b, found) in row.iter().enumerate() {
                if *found != matrix[b][a].reverse() {
                    pairs.push((a, b));
                }
                if found.is_le() {
                    triples.extend(
                        (0..matrix.len())
                            .filter(|c| matrix[b][*c].is_le() && row[*c].is_gt())
                            .map(|c| (a, b, c)),
                    );
                }
            }
        }
        Breaks { pairs, triples }
    }

    /// How the collation and `compare` order each pair of the texts of a set.
    struct Orders {
        collated: Vec<Vec<Ordering>>,
        compared: Vec<Vec<Ordering>>,
    }

    /// Calls `check` with the tag, the texts and the orders of each set of texts, in each locale and with and without
    /// regard to case, and collects what it reports.
    fn in_each_case(mut check: impl FnMut(&str, &[String], &Orders) -> Vec<String>) -> Vec<String> {
        let letters = [
            "i", "I", "\u{131}", "\u{130}", "z", "Z", "\u{17e}", "e", "\u{e9}", "\u{301}",
            "\u{30c}", "\u{307}",
        ];
        let sets = [
            texts(&letters, 2),
            texts(&["i", "\u{131}", "\u{130}", "z", "\u{307}"], 3),
        ];
        let mut found = Vec::new();
        for tag in [
            "en-US", "tr-TR", "az-AZ", "cs-CZ", "hr-HR", "lt-LT", "da-DK",
        ] {
            let Ok(locale) = Locale::from_tag(tag) else {
                found.push(format!("{tag}: no locale"));
                continue;
            };
            crate::locale_scope::use_locale(&Arc::new(locale));
            for sensitive in [false, true] {
                for words in &sets {
                    let orders = Orders {
                        collated: matrix(words, &|a, b| crate::collation::compare(a, b, sensitive)),
                        compared: matrix(words, &|a, b| {
                            compare(&Value::Text(a.into()), &Value::Text(b.into()), sensitive)
                        }),
                    };
                    found.extend(check(tag, words, &orders));
                }
            }
        }
        found
    }

    /// The first pair and the first triple of `matrix` that break the laws of an order, as messages.
    fn breaks_of(
        label: &str,
        words: &[String],
        matrix: &[Vec<Ordering>],
    ) -> (Vec<String>, Vec<String>) {
        let Breaks { pairs, triples } = broken(matrix);
        let pair = pairs.first().map(|(a, b)| {
            format!(
                "{label} {:?} {:?} not the same both ways",
                words[*a], words[*b]
            )
        });
        let triple = triples.first().map(|(a, b, c)| {
            format!(
                "{label} {:?} <= {:?} <= {:?} but not {:?} <= {:?}",
                words[*a], words[*b], words[*c], words[*a], words[*c]
            )
        });
        (pair.into_iter().collect(), triple.into_iter().collect())
    }

    /// The collation puts two texts in the same order from either one.
    #[test]
    fn collation_orders_a_pair_of_texts_the_same_both_ways() {
        let found = in_each_case(|tag, words, orders| {
            breaks_of(&format!("{tag} collation"), words, &orders.collated).0
        });
        assert!(found.is_empty(), "\n{}", found.join("\n"));
    }

    /// The collation is transitive: a text below or equal to another that is below or equal to a third is below or
    /// equal to the third.
    #[test]
    fn collation_is_transitive() {
        let found = in_each_case(|tag, words, orders| {
            breaks_of(&format!("{tag} collation"), words, &orders.collated).1
        });
        assert!(found.is_empty(), "\n{}", found.join("\n"));
    }

    /// `compare` puts two texts in the same order from either one.
    #[test]
    fn compare_orders_a_pair_of_texts_the_same_both_ways() {
        let found = in_each_case(|tag, words, orders| {
            breaks_of(&format!("{tag} compare"), words, &orders.compared).0
        });
        assert!(found.is_empty(), "\n{}", found.join("\n"));
    }

    /// `compare` follows the collation except that texts that fold to the same letters are equal, as the oracle has
    /// them (`ı` and `i` are equal, `i` sorts before `İ` and `ı` after it): a triple that breaks transitivity has a
    /// pair that `compare` takes as equal and the collation orders.
    #[test]
    fn folded_equality_is_the_only_break_of_transitivity_of_compare() {
        let found = in_each_case(|tag, words, orders| {
            let Orders { collated, compared } = orders;
            let linked = |x: usize, y: usize| compared[x][y].is_eq() && collated[x][y].is_ne();
            broken(compared)
                .triples
                .into_iter()
                .find(|&(a, b, c)| !(linked(a, b) || linked(b, c)))
                .map(|(a, b, c)| {
                    format!(
                        "{tag} compare {:?} <= {:?} <= {:?} but not {:?} <= {:?}",
                        words[a], words[b], words[c], words[a], words[c]
                    )
                })
                .into_iter()
                .collect()
        });
        assert!(found.is_empty(), "\n{}", found.join("\n"));
    }

    /// Texts that `compare` takes as equal and that are written differently are equal to the same texts.
    #[test]
    fn texts_that_compare_equal_are_equal_to_the_same_texts() {
        let found = in_each_case(|tag, words, orders| {
            let compared = &orders.compared;
            let mut found = Vec::new();
            for a in 0..words.len() {
                for b in 0..words.len() {
                    let differs = compared[a][b].is_eq()
                        && words[a] != words[b]
                        && (0..words.len())
                            .any(|c| compared[a][c].is_eq() != compared[b][c].is_eq());
                    if differs {
                        found.push(format!(
                            "{tag} compare {:?} = {:?} but they are not equal to the same texts",
                            words[a], words[b]
                        ));
                    }
                }
            }
            found
        });
        assert!(found.is_empty(), "\n{}", found.join("\n"));
    }
}
