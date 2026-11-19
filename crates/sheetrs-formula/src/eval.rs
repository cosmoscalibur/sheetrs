//! The value of an expression: [`compile`] makes the tree into closures, which are run for each
//! calculation.

use std::sync::Arc;

use sheetrs_core::{CellPos, ErrorKind, FormulaGrammar, Value, ValueRef, Workbook};

use crate::ast::{Binary, Expr, Function, Kind, Unary};
use crate::resolve::{Resolved, find_name, resolve};
use crate::{Context, Dialect, parse};

/// How close to an odd integer the reciprocal of a fractional exponent must be for a negative
/// base to have a root. The oracle takes `0.333333333333333` and not `0.3333333`; the limit between
/// them is not observed.
const ROOT_TOLERANCE: f64 = 1e-12;

/// The relative size under which two numbers that are added or compared are taken as equal: the
/// result of a subtraction that small is zero.
const EQUAL_UNDER: f64 = 1.0 / (16_777_216.0 * 16_777_216.0);

/// The place where a formula is calculated: the workbook, and the sheet and cell that hold it.
#[derive(Debug, Clone, Copy)]
pub struct Site<'a> {
    /// The workbook whose cells the formula reads.
    pub workbook: &'a Workbook,
    /// The position of the sheet of the formula.
    pub sheet: usize,
    /// The cell of the formula.
    pub cell: CellPos,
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
    pub(crate) fn cell_value(&self, sheet: usize, row: u32, column: u32) -> Value {
        self.workbook
            .sheets()
            .nth(sheet)
            .and_then(|view| view.get(CellPos { row, col: column }))
            .map_or(Value::Empty, |cell| owned(cell.value))
    }

    /// Whether a cell holds a formula.
    pub(crate) fn holds_formula(&self, sheet: usize, row: u32, column: u32) -> bool {
        self.workbook
            .sheets()
            .nth(sheet)
            .and_then(|view| view.get(CellPos { row, col: column }))
            .is_some_and(|cell| cell.formula.is_some())
    }

    /// The text of the formula of a cell, in the syntax `LibreOffice` shows; `None` for a cell that
    /// holds no formula or whose formula is not read.
    pub(crate) fn formula_text(&self, sheet: usize, row: u32, column: u32) -> Option<String> {
        let view = self.workbook.sheets().nth(sheet)?;
        let cell = view.get(CellPos { row, col: column })?;
        let (text, rows, columns) = match cell.formula? {
            sheetrs_core::FormulaRef::Text(text) => (text, 0, 0),
            sheetrs_core::FormulaRef::Shared { index } => {
                let anchor = view.shared_anchor(index)?;
                let sheetrs_core::FormulaRef::Text(text) = view.get(anchor)?.formula? else {
                    return None;
                };
                (
                    text,
                    i64::from(row) - i64::from(anchor.row),
                    i64::from(column) - i64::from(anchor.col),
                )
            }
        };
        let names: Vec<&str> = self
            .workbook
            .names()
            .iter()
            .map(|n| n.name.as_str())
            .collect();
        let expression = parse(text, self.dialect(), Context { names: &names }).ok()?;
        Some(crate::print_native(&crate::shift(
            &expression,
            rows,
            columns,
        )))
    }

    fn dialect(&self) -> Dialect {
        match self.workbook.formula_grammar() {
            FormulaGrammar::OpenFormula => Dialect::OpenFormula,
            FormulaGrammar::Ooxml | FormulaGrammar::Native => Dialect::Ooxml,
        }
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
            (Some(row), Some(column)) => self.cell_value(sheet, row, column),
            _ => Value::Error(ErrorKind::Value),
        }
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

fn name(text: &str, site: &Site<'_>, trail: &mut Vec<usize>) -> Operand {
    let names = site.workbook.names();
    let defined: Vec<(&str, Option<usize>)> = names
        .iter()
        .map(|name| (name.name.as_str(), name.scope))
        .collect();
    let Some(found) = find_name(text, site.sheet, &defined) else {
        return error(ErrorKind::Name);
    };
    if trail.contains(&found) {
        return error(ErrorKind::Other("Err:522".into()));
    }
    let Ok(expression) = parse(
        &names[found].expression,
        site.dialect(),
        Context {
            names: &defined.iter().map(|(name, _)| *name).collect::<Vec<_>>(),
        },
    ) else {
        return error(ErrorKind::Name);
    };
    let sheets: Vec<&str> = site.workbook.sheets().map(|view| view.name()).collect();
    let body = node(&expression, &sheets, site.sheet);
    trail.push(found);
    let result = body(site, trail);
    trail.pop();
    result
}

fn percent_value(value: &Value) -> Value {
    match number_of(value) {
        Ok(number) => Value::Number(number / 100.0),
        Err(kind) => Value::Error(kind),
    }
}

fn unary_value(unary: Unary, value: Value) -> Value {
    match unary {
        Unary::Plus => value,
        Unary::Negate => match number_of(&value) {
            Ok(number) => Value::Number(-number),
            Err(kind) => Value::Error(kind),
        },
    }
}

/// The result of an operator on its two operands.
fn combine(op: Binary, first: Operand, second: Operand, site: &Site<'_>) -> Operand {
    match op {
        Binary::Intersection => return intersection(&first, &second),
        Binary::Union => return union(&first, &second),
        Binary::Range => return spanning(first, second),
        _ => {}
    }
    if matches!(first, Operand::Areas(_)) || matches!(second, Operand::Areas(_)) {
        return error(ErrorKind::Other("Err:504".into()));
    }
    let (a, b) = (site.scalar(first), site.scalar(second));
    if let Value::Error(kind) = &a {
        return error(kind.clone());
    }
    if let Value::Error(kind) = &b {
        return error(kind.clone());
    }
    Operand::Scalar(match op {
        Binary::Concat => Value::Text(Arc::from(format!("{}{}", text_of(&a), text_of(&b)))),
        Binary::Equal => Value::Bool(compare(&a, &b).is_eq()),
        Binary::NotEqual => Value::Bool(compare(&a, &b).is_ne()),
        Binary::Less => Value::Bool(compare(&a, &b).is_lt()),
        Binary::LessEqual => Value::Bool(compare(&a, &b).is_le()),
        Binary::Greater => Value::Bool(compare(&a, &b).is_gt()),
        Binary::GreaterEqual => Value::Bool(compare(&a, &b).is_ge()),
        _ => match arithmetic(op, &a, &b) {
            Ok(number) => Value::Number(number),
            Err(kind) => Value::Error(kind),
        },
    })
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

fn union(first: &Operand, second: &Operand) -> Operand {
    match (rectangle(first), rectangle(second)) {
        (Some(mut left), Some(right)) => {
            left.extend(right);
            Operand::Areas(left)
        }
        _ => error(ErrorKind::Value),
    }
}

fn spanning(first: Operand, second: Operand) -> Operand {
    match (first, second) {
        (Operand::Area(a), Operand::Area(b)) if a.sheets == b.sheets => Operand::Area(Resolved {
            sheets: a.sheets,
            rows: (a.rows.0.min(b.rows.0), a.rows.1.max(b.rows.1)),
            columns: (a.columns.0.min(b.columns.0), a.columns.1.max(b.columns.1)),
        }),
        _ => error(ErrorKind::Value),
    }
}

/// The number a value stands for in arithmetic.
pub(crate) fn number_of(value: &Value) -> Result<f64, ErrorKind> {
    match value {
        Value::Empty => Ok(0.0),
        Value::Number(number) => Ok(*number),
        Value::Bool(flag) => Ok(f64::from(u8::from(*flag))),
        Value::Text(text) => text_number(text).ok_or(ErrorKind::Value),
        Value::Error(kind) => Err(kind.clone()),
    }
}

/// The number a text stands for: a decimal number with an optional sign, fraction and exponent
/// and, without an exponent, a percent sign; or `TRUE` or `FALSE`.
pub(crate) fn text_number(text: &str) -> Option<f64> {
    let text = text.trim();
    if text.eq_ignore_ascii_case("true") {
        return Some(1.0);
    }
    if text.eq_ignore_ascii_case("false") {
        return Some(0.0);
    }
    let (body, percent) = match text.strip_suffix('%') {
        Some(body) => (body, true),
        None => (text, false),
    };
    let unsigned = body.strip_prefix(['+', '-']).unwrap_or(body);
    let (mantissa, exponent) = match unsigned.find(['e', 'E']) {
        Some(at) => (&unsigned[..at], Some(&unsigned[at + 1..])),
        None => (unsigned, None),
    };
    let (whole, fraction) = mantissa.split_once('.').unwrap_or((mantissa, ""));
    let digits = |part: &str| part.bytes().all(|byte| byte.is_ascii_digit());
    if (whole.is_empty() && fraction.is_empty()) || !digits(whole) || !digits(fraction) {
        return None;
    }
    if let Some(exponent) = exponent {
        let exponent = exponent.strip_prefix(['+', '-']).unwrap_or(exponent);
        if percent || exponent.is_empty() || !digits(exponent) {
            return None;
        }
    }
    let parsed: f64 = body.parse().ok()?;
    let parsed = if parsed.is_infinite() {
        f64::MAX.copysign(parsed)
    } else {
        parsed
    };
    Some(if percent { parsed / 100.0 } else { parsed })
}

/// The text a value stands for in a concatenation.
pub(crate) fn text_of(value: &Value) -> String {
    match value {
        Value::Empty | Value::Error(_) => String::new(),
        Value::Number(number) if same(*number, 0.0) => "0".to_owned(),
        Value::Number(number) => crate::print::number(*number),
        Value::Bool(flag) => if *flag { "1" } else { "0" }.to_owned(),
        Value::Text(text) => text.to_string(),
    }
}

pub(crate) fn same(a: f64, b: f64) -> bool {
    a.partial_cmp(&b) == Some(std::cmp::Ordering::Equal)
}

/// Whether two numbers differ by less than a relative `2^-48`, and are not zero.
pub(crate) fn approx_equal(a: f64, b: f64) -> bool {
    if same(a, b) {
        return true;
    }
    if same(a, 0.0) || same(b, 0.0) {
        return false;
    }
    (a - b).abs() < a.abs().max(b.abs()) * EQUAL_UNDER
}

pub(crate) fn add(a: f64, b: f64) -> f64 {
    if (a < 0.0) != (b < 0.0) && approx_equal(a.abs(), b.abs()) {
        0.0
    } else {
        a + b
    }
}

fn power(base: f64, exponent: f64) -> Result<f64, ErrorKind> {
    if same(base, 0.0) {
        return if same(exponent, 0.0) {
            Ok(1.0)
        } else if exponent < 0.0 {
            Err(ErrorKind::Num)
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
        -(-base).powf(exponent)
    } else {
        base.powf(exponent)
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

/// How two values order: numbers (booleans are numbers) before texts.
pub(crate) fn compare(a: &Value, b: &Value) -> std::cmp::Ordering {
    use std::cmp::Ordering;
    match (a, b) {
        (Value::Text(x), Value::Text(y)) => compare_text(x, y),
        (Value::Text(x), Value::Empty) => compare_text(x, ""),
        (Value::Empty, Value::Text(y)) => compare_text("", y),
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

fn compare_text(a: &str, b: &str) -> std::cmp::Ordering {
    a.to_lowercase().cmp(&b.to_lowercase())
}

pub(crate) type Node = Box<dyn Fn(&Site<'_>, &mut Vec<usize>) -> Operand>;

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
        let site = &Site {
            sheet: self.sheet,
            ..*site
        };
        match site.scalar((self.node)(site, &mut Vec::new())) {
            Value::Empty => Value::Number(0.0),
            value => value,
        }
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
    Compiled {
        node: node(expression, sheets, sheet),
        sheet,
    }
}

pub(crate) fn constant(value: Operand) -> Node {
    Box::new(move |_, _| value.clone())
}

fn node(expression: &Expr, sheets: &[&str], sheet: usize) -> Node {
    match &expression.kind {
        Kind::Number(number) => constant(Operand::Scalar(Value::Number(*number))),
        Kind::Text(text) => constant(Operand::Scalar(Value::Text(Arc::from(text.as_str())))),
        Kind::Boolean(flag) => constant(Operand::Scalar(Value::Bool(*flag))),
        Kind::Error(text) => constant(error(ErrorKind::from_text(text))),
        Kind::ReferenceError => constant(error(ErrorKind::Ref)),
        Kind::Missing => constant(Operand::Scalar(Value::Empty)),
        Kind::Reference(reference) => constant(
            resolve(reference, sheets, sheet).map_or_else(|| error(ErrorKind::Ref), Operand::Area),
        ),
        Kind::Name { text, .. } => {
            let text = text.clone();
            Box::new(move |site, trail| name(&text, site, trail))
        }
        Kind::Group(inner, _) => node(inner, sheets, sheet),
        Kind::Array(rows, _) => {
            let rows: Vec<Vec<Node>> = rows
                .iter()
                .map(|row| {
                    row.iter()
                        .map(|(item, _)| node(item, sheets, sheet))
                        .collect()
                })
                .collect();
            Box::new(move |site, trail| {
                assemble(
                    rows.iter()
                        .map(|row| {
                            row.iter()
                                .map(|item| {
                                    let operand = item(site, trail);
                                    site.scalar(operand)
                                })
                                .collect()
                        })
                        .collect(),
                )
            })
        }
        Kind::Unary(unary, inner) => {
            let (unary, inner) = (*unary, node(inner, sheets, sheet));
            Box::new(move |site, trail| {
                let value = site.scalar(inner(site, trail));
                Operand::Scalar(unary_value(unary, value))
            })
        }
        Kind::Percent(inner, _) => {
            let inner = node(inner, sheets, sheet);
            Box::new(move |site, trail| {
                let value = site.scalar(inner(site, trail));
                Operand::Scalar(percent_value(&value))
            })
        }
        Kind::Binary {
            left,
            operator,
            right,
            ..
        } => {
            let (op, left, right) = (
                *operator,
                node(left, sheets, sheet),
                node(right, sheets, sheet),
            );
            Box::new(move |site, trail| {
                let first = left(site, trail);
                let second = right(site, trail);
                combine(op, first, second, site)
            })
        }
        Kind::Call {
            function,
            arguments,
            ..
        } => call_node(function, arguments, sheets, sheet),
    }
}

fn call_node(
    function: &Function,
    arguments: &[crate::ast::Argument],
    sheets: &[&str],
    sheet: usize,
) -> Node {
    let Function::Known(name) = function else {
        return constant(error(ErrorKind::Name));
    };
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
    Box::new(move |site, trail| {
        crate::functions::call(
            &spec,
            &mut crate::functions::Args {
                site,
                nodes: &nodes,
                missing: &missing,
                trail,
            },
        )
    })
}
