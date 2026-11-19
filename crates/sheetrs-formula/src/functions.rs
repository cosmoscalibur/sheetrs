//! The functions of the catalog, each written once as the node a call is compiled to.

use sheetrs_core::{ErrorKind, Value, ValueRef};

use crate::eval::{
    Array, Node, Operand, Site, add, approx_equal, error, number_of, owned, same, text_number,
    text_of,
};
use crate::resolve::Resolved;

/// A function: how many arguments it takes and what it calculates.
#[derive(Clone, Copy)]
pub(crate) struct Spec {
    pub(crate) min: usize,
    pub(crate) max: usize,
    /// Whether an extra argument of a function of one parameter is reported as a parenthesis;
    /// `COUNTBLANK`, which takes a range, reports it as a list of parameters.
    parenthesis_when_alone: bool,
    run: fn(&mut Args<'_, '_>) -> Operand,
}

/// The arguments of a call, calculated when a function asks for them.
pub(crate) struct Args<'a, 'b> {
    pub(crate) site: &'a Site<'b>,
    pub(crate) nodes: &'a [Node],
    pub(crate) missing: &'a [bool],
    pub(crate) trail: &'a mut Vec<usize>,
}

const MANY: usize = usize::MAX;

/// The errors of a call that cannot be calculated, as the oracle names them.
const MISSING_ARGUMENT: &str = "Err:511";
/// What a text function gives for an argument that is out of its range.
const INVALID_ARGUMENT: &str = "Err:502";
const EXTRA_ARGUMENT_IN_PAIR: &str = "Err:504";
const EXTRA_ARGUMENT_ALONE: &str = "Err:508";
const MISSING_FIRST_ARGUMENT: &str = "Err:518";
/// What `MIN` and `MAX` give for a text written in the call.
const TEXT_IN_PARAMETERS: &str = "Err:504";

type Run = fn(&mut Args<'_, '_>) -> Operand;

/// The function called `name` in the catalog, when it is calculated.
pub(crate) fn lookup(name: &str) -> Option<Spec> {
    let (min, max, run): (usize, usize, Run) = match name {
        "IF" => (1, 3, if_),
        "TRUE" => (0, 0, |_| boolean(true)),
        "FALSE" => (0, 0, |_| boolean(false)),
        "IFERROR" => (2, 2, iferror),
        "AND" => (1, MANY, and),
        "OR" => (1, MANY, or),
        "ISBLANK" => (1, 1, isblank),
        "ISNUMBER" => (1, 1, isnumber),
        "SUM" => (0, MANY, sum),
        "MIN" => (1, MANY, min),
        "MAX" => (1, MANY, max),
        "AVERAGE" => (0, MANY, average),
        "COUNT" => (0, MANY, count),
        "ABS" => (1, 1, |a| unary_number(a, f64::abs)),
        "INT" => (1, 1, |a| unary_number(a, |x| snap(x).floor())),
        "ROUND" => (1, 2, |a| round_with(a, Rounding::Nearest)),
        "ROUNDUP" => (1, 2, |a| round_with(a, Rounding::AwayFromZero)),
        "ROUNDDOWN" | "TRUNC" => (1, 2, |a| round_with(a, Rounding::TowardZero)),
        "MOD" => (2, 2, modulo),
        "CONCATENATE" => (0, MANY, concatenate),
        "CONCAT" => (0, MANY, concat),
        "TEXTJOIN" => (3, MANY, textjoin),
        "LEFT" => (1, 2, |a| edge(a, true)),
        "RIGHT" => (1, 2, |a| edge(a, false)),
        "LEN" => (1, 1, len),
        "FIND" => (2, 3, find),
        "SUBSTITUTE" => (3, 4, substitute),
        "VALUE" => (1, 1, value),
        "LOWER" => (1, 1, |a| map_text(a, lower)),
        "UPPER" => (1, 1, |a| map_text(a, upper)),
        "REPLACE" => (4, 4, replace),
        "ROW" => (0, 1, |a| position(a, true)),
        "COLUMN" => (0, 1, |a| position(a, false)),
        "ROWS" => (0, MANY, |a| extent(a, true)),
        "COLUMNS" => (0, MANY, |a| extent(a, false)),
        "ISFORMULA" => (1, 1, isformula),
        "FORMULA" => (1, 1, formula),
        "INDEX" => (1, 4, index),
        "MATCH" => (2, 3, matching),
        "VLOOKUP" => (3, 4, |a| table_lookup(a, true)),
        "HLOOKUP" => (3, 4, |a| table_lookup(a, false)),
        "COUNTBLANK" => (1, 1, countblank),
        "SMALL" => (2, 2, small),
        _ => return None,
    };
    Some(Spec {
        min,
        max,
        parenthesis_when_alone: name != "COUNTBLANK",
        run,
    })
}

/// Calculates a call, or the error of a call with the wrong number of arguments.
pub(crate) fn call(spec: &Spec, args: &mut Args<'_, '_>) -> Operand {
    let count = args.nodes.len();
    if count < spec.min {
        return error(ErrorKind::Other(MISSING_ARGUMENT.into()));
    }
    if count > spec.max {
        // A function of at most one parameter and no optional one reports the extra argument as a
        // parenthesis.
        let code = if spec.parenthesis_when_alone && spec.min == spec.max && spec.max <= 1 {
            EXTRA_ARGUMENT_ALONE
        } else {
            EXTRA_ARGUMENT_IN_PAIR
        };
        return error(ErrorKind::Other(code.into()));
    }
    (spec.run)(args)
}

impl Args<'_, '_> {
    fn len(&self) -> usize {
        self.nodes.len()
    }

    fn operand(&mut self, at: usize) -> Operand {
        (self.nodes[at])(self.site, self.trail)
    }

    /// The value of an argument; a missing one is 0.
    fn scalar(&mut self, at: usize) -> Value {
        if self.missing[at] {
            return Value::Number(0.0);
        }
        let operand = self.operand(at);
        self.site.scalar(operand)
    }

    fn number(&mut self, at: usize) -> Result<f64, ErrorKind> {
        number_of(&self.scalar(at))
    }

    /// Hands every value the arguments stand for to `visit`, in order: a value written in the
    /// call comes as [`Item::Direct`], and the cells of a reference or the items of an array as
    /// [`Item::Cell`]. A missing argument is the number 0.
    fn walk(&mut self, mut visit: impl FnMut(Item<'_>)) {
        for at in 0..self.len() {
            if self.missing[at] {
                visit(Item::Direct(&Value::Number(0.0)));
                continue;
            }
            match self.operand(at) {
                Operand::Scalar(value) => visit(Item::Direct(&value)),
                Operand::Area(area) => each_cell(self.site, area, &mut visit),
                Operand::Areas(areas) => {
                    for area in areas {
                        each_cell(self.site, area, &mut visit);
                    }
                }
                Operand::Array(array) => {
                    for value in &array.values {
                        visit(Item::Cell(as_ref(value)));
                    }
                }
            }
        }
    }
}

/// A value an argument stands for.
enum Item<'a> {
    Direct(&'a Value),
    Cell(ValueRef<'a>),
}

fn as_ref(value: &Value) -> ValueRef<'_> {
    match value {
        Value::Empty => ValueRef::Empty,
        Value::Number(number) => ValueRef::Number(*number),
        Value::Bool(flag) => ValueRef::Bool(*flag),
        Value::Text(text) => ValueRef::Text(text),
        Value::Error(kind) => ValueRef::Error(kind.clone()),
    }
}

/// Hands the cells of `area` that hold something to `visit`, column by column.
fn each_cell(site: &Site<'_>, area: Resolved, visit: &mut impl FnMut(Item<'_>)) {
    let count = area.sheets.1 - area.sheets.0 + 1;
    for view in site.workbook.sheets().skip(area.sheets.0).take(count) {
        for (pos, cell) in view.cells_by_column() {
            if (area.rows.0..=area.rows.1).contains(&pos.row)
                && (area.columns.0..=area.columns.1).contains(&pos.col)
            {
                visit(Item::Cell(cell.value));
            }
        }
    }
}

fn boolean(flag: bool) -> Operand {
    Operand::Scalar(Value::Bool(flag))
}

fn number(value: f64) -> Operand {
    Operand::Scalar(Value::Number(value))
}

fn if_(args: &mut Args<'_, '_>) -> Operand {
    let condition = match args.number(0) {
        Ok(number) => !same(number, 0.0),
        Err(kind) => return error(kind),
    };
    let at = if condition { 1 } else { 2 };
    if at < args.len() {
        args.operand(at)
    } else {
        boolean(condition)
    }
}

fn iferror(args: &mut Args<'_, '_>) -> Operand {
    if args.missing[0] {
        return error(ErrorKind::Other(MISSING_FIRST_ARGUMENT.into()));
    }
    let first = args.operand(0);
    match args.site.scalar(first.clone()) {
        Value::Error(_) if args.missing[1] => number(0.0),
        Value::Error(_) => args.operand(1),
        _ => first,
    }
}

/// `AND` and `OR`: the logical values of the arguments, and the last error among them.
fn logical(args: &mut Args<'_, '_>, all: bool) -> Operand {
    let mut error_found = None;
    let mut seen = false;
    let mut result = all;
    args.walk(|item| {
        let flag = match item {
            Item::Direct(Value::Number(n)) => Some(!same(*n, 0.0)),
            Item::Direct(Value::Bool(b)) => Some(*b),
            Item::Direct(Value::Error(kind)) => {
                error_found = Some(kind.clone());
                None
            }
            Item::Direct(Value::Empty) => Some(false),
            Item::Direct(Value::Text(_)) => {
                error_found = Some(ErrorKind::Value);
                None
            }
            Item::Cell(ValueRef::Number(n)) => Some(!same(n, 0.0)),
            Item::Cell(ValueRef::Bool(b)) => Some(b),
            Item::Cell(ValueRef::Error(kind)) => {
                error_found = Some(kind);
                None
            }
            Item::Cell(ValueRef::Empty | ValueRef::Text(_)) => None,
        };
        if let Some(flag) = flag {
            seen = true;
            result = if all { result && flag } else { result || flag };
        }
    });
    match error_found {
        Some(kind) => error(kind),
        None if seen => boolean(result),
        None => error(ErrorKind::Value),
    }
}

fn and(args: &mut Args<'_, '_>) -> Operand {
    logical(args, true)
}

fn or(args: &mut Args<'_, '_>) -> Operand {
    logical(args, false)
}

fn isblank(args: &mut Args<'_, '_>) -> Operand {
    let operand = args.operand(0);
    boolean(matches!(args.site.scalar(operand), Value::Empty))
}

fn isnumber(args: &mut Args<'_, '_>) -> Operand {
    let value = args.scalar(0);
    boolean(matches!(value, Value::Number(_) | Value::Bool(_)))
}

/// What the numbers of the arguments of an aggregate add up to, folded in one pass.
struct Summary {
    count: f64,
    total: f64,
    smallest: f64,
    largest: f64,
    error: Option<ErrorKind>,
}

impl Summary {
    fn take(&mut self, value: f64) {
        self.total = add(self.total, value);
        // The later of two equal numbers is kept, so that `-0` after `0` is the result.
        if self.count < 1.0 || value <= self.smallest {
            self.smallest = value;
        }
        if self.count < 1.0 || value >= self.largest {
            self.largest = value;
        }
        self.count += 1.0;
    }
}

/// Folds the numbers the arguments of an aggregate stand for; `on_text` is the error of a text
/// written in the call, and the first error stops the result.
fn summarize(args: &mut Args<'_, '_>, on_text: &ErrorKind) -> Summary {
    let mut summary = Summary {
        count: 0.0,
        total: 0.0,
        smallest: 0.0,
        largest: 0.0,
        error: None,
    };
    args.walk(|item| {
        let outcome = match item {
            Item::Direct(Value::Number(n)) => Ok(Some(*n)),
            Item::Direct(Value::Bool(b)) => Ok(Some(f64::from(u8::from(*b)))),
            Item::Direct(Value::Empty) => Ok(Some(0.0)),
            Item::Direct(Value::Text(_)) => Err(on_text.clone()),
            Item::Direct(Value::Error(kind)) => Err(kind.clone()),
            Item::Cell(ValueRef::Number(n)) => Ok(Some(n)),
            Item::Cell(ValueRef::Bool(b)) => Ok(Some(f64::from(u8::from(b)))),
            Item::Cell(ValueRef::Empty | ValueRef::Text(_)) => Ok(None),
            Item::Cell(ValueRef::Error(kind)) => Err(kind),
        };
        match outcome {
            Ok(Some(n)) => summary.take(n),
            Ok(None) => {}
            Err(kind) => {
                summary.error.get_or_insert(kind);
            }
        }
    });
    summary
}

fn finite(value: f64) -> Operand {
    if value.is_finite() {
        number(value)
    } else {
        error(ErrorKind::Num)
    }
}

fn sum(args: &mut Args<'_, '_>) -> Operand {
    let summary = summarize(args, &ErrorKind::Value);
    summary.error.map_or_else(|| finite(summary.total), error)
}

fn average(args: &mut Args<'_, '_>) -> Operand {
    let summary = summarize(args, &ErrorKind::Value);
    match summary.error {
        Some(kind) => error(kind),
        None if summary.count < 1.0 => error(ErrorKind::DivZero),
        None if summary.total.is_finite() => number(summary.total / summary.count),
        None => error(ErrorKind::Num),
    }
}

fn extreme(args: &mut Args<'_, '_>, smallest: bool) -> Operand {
    let summary = summarize(args, &ErrorKind::Other(TEXT_IN_PARAMETERS.into()));
    match summary.error {
        Some(kind) => error(kind),
        None if smallest => number(summary.smallest),
        None => number(summary.largest),
    }
}

fn min(args: &mut Args<'_, '_>) -> Operand {
    extreme(args, true)
}

fn max(args: &mut Args<'_, '_>) -> Operand {
    extreme(args, false)
}

fn count(args: &mut Args<'_, '_>) -> Operand {
    let mut counted = 0.0;
    args.walk(|item| {
        let is_number = match item {
            Item::Direct(Value::Number(_) | Value::Bool(_) | Value::Empty)
            | Item::Cell(ValueRef::Number(_) | ValueRef::Bool(_)) => true,
            Item::Direct(Value::Text(text)) => text_number(text).is_some(),
            Item::Direct(Value::Error(_)) | Item::Cell(_) => false,
        };
        if is_number {
            counted += 1.0;
        }
    });
    number(counted)
}

fn unary_number(args: &mut Args<'_, '_>, apply: fn(f64) -> f64) -> Operand {
    match args.number(0) {
        Ok(value) => number(apply(value)),
        Err(kind) => error(kind),
    }
}

/// The number written with 15 significant digits, which is what a calculation of a whole number
/// keeps of it.
fn snap(value: f64) -> f64 {
    format!("{value:.14e}").parse().unwrap_or(value)
}

#[derive(Clone, Copy)]
enum Rounding {
    Nearest,
    AwayFromZero,
    TowardZero,
}

fn round_with(args: &mut Args<'_, '_>, mode: Rounding) -> Operand {
    let value = args.number(0);
    let digits = if args.len() > 1 {
        args.number(1)
    } else {
        Ok(0.0)
    };
    match (value, digits) {
        (Ok(value), Ok(digits)) => number(round_to(value, digits.trunc(), mode)),
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

fn round_to(value: f64, digits: f64, mode: Rounding) -> f64 {
    if digits >= 0.0 {
        let scale = 10_f64.powf(digits);
        let scaled = value * scale;
        if !scaled.is_finite() {
            return value;
        }
        let result = round_scaled(scaled, mode) / scale;
        if result.is_finite() { result } else { value }
    } else {
        let scale = 10_f64.powf(-digits);
        if !scale.is_finite() {
            return 0.0;
        }
        round_scaled(value / scale, mode) * scale
    }
}

fn round_scaled(scaled: f64, mode: Rounding) -> f64 {
    let magnitude = scaled.abs();
    match mode {
        Rounding::Nearest => {
            let half = magnitude.floor() + 0.5;
            let fraction = magnitude - magnitude.floor();
            let up = fraction >= 0.5 || (fraction > 0.0 && approx_equal(magnitude, half));
            (magnitude.floor() + if up { 1.0 } else { 0.0 }).copysign(scaled)
        }
        Rounding::AwayFromZero => snap(magnitude).ceil().copysign(scaled),
        Rounding::TowardZero => snap(magnitude).floor().copysign(scaled),
    }
}

fn modulo(args: &mut Args<'_, '_>) -> Operand {
    let (dividend, divisor) = (args.number(0), args.number(1));
    let (a, b) = match (dividend, divisor) {
        (_, Err(kind)) | (Err(kind), _) => return error(kind),
        (Ok(a), Ok(b)) => (a, b),
    };
    if same(b, 0.0) {
        return error(ErrorKind::DivZero);
    }
    if a.abs() >= 9_007_199_254_740_992.0 || (a / b).abs() >= 9_007_199_254_740_992.0 {
        return number(0.0);
    }
    let mut remainder = a % b;
    if !same(remainder, 0.0) && (remainder < 0.0) != (b < 0.0) {
        remainder += b;
    }
    number(
        if same(remainder, 0.0) || approx_equal(remainder.abs(), b.abs()) {
            0.0
        } else {
            remainder
        },
    )
}

/// The text of an argument: a missing one is empty, and an error is the error.
fn text(args: &mut Args<'_, '_>, at: usize) -> Result<String, ErrorKind> {
    if args.missing[at] {
        return Ok(String::new());
    }
    match args.scalar(at) {
        Value::Error(kind) => Err(kind),
        other => Ok(text_of(&other)),
    }
}

/// A count of characters from a number that is cut towards zero; a number of more than a
/// `usize` holds is the largest one.
fn whole(value: f64) -> usize {
    format!("{:.0}", value.max(0.0).trunc())
        .parse()
        .unwrap_or(usize::MAX)
}

/// A number of characters as the number a function gives.
fn count_result(count: usize) -> Operand {
    number(f64::from(u32::try_from(count).unwrap_or(u32::MAX)))
}

fn invalid() -> Operand {
    error(ErrorKind::Other(INVALID_ARGUMENT.into()))
}

fn string(text: String) -> Operand {
    Operand::Scalar(Value::Text(text.into()))
}

/// The values of an area, row by row; every position when `dense`, otherwise only the cells that
/// hold something.
fn ordered_values(site: &Site<'_>, area: Resolved, dense: bool) -> Vec<Value> {
    let mut found = Vec::new();
    for sheet in area.sheets.0..=area.sheets.1 {
        if dense {
            for row in area.rows.0..=area.rows.1 {
                for column in area.columns.0..=area.columns.1 {
                    found.push(site.cell_value(sheet, row, column));
                }
            }
        } else if let Some(view) = site.workbook.sheets().nth(sheet) {
            let mut cells: Vec<(u32, u32, Value)> = view
                .cells_by_column()
                .filter(|(pos, _)| {
                    (area.rows.0..=area.rows.1).contains(&pos.row)
                        && (area.columns.0..=area.columns.1).contains(&pos.col)
                })
                .map(|(pos, cell)| (pos.row, pos.col, owned(cell.value)))
                .collect();
            cells.sort_by_key(|(row, column, _)| (*row, *column));
            found.extend(cells.into_iter().map(|(_, _, value)| value));
        }
    }
    found
}

/// The values the arguments from `first` stand for, a rectangle row by row.
fn joined_values(args: &mut Args<'_, '_>, first: usize, dense: bool) -> Vec<Value> {
    let mut values = Vec::new();
    for at in first..args.len() {
        if args.missing[at] {
            values.push(Value::Empty);
            continue;
        }
        match args.operand(at) {
            Operand::Scalar(value) => values.push(value),
            Operand::Area(area) => values.extend(ordered_values(args.site, area, dense)),
            Operand::Areas(areas) => {
                for area in areas {
                    values.extend(ordered_values(args.site, area, dense));
                }
            }
            Operand::Array(array) => values.extend(array.values),
        }
    }
    values
}

fn concatenate(args: &mut Args<'_, '_>) -> Operand {
    let mut joined = String::new();
    for at in 0..args.len() {
        match text(args, at) {
            Ok(part) => joined.push_str(&part),
            Err(kind) => return error(kind),
        }
    }
    string(joined)
}

fn concat(args: &mut Args<'_, '_>) -> Operand {
    let mut joined = String::new();
    for value in joined_values(args, 0, false) {
        match value {
            Value::Error(kind) => return error(kind),
            other => joined.push_str(&text_of(&other)),
        }
    }
    string(joined)
}

fn textjoin(args: &mut Args<'_, '_>) -> Operand {
    let delimiters: Vec<Value> = {
        let operand = if args.missing[0] {
            Operand::Scalar(Value::Text("".into()))
        } else {
            args.operand(0)
        };
        match operand {
            Operand::Scalar(value) => vec![value],
            Operand::Area(area) => ordered_values(args.site, area, true),
            Operand::Areas(areas) => areas
                .into_iter()
                .flat_map(|area| ordered_values(args.site, area, true))
                .collect(),
            Operand::Array(array) => array.values,
        }
    };
    let mut delimiter_texts = Vec::new();
    for value in &delimiters {
        match value {
            Value::Error(kind) => return error(kind.clone()),
            other => delimiter_texts.push(text_of(other)),
        }
    }
    let skip_empty = match args.number(1) {
        Ok(number) => !same(number, 0.0),
        Err(kind) => return error(kind),
    };
    let mut parts = Vec::new();
    for value in joined_values(args, 2, !skip_empty) {
        match value {
            Value::Error(kind) => return error(kind),
            other => {
                let part = text_of(&other);
                if !(skip_empty && part.is_empty()) {
                    parts.push(part);
                }
            }
        }
    }
    let mut joined = String::new();
    for (index, part) in parts.iter().enumerate() {
        if index > 0 && !delimiter_texts.is_empty() {
            joined.push_str(&delimiter_texts[(index - 1) % delimiter_texts.len()]);
        }
        joined.push_str(part);
    }
    string(joined)
}

/// A number of characters from an argument, which is `default` when the argument is not there.
/// It is checked as it is written and cut towards zero where it is used.
fn count_arg(args: &mut Args<'_, '_>, at: usize, default: f64) -> Result<f64, ErrorKind> {
    if at < args.len() {
        args.number(at)
    } else {
        Ok(default)
    }
}

/// `LEFT` and `RIGHT`.
fn edge(args: &mut Args<'_, '_>, from_start: bool) -> Operand {
    let (source, count) = match (text(args, 0), count_arg(args, 1, 1.0)) {
        (Ok(source), Ok(count)) => (source, count),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    if count < 0.0 {
        return invalid();
    }
    let characters: Vec<char> = source.chars().collect();
    let take = characters.len().min(whole(count));
    let picked: String = if from_start {
        characters[..take].iter().collect()
    } else {
        characters[characters.len() - take..].iter().collect()
    };
    string(picked)
}

fn len(args: &mut Args<'_, '_>) -> Operand {
    match text(args, 0) {
        Ok(source) => number(f64::from(
            u32::try_from(source.chars().count()).unwrap_or(u32::MAX),
        )),
        Err(kind) => error(kind),
    }
}

fn find(args: &mut Args<'_, '_>) -> Operand {
    let (needle, haystack, start) = match (text(args, 0), text(args, 1), count_arg(args, 2, 1.0)) {
        (Ok(needle), Ok(haystack), Ok(start)) => (needle, haystack, start),
        (Err(kind), _, _) | (_, Err(kind), _) | (_, _, Err(kind)) => return error(kind),
    };
    let characters: Vec<char> = haystack.chars().collect();
    if needle.is_empty() || start < 1.0 {
        return error(ErrorKind::Value);
    }
    let wanted: Vec<char> = needle.chars().collect();
    let from = whole(start) - 1;
    (from..=characters.len().saturating_sub(wanted.len()))
        .find(|at| characters[*at..].starts_with(&wanted))
        .map_or_else(|| error(ErrorKind::Value), |at| count_result(at + 1))
}

fn substitute(args: &mut Args<'_, '_>) -> Operand {
    let (source, old, new) = match (text(args, 0), text(args, 1), text(args, 2)) {
        (Ok(a), Ok(b), Ok(c)) => (a, b, c),
        (Err(kind), _, _) | (_, Err(kind), _) | (_, _, Err(kind)) => return error(kind),
    };
    let instance = match count_arg(args, 3, 0.0) {
        Ok(instance) => instance,
        Err(kind) => return error(kind),
    };
    let nth = args.len() > 3;
    if nth && instance < 1.0 {
        return invalid();
    }
    if old.is_empty() {
        return string(source);
    }
    let mut result = String::new();
    let mut rest = source.as_str();
    let wanted = whole(instance);
    let mut seen = 0_usize;
    while let Some(at) = rest.find(&old) {
        seen += 1;
        result.push_str(&rest[..at]);
        if !nth || seen == wanted {
            result.push_str(&new);
        } else {
            result.push_str(&old);
        }
        rest = &rest[at + old.len()..];
    }
    result.push_str(rest);
    string(result)
}

fn value(args: &mut Args<'_, '_>) -> Operand {
    match args.scalar(0) {
        Value::Error(kind) => error(kind),
        Value::Text(source) => text_number(&source).map_or_else(invalid, number),
        other => match number_of(&other) {
            Ok(n) => number(n),
            Err(kind) => error(kind),
        },
    }
}

fn map_text(args: &mut Args<'_, '_>, apply: fn(&str) -> String) -> Operand {
    text(args, 0).map_or_else(error, |source| string(apply(&source)))
}

fn lower(source: &str) -> String {
    // The capital dotted I stays as it is; the other letters take the full mapping, with the
    // final sigma where a word ends in one.
    source
        .split('\u{130}')
        .map(str::to_lowercase)
        .collect::<Vec<_>>()
        .join("\u{130}")
}

fn upper(source: &str) -> String {
    // The sharp s becomes the capital sharp s; the other letters take the full mapping.
    source.replace('\u{DF}', "\u{1E9E}").to_uppercase()
}

fn replace(args: &mut Args<'_, '_>) -> Operand {
    let (source, start, length, new) = match (
        text(args, 0),
        count_arg(args, 1, 1.0),
        count_arg(args, 2, 0.0),
        text(args, 3),
    ) {
        (Ok(source), Ok(start), Ok(length), Ok(new)) => (source, start, length, new),
        (Err(kind), _, _, _)
        | (_, Err(kind), _, _)
        | (_, _, Err(kind), _)
        | (_, _, _, Err(kind)) => return error(kind),
    };
    if start < 1.0 || length < 0.0 {
        return invalid();
    }
    let characters: Vec<char> = source.chars().collect();
    let from = (whole(start) - 1).min(characters.len());
    let to = from.saturating_add(whole(length)).min(characters.len());
    let mut result: String = characters[..from].iter().collect();
    result.push_str(&new);
    result.extend(&characters[to..]);
    string(result)
}

/// The area an argument is, when it is a reference to one.
fn area_of(args: &mut Args<'_, '_>, at: usize) -> Option<Resolved> {
    if args.missing[at] {
        return None;
    }
    match args.operand(at) {
        Operand::Area(area) => Some(area),
        _ => None,
    }
}

fn parameter_error() -> Operand {
    error(ErrorKind::Other(EXTRA_ARGUMENT_IN_PAIR.into()))
}

/// `ROW` and `COLUMN`: the position of a reference, or of the cell of the formula; of a range,
/// the positions of all its rows or columns.
fn position(args: &mut Args<'_, '_>, rows: bool) -> Operand {
    if args.len() == 0 {
        let at = if rows {
            args.site.cell.row
        } else {
            args.site.cell.col
        };
        return number(f64::from(at) + 1.0);
    }
    let Some(area) = area_of(args, 0) else {
        return match args.operand(0) {
            Operand::Scalar(Value::Error(kind)) => error(kind),
            _ => parameter_error(),
        };
    };
    let (first, last) = if rows { area.rows } else { area.columns };
    let values: Vec<Value> = (first..=last)
        .map(|at| Value::Number(f64::from(at) + 1.0))
        .collect();
    Operand::Array(Array {
        columns: if rows { 1 } else { values.len() },
        values,
    })
}

/// `ROWS` and `COLUMNS`: how many rows or columns the references or arrays have, added up.
fn extent(args: &mut Args<'_, '_>, rows: bool) -> Operand {
    let mut total = 0.0;
    for at in 0..args.len() {
        total += match args.operand(at) {
            Operand::Area(area) => {
                let (first, last) = if rows { area.rows } else { area.columns };
                f64::from(last - first) + 1.0
            }
            Operand::Array(array) => {
                let columns = array.columns.max(1);
                let size = if rows {
                    array.values.len() / columns
                } else {
                    columns
                };
                f64::from(u32::try_from(size).unwrap_or(u32::MAX))
            }
            Operand::Scalar(Value::Error(kind)) => return error(kind),
            Operand::Scalar(_) | Operand::Areas(_) => return parameter_error(),
        };
    }
    number(total)
}

/// The cell that a reference is when it is one cell, or that it meets in the row of the formula.
fn single_cell(args: &mut Args<'_, '_>) -> Option<(usize, u32, u32)> {
    let area = area_of(args, 0)?;
    if area.sheets.0 != area.sheets.1 {
        return None;
    }
    let (rows, columns) = (area.rows, area.columns);
    let row = if rows.0 == rows.1 {
        rows.0
    } else if columns.0 == columns.1 && (rows.0..=rows.1).contains(&args.site.cell.row) {
        args.site.cell.row
    } else {
        return None;
    };
    let column = if columns.0 == columns.1 {
        columns.0
    } else if rows.0 == rows.1 && (columns.0..=columns.1).contains(&args.site.cell.col) {
        args.site.cell.col
    } else {
        return None;
    };
    Some((area.sheets.0, row, column))
}

fn isformula(args: &mut Args<'_, '_>) -> Operand {
    let Some((sheet, row, column)) = single_cell(args) else {
        return boolean(false);
    };
    let holds_formula = args.site.holds_formula(sheet, row, column)
        // The oracle loads a cell that holds an error as a formula that is that error.
        || matches!(args.site.cell_value(sheet, row, column), Value::Error(_));
    boolean(holds_formula)
}

fn formula(args: &mut Args<'_, '_>) -> Operand {
    let several_cells = area_of(args, 0)
        .is_some_and(|area| area.rows.0 != area.rows.1 || area.columns.0 != area.columns.1);
    match single_cell(args) {
        None if several_cells => error(ErrorKind::Value),
        None => error(ErrorKind::Na),
        Some((sheet, row, column)) => args
            .site
            .formula_text(sheet, row, column)
            .map_or_else(|| error(ErrorKind::Na), |text| string(format!("={text}"))),
    }
}

/// The rows and columns a rectangle of values has.
struct Grid {
    rows: usize,
    columns: usize,
}

fn index(args: &mut Args<'_, '_>) -> Operand {
    let source = args.operand(0);
    let mut numbers = [0.0_f64, 0.0, 1.0];
    for (slot, at) in numbers.iter_mut().zip(1..4) {
        if at < args.len() && !args.missing[at] {
            match args.number(at) {
                Ok(n) => *slot = n,
                Err(kind) => return error(kind),
            }
        }
    }
    if numbers.iter().any(|n| n.trunc() < 0.0) {
        return invalid();
    }
    let (row, column, which) = (whole(numbers[0]), whole(numbers[1]), whole(numbers[2]));
    let only_row = args.len() == 2;
    match source {
        Operand::Area(area) => pick_area(area, row, column, only_row),
        Operand::Areas(areas) => areas.get(which.wrapping_sub(1)).map_or_else(
            || error(ErrorKind::Ref),
            |area| pick_area(*area, row, column, only_row),
        ),
        Operand::Array(array) => pick_array(&array, row, column, only_row),
        Operand::Scalar(Value::Error(kind)) => error(kind),
        Operand::Scalar(_) => error(ErrorKind::Ref),
    }
}

/// The row and column an `INDEX` asks for in a rectangle of the size `grid`; a row alone in a
/// single row is the column.
fn index_cell(grid: &Grid, row: usize, column: usize, only_row: bool) -> (usize, usize) {
    if only_row && grid.rows == 1 {
        (1, row)
    } else {
        (row, column)
    }
}

fn pick_area(area: Resolved, row: usize, column: usize, only_row: bool) -> Operand {
    let grid = Grid {
        rows: usize::try_from(area.rows.1 - area.rows.0 + 1).unwrap_or(usize::MAX),
        columns: usize::try_from(area.columns.1 - area.columns.0 + 1).unwrap_or(usize::MAX),
    };
    let (row, column) = index_cell(&grid, row, column, only_row);
    if row > grid.rows || column > grid.columns {
        return error(ErrorKind::Ref);
    }
    let narrow = |range: (u32, u32), at: usize| {
        if at == 0 {
            range
        } else {
            let place = range.0 + u32::try_from(at - 1).unwrap_or(u32::MAX);
            (place, place)
        }
    };
    Operand::Area(Resolved {
        sheets: area.sheets,
        rows: narrow(area.rows, row),
        columns: narrow(area.columns, column),
    })
}

fn pick_array(array: &Array, row: usize, column: usize, only_row: bool) -> Operand {
    let columns = array.columns.max(1);
    let grid = Grid {
        rows: array.values.len() / columns,
        columns,
    };
    let (row, column) = index_cell(&grid, row, column, only_row);
    if row > grid.rows || column > grid.columns {
        return error(ErrorKind::Ref);
    }
    let rows_wanted: Vec<usize> = if row == 0 {
        (1..=grid.rows).collect()
    } else {
        vec![row]
    };
    let columns_wanted: Vec<usize> = if column == 0 {
        (1..=grid.columns).collect()
    } else {
        vec![column]
    };
    let values: Vec<Value> = rows_wanted
        .iter()
        .flat_map(|r| {
            columns_wanted
                .iter()
                .map(move |c| array.values[(r - 1) * grid.columns + (c - 1)].clone())
        })
        .collect();
    if let [single] = values.as_slice() {
        return Operand::Scalar(single.clone());
    }
    Operand::Array(Array {
        columns: columns_wanted.len(),
        values,
    })
}

/// Whether `text` matches `pattern`, where `*` stands for any characters, `?` for one and `~`
/// takes the next character as it is; letters do not mind their case.
fn wildcard_matches(pattern: &str, text: &str) -> bool {
    fn go(pattern: &[char], text: &[char]) -> bool {
        match pattern.split_first() {
            None => text.is_empty(),
            Some(('*', rest)) => (0..=text.len()).any(|skip| go(rest, &text[skip..])),
            Some(('?', rest)) => !text.is_empty() && go(rest, &text[1..]),
            Some(('~', rest)) if !rest.is_empty() => {
                text.first() == rest.first() && go(&rest[1..], &text[1..])
            }
            Some((letter, rest)) => text.first() == Some(letter) && go(rest, &text[1..]),
        }
    }
    let lowered_pattern: Vec<char> = pattern.to_lowercase().chars().collect();
    let lowered_text: Vec<char> = text.to_lowercase().chars().collect();
    go(&lowered_pattern, &lowered_text)
}

/// The values a lookup argument stands for, when it is a row or a column.
fn lookup_list(args: &mut Args<'_, '_>, at: usize) -> Option<Vec<Value>> {
    match args.operand(at) {
        Operand::Area(area) => {
            if area.rows.0 != area.rows.1 && area.columns.0 != area.columns.1 {
                return None;
            }
            Some(ordered_values(args.site, area, true))
        }
        Operand::Array(array) => {
            if array.columns > 1 && array.values.len() > array.columns {
                return None;
            }
            Some(array.values)
        }
        Operand::Scalar(value) => Some(vec![value]),
        Operand::Areas(_) => None,
    }
}

fn matching(args: &mut Args<'_, '_>) -> Operand {
    let wanted = args.scalar(0);
    let kind = if args.len() > 2 {
        match args.number(2) {
            Ok(n) => n.trunc(),
            Err(e) => return error(e),
        }
    } else {
        1.0
    };
    let Some(list) = lookup_list(args, 1) else {
        return parameter_error();
    };
    if matches!(wanted, Value::Error(_)) || kind.abs() > 1.0 {
        return parameter_error();
    }
    let found = if same(kind, 0.0) {
        list.iter()
            .position(|value| exact_match(&wanted, value))
            .map(|at| at + 1)
    } else {
        sorted_match(&wanted, &list, kind > 0.0)
    };
    found.map_or_else(|| error(ErrorKind::Na), count_result)
}

fn exact_match(wanted: &Value, value: &Value) -> bool {
    match (wanted, value) {
        (Value::Text(pattern), Value::Text(text)) => wildcard_matches(pattern, text),
        // A text finds the number or the boolean that is written as it is.
        (Value::Text(text), Value::Number(n)) => {
            text.as_ref() == crate::eval::text_of(&Value::Number(*n))
        }
        (Value::Text(text), Value::Bool(flag)) => {
            text.eq_ignore_ascii_case(if *flag { "true" } else { "false" })
        }
        (Value::Text(_) | Value::Empty, _) | (_, Value::Text(_) | Value::Empty) => false,
        _ => crate::eval::compare(wanted, value).is_eq(),
    }
}

/// The place of the last value not over `wanted` in a list that is in order (or, if not
/// `ascending`, the last not under it), found by halving the list; empty cells are not looked at.
fn sorted_match(wanted: &Value, list: &[Value], ascending: bool) -> Option<usize> {
    // A text finds no number and a number finds no text.
    let is_text = |value: &Value| matches!(value, Value::Text(_));
    let places: Vec<usize> = (1..=list.len())
        .filter(|place| !matches!(list[place - 1], Value::Empty))
        .collect();
    if !places
        .iter()
        .any(|place| is_text(&list[place - 1]) == is_text(wanted))
    {
        return None;
    }
    let (mut low, mut high) = (1_usize, places.len());
    while low <= high {
        let middle = low + (high - low) / 2;
        let ordering = crate::eval::compare(&list[places[middle - 1] - 1], wanted);
        let goes_on = if ascending {
            ordering.is_le()
        } else {
            ordering.is_ge()
        };
        if goes_on {
            low = middle + 1;
        } else {
            high = middle - 1;
        }
    }
    (high > 0).then(|| places[high - 1])
}

/// The cells of a table argument row by row, and its number of columns.
fn table_grid(args: &mut Args<'_, '_>, at: usize) -> Option<(Vec<Value>, usize)> {
    match args.operand(at) {
        Operand::Area(area) => {
            let columns = usize::try_from(area.columns.1 - area.columns.0 + 1).ok()?;
            Some((ordered_values(args.site, area, true), columns))
        }
        Operand::Array(array) => Some((array.values, array.columns.max(1))),
        _ => None,
    }
}

/// `VLOOKUP` and `HLOOKUP`: the cell of a table in the row (or column) given by the index, where
/// the first column (or row) holds the value looked up.
fn table_lookup(args: &mut Args<'_, '_>, vertical: bool) -> Operand {
    let wanted = args.scalar(0);
    if matches!(wanted, Value::Error(_)) {
        return parameter_error();
    }
    let Some((cells, columns)) = table_grid(args, 1) else {
        return error(ErrorKind::Na);
    };
    if cells.is_empty() {
        return error(ErrorKind::Na);
    }
    let rows = cells.len() / columns;
    let index = match args.number(2) {
        Ok(n) => n.trunc(),
        Err(kind) => return error(kind),
    };
    let size = if vertical { columns } else { rows };
    if index < 1.0 || whole(index) > size {
        return invalid();
    }
    let exact = if args.len() > 3 {
        match args.number(3) {
            Ok(n) => same(n, 0.0),
            Err(kind) => return error(kind),
        }
    } else {
        false
    };
    let keys: Vec<Value> = if vertical {
        cells.iter().step_by(columns).cloned().collect()
    } else {
        cells[..columns].to_vec()
    };
    let found = if exact {
        keys.iter().position(|key| exact_match(&wanted, key))
    } else {
        sorted_match(&wanted, &keys, true).map(|at| at - 1)
    };
    let line = whole(index) - 1;
    found.map_or_else(
        || error(ErrorKind::Na),
        |at| {
            let cell = if vertical {
                at * columns + line
            } else {
                line * columns + at
            };
            Operand::Scalar(cells[cell].clone())
        },
    )
}

fn countblank(args: &mut Args<'_, '_>) -> Operand {
    let values = match args.operand(0) {
        Operand::Area(area) => ordered_values(args.site, area, true),
        Operand::Areas(areas) => areas
            .into_iter()
            .flat_map(|area| ordered_values(args.site, area, true))
            .collect(),
        Operand::Array(array) => array.values,
        Operand::Scalar(_) => return parameter_error(),
    };
    let blank = values
        .iter()
        .filter(|value| match value {
            Value::Empty => true,
            Value::Text(text) => text.is_empty(),
            _ => false,
        })
        .count();
    count_result(blank)
}

fn small(args: &mut Args<'_, '_>) -> Operand {
    let rank = match args.scalar(1) {
        Value::Number(n) => n,
        Value::Bool(flag) => f64::from(u8::from(flag)),
        Value::Empty => 0.0,
        Value::Error(kind) => return error(kind),
        Value::Text(_) => return parameter_error(),
    };
    let values = match args.operand(0) {
        Operand::Scalar(Value::Error(kind)) => return error(kind),
        Operand::Scalar(value @ (Value::Number(_) | Value::Bool(_))) => vec![value],
        Operand::Scalar(_) => return parameter_error(),
        Operand::Area(area) => ordered_values(args.site, area, false),
        Operand::Areas(areas) => areas
            .into_iter()
            .flat_map(|area| ordered_values(args.site, area, false))
            .collect(),
        Operand::Array(array) => array.values,
    };
    let mut numbers = Vec::new();
    let mut error_found = None;
    for value in values {
        match value {
            Value::Number(n) => numbers.push(n),
            Value::Bool(flag) => numbers.push(f64::from(u8::from(flag))),
            Value::Error(kind) => {
                error_found.get_or_insert(kind);
            }
            Value::Empty | Value::Text(_) => {}
        }
    }
    if let Some(kind) = error_found {
        return error(kind);
    }
    numbers.sort_by(f64::total_cmp);
    if rank < 1.0 || whole(rank) > numbers.len() {
        return error(ErrorKind::Value);
    }
    number(numbers[whole(rank) - 1])
}
