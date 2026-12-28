//! The functions of the catalog, each written once as the node a call is compiled to.

use crate::fmath;
use crate::matcher::Matcher;
use std::cmp::Ordering;
use std::collections::{HashMap, HashSet};

use sheetrs_core::Settings;

mod aggregate;
mod arrays;
mod bessel;
mod bonds;
mod bytes;
mod calendar;
mod complex;
mod convert;
mod database;
mod datetime;
mod distributions;
mod engineering;
mod ets;
mod financial;
mod fourier;
mod fullwidth;
mod gauss;
mod logic;
mod lookups;
mod math;
mod matrix;
mod normal_inverse;
mod options;
mod random;
mod reference;
mod special;
mod stats;
mod table_operation;
mod text;
mod textmore;
mod xmlpath;

/// Starts counting the calls of the random functions in a cell.
pub(crate) fn begin_cell() -> random::CellScope {
    random::begin_cell()
}

/// The functions of the catalog that live in a module of their own.
mod modules {
    use super::{
        Run, aggregate, arrays, bessel, bonds, bytes, calendar, complex, convert, database,
        datetime, distributions, engineering, ets, financial, fourier, fullwidth, logic, lookups,
        math, matrix, options, random, reference, stats, table_operation, text, textmore, xmlpath,
    };

    pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
        logic::find(name)
            .or_else(|| math::find(name))
            .or_else(|| text::find(name))
            .or_else(|| datetime::find(name))
            .or_else(|| stats::find(name))
            .or_else(|| engineering::find(name))
            .or_else(|| complex::find(name))
            .or_else(|| calendar::find(name))
            .or_else(|| database::find(name))
            .or_else(|| financial::find(name))
            .or_else(|| distributions::find(name))
            .or_else(|| matrix::find(name))
            .or_else(|| aggregate::find(name))
            .or_else(|| random::find(name))
            .or_else(|| textmore::find(name))
            .or_else(|| xmlpath::find(name))
            .or_else(|| bytes::find(name))
            .or_else(|| arrays::find(name))
            .or_else(|| lookups::find(name))
            .or_else(|| reference::find(name))
            .or_else(|| fullwidth::find(name))
            .or_else(|| bonds::find(name))
            .or_else(|| convert::find(name))
            .or_else(|| bessel::find(name))
            .or_else(|| fourier::find(name))
            .or_else(|| options::find(name))
            .or_else(|| ets::find(name))
            .or_else(|| table_operation::find(name))
    }

    pub(super) fn maps(name: &str) -> bool {
        logic::maps(name)
            || math::maps(name)
            || text::maps(name)
            || datetime::maps(name)
            || matches!(name, "YEAR" | "MONTH")
            // The functions of one value or a few that give one value, which the oracle calculates
            // item by item for an array.
            || engineering::find(name).is_some()
            || complex::find(name).is_some()
            || calendar::find(name).is_some()
            || convert::find(name).is_some()
            || matches!(
                name,
                "PMT" | "IPMT" | "PPMT" | "FV" | "PV" | "NPER" | "RATE" | "ISPMT" | "SLN" | "SYD" | "DB"
                    | "DDB" | "EFFECT" | "NOMINAL" | "DOLLARDE" | "DOLLARFR" | "PDURATION" | "RRI"
            )
    }

    pub(super) fn analysis(name: &str) -> bool {
        math::analysis(name)
            || text::analysis(name)
            || engineering::analysis(name)
            || complex::analysis(name)
            || calendar::analysis(name)
            || financial::analysis(name)
            || distributions::analysis(name)
            || matrix::analysis(name)
            || random::analysis(name)
            || xmlpath::analysis(name)
            || arrays::analysis(name)
            || lookups::analysis(name)
            || convert::analysis(name)
            || bonds::analysis(name)
            || options::analysis(name)
            || ets::analysis(name)
            || bessel::analysis(name)
            || reference::analysis(name)
    }
}

use sheetrs_core::{ErrorKind, Value, ValueRef};

use crate::eval::{
    Array, Frame, Grid, Node, Operand, Site, approx_equal, constant, error, grid_of, number_of,
    ordered_values, ordered_values_read, same, stretch, text_number, text_of,
};
use crate::resolve::Resolved;

/// A function: how many arguments it takes and what it calculates.
#[derive(Clone, Copy)]
pub(crate) struct Spec {
    pub(crate) min: usize,
    pub(crate) max: usize,
    /// Whether the function, in an array, is calculated for each item of an argument that is a
    /// rectangle.
    pub(crate) maps: bool,
    /// Whether an extra argument of a function of one parameter is reported as a parenthesis;
    /// `COUNTBLANK`, which takes a range, reports it as a list of parameters.
    parenthesis_when_alone: bool,
    /// Whether a wrong number of arguments is reported as `Err:504`, as the add-in functions of
    /// the oracle do.
    analysis: bool,
    /// Which error the call gives when several of its arguments are errors.
    errors: ErrorOrder,
    run: fn(&mut Args<'_, '_>) -> Operand,
}

/// Which of several errors among the arguments of a call is the call's.
#[derive(Clone, Copy, PartialEq, Eq)]
enum ErrorOrder {
    /// The one that the function finds first when it reads its arguments.
    Reading,
    /// The one of the last argument that is a cell, as the oracle takes the parameters off its
    /// stack, the last one first.
    LastCell,
    /// Like `LastCell`, for `INDEX`: its first argument is the reference it picks from, so an error in
    /// it is the result only when the others are valid, and a range in another is read where it meets the cell
    /// of the formula.
    LastCellAfterFirst,
    /// Like `LastCell`, for `VLOOKUP` and `HLOOKUP`: the index and the flag are read first, a range in them
    /// is read where it meets the cell of the formula, and an index outside the table is `Err:502` before
    /// the error of a cell in the searched value or the table.
    LastLookup,
    /// Like `LastCell`, for a function whose parameters are all numbers: a text that is not a number
    /// is found, and fails the call, at the place of its argument in the same order.
    LastNumeric,
    /// Like `LastCell`, for a function whose arguments are numbers that may not be negative and that take
    /// ranges: the last argument with an error, a negative number or a text that is not a number decides, and
    /// in a range the first cell with an error or a negative number.
    LastNonNegative,
    /// Like `LastCell`, for a function whose parameters are all single values: a range in one is
    /// read where it meets the cell of the formula.
    LastScalar,
    /// Like `LastScalar`, for `FIND`: a start under 1 or past the end of the text searched is `#VALUE!`
    /// before the error of a cell in the text to find.
    LastScalarFrom,
    /// Like `LastScalar`, for a function whose parameters have the kinds listed: a number that does not fit its
    /// kind is `Err:502` and a text that is not a number is `#VALUE!` where a number is wanted.
    LastTyped(&'static [Param]),
}

/// What a parameter of a function of text takes.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Param {
    Any,
    /// A number that is not negative (a zero that is not allowed is found after the arguments are read).
    NonNegative,
}

/// The kinds of the parameters of the functions of text whose numbers are checked as the arguments are read.
fn typed_kinds(name: &str) -> Option<&'static [Param]> {
    Some(match name {
        "LEFT" | "RIGHT" | "REPT" => &[Param::Any, Param::NonNegative],
        "MID" => &[Param::Any, Param::NonNegative, Param::NonNegative],
        "REPLACE" => &[
            Param::Any,
            Param::NonNegative,
            Param::NonNegative,
            Param::Any,
        ],
        "SUBSTITUTE" => &[Param::Any, Param::Any, Param::Any, Param::NonNegative],
        _ => return None,
    })
}

impl ErrorOrder {
    fn of(name: &str) -> Self {
        if matches!(name, "GCD" | "LCM") {
            return Self::LastNonNegative;
        }
        if let Some(kinds) = typed_kinds(name) {
            return Self::LastTyped(kinds);
        }
        if matches!(
            name,
            "ROUND"
                | "ROUNDUP"
                | "ROUNDDOWN"
                | "POWER"
                | "ATAN2"
                | "COMBIN"
                | "PERMUT"
                | "TRUNC"
                | "LOG"
                | "CEILING"
                | "FLOOR"
                | "CEILING.XCL"
                | "FLOOR.XCL"
                | "QUOTIENT"
                | "MROUND"
        ) {
            return Self::LastNumeric;
        }
        if matches!(
            name,
            "LEFT" | "RIGHT" | "MID" | "REPT" | "SEARCH" | "EXACT" | "SUBSTITUTE" | "REPLACE"
        ) {
            return Self::LastScalar;
        }
        if name == "FIND" {
            return Self::LastScalarFrom;
        }
        if name == "INDEX" {
            return Self::LastCellAfterFirst;
        }
        if matches!(name, "VLOOKUP" | "HLOOKUP") {
            return Self::LastLookup;
        }
        if matches!(
            name,
            "ROUND"
                | "ROUNDUP"
                | "ROUNDDOWN"
                | "POWER"
                | "ATAN2"
                | "LEFT"
                | "DATE"
                | "SUBSTITUTE"
                | "REPT"
                | "SUMPRODUCT"
                | "RIGHT"
                | "MID"
                | "FIND"
                | "SEARCH"
                | "REPLACE"
                | "EXACT"
                | "COMBIN"
                | "PERMUT"
                | "TRUNC"
                | "LOG"
                | "DOLLAR"
                | "CEILING"
                | "FLOOR"
                | "QUOTIENT"
                | "GCD"
                | "LCM"
                | "EDATE"
                | "EOMONTH"
                | "DATEDIF"
                | "NETWORKDAYS"
                | "WORKDAY"
                | "YEARFRAC"
                | "PV"
                | "FV"
                | "PMT"
                | "DELTA"
                | "TIME"
                | "RANK"
                | "NORMDIST"
                | "BINOMDIST"
                | "CONVERT"
                | "SUMIFS"
                | "BITAND"
        ) {
            Self::LastCell
        } else {
            Self::Reading
        }
    }
}

/// The arguments of a call, calculated when a function asks for them.
pub(crate) struct Args<'a, 'b> {
    pub(crate) site: &'a Site<'b>,
    pub(crate) nodes: &'a [Node],
    pub(crate) missing: &'a [bool],
    /// Values that stand for arguments, which are not calculated; empty when none does.
    pub(crate) fixed: &'a [Option<Value>],
    pub(crate) frame: &'a mut Frame,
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
        "CHAR" => (1, 1, character),
        "UNIQUE" => (1, 3, unique),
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
        "SUMPRODUCT" => (1, MANY, sumproduct),
        "COUNTIF" => (2, 2, countif),
        "SUMIF" => (2, 3, sumif),
        "SUMIFS" => (3, MANY, |a| conditional(a, Conditional::Sum)),
        "COUNTIFS" => (2, MANY, |a| conditional(a, Conditional::Count)),
        "AVERAGEIFS" => (3, MANY, |a| conditional(a, Conditional::Average)),
        "IFS" => (0, MANY, ifs),
        "TEXT" => (2, 2, text_function),
        "DOLLAR" => (1, 2, dollar),
        "SQRT" => (1, 1, sqrt),
        "LN" => (1, 1, ln),
        "POWER" => (2, 2, power_function),
        "MONTH" => (1, 1, |a| date_part(a, DatePart::Month)),
        "YEAR" => (1, 1, |a| date_part(a, DatePart::Year)),
        "DATE" => (3, 3, date_function),
        "DAYS360" => (2, 3, days360),
        "TODAY" => (0, 0, |_| number(crate::datetext::now().floor())),
        "NOW" => (0, 0, |_| number(crate::datetext::now())),
        "OFFSET" => (3, 5, offset),
        _ => modules::find(name)?,
    };
    Some(Spec {
        min,
        max,
        maps: modules::maps(name)
            || matches!(
                name,
                "ABS"
                    | "CHAR"
                    | "CONCATENATE"
                    | "INT"
                    | "ISNUMBER"
                    | "ISBLANK"
                    | "ROUND"
                    | "ROUNDUP"
                    | "ROUNDDOWN"
                    | "TRUNC"
                    | "MOD"
                    | "LEFT"
                    | "RIGHT"
                    | "LEN"
                    | "LOWER"
                    | "UPPER"
                    | "VALUE"
                    | "FIND"
                    | "SUBSTITUTE"
                    | "REPLACE"
            ),
        parenthesis_when_alone: name != "COUNTBLANK",
        analysis: modules::analysis(name),
        errors: ErrorOrder::of(name),
        run,
    })
}

/// Calculates a call, or the error of a call with the wrong number of arguments.
pub(crate) fn call(spec: &Spec, args: &mut Args<'_, '_>) -> Operand {
    let count = args.nodes.len();
    if spec.analysis && (count < spec.min || count > spec.max) {
        return error(ErrorKind::Other(EXTRA_ARGUMENT_IN_PAIR.into()));
    }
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
    if args.frame.array
        && spec.maps
        && let Some(result) = map_call(spec, args)
    {
        return result;
    }
    if spec.errors == ErrorOrder::LastNonNegative
        && let Some(failure) = non_negative_error(args)
    {
        return failure;
    }
    let result = (spec.run)(args);
    // A range that a function builds (`OFFSET`, `INDIRECT`) is read as one written in the formula is: it is an error
    // where a `MULTIPLE.OPERATIONS` replaces a cell of it.
    if let Operand::Area(area) = &result
        && args.site.reads_replaced(*area)
    {
        return error(ErrorKind::Other(EXTRA_ARGUMENT_IN_PAIR.into()));
    }
    if spec.errors != ErrorOrder::Reading
        && count >= 2
        && matches!(result, Operand::Scalar(Value::Error(_)))
    {
        return last_error_of_arguments(args, spec.errors, &result).unwrap_or(result);
    }
    result
}

/// The error of a call of `GCD` or `LCM` whose arguments are single values: the oracle takes the arguments from the
/// last, and the first that is an error, a text that is not a number (also a cell that holds one) or a negative
/// number (`Err:502`) decides. A range among the arguments is left to the calculation of the function.
fn non_negative_error(args: &mut Args<'_, '_>) -> Option<Operand> {
    let mut found = None;
    for at in (0..args.len()).rev() {
        if args.missing[at] {
            continue;
        }
        let value = match args.operand(at) {
            // An error written in the call is a wrong parameter, which the function decides.
            Operand::Scalar(Value::Error(_)) => return None,
            Operand::Scalar(value) => value,
            Operand::Area(area)
                if area.sheets.0 == area.sheets.1
                    && area.rows.0 == area.rows.1
                    && area.columns.0 == area.columns.1 =>
            {
                args.site
                    .cell_value(area.sheets.0, area.rows.0, area.columns.0)
            }
            _ => return None,
        };
        if found.is_none() {
            found = match &value {
                Value::Error(kind) => Some(kind.clone()),
                Value::Text(_) => number_of(&value).err(),
                _ => None,
            };
            if found.is_none() && number_of(&value).is_ok_and(|n| n < 0.0) {
                found = Some(ErrorKind::Other(INVALID_ARGUMENT.into()));
            }
        }
    }
    found.map(error)
}

/// The error that the oracle gives for a call whose arguments are cells that hold errors: the one of the
/// last cell. `None` when no argument is such a cell, or one is an error written or calculated in the
/// call, whose place in the order the function decides.
fn last_error_of_arguments(
    args: &mut Args<'_, '_>,
    order: ErrorOrder,
    result: &Operand,
) -> Option<Operand> {
    let numeric = order == ErrorOrder::LastNumeric;
    let typed = match order {
        ErrorOrder::LastTyped(kinds) => Some(kinds),
        _ => None,
    };
    let from = order == ErrorOrder::LastScalarFrom;
    let scalar = numeric
        || typed.is_some()
        || from
        || matches!(
            order,
            ErrorOrder::LastScalar | ErrorOrder::LastCellAfterFirst
        );
    if from
        && let (Ok(haystack), Ok(start)) = (text(args, 1), count_arg(args, 2, 1.0))
        && !(1.0..=count_as_float(haystack.chars().count())).contains(&start.trunc())
    {
        return Some(error(ErrorKind::Value));
    }
    if order == ErrorOrder::LastLookup {
        for at in (2..args.len()).rev() {
            match args.operand(at) {
                Operand::Scalar(Value::Error(_)) => return None,
                Operand::Scalar(_) => {}
                operand => {
                    if let Value::Error(kind) = args.site.scalar(operand) {
                        return Some(error(kind));
                    }
                }
            }
        }
        if matches!(result, Operand::Scalar(Value::Error(ErrorKind::Other(code))) if &**code == INVALID_ARGUMENT)
        {
            return None;
        }
    }
    let mut deferred: Option<Value> = None;
    let first = usize::from(order == ErrorOrder::LastCellAfterFirst);
    for at in first..args.len() {
        if args.missing[at] {
            continue;
        }
        let value = match args.operand(at) {
            Operand::Scalar(Value::Error(_)) => return None,
            Operand::Scalar(value) if numeric || typed.is_some() => value,
            Operand::Area(area)
                if scalar
                    || (area.sheets.0 == area.sheets.1
                        && area.rows.0 == area.rows.1
                        && area.columns.0 == area.columns.1) =>
            {
                args.site.scalar(Operand::Area(area))
            }
            _ => continue,
        };
        let kind = typed.and_then(|kinds| kinds.get(at).copied());
        match value {
            Value::Error(_) => deferred = Some(value),
            _ if kind.is_some_and(|kind| kind != Param::Any) => match number_of(&value) {
                Err(failure) => deferred = Some(Value::Error(failure)),
                Ok(n) => {
                    if n.trunc() < 0.0 {
                        deferred = Some(Value::Error(ErrorKind::Other(INVALID_ARGUMENT.into())));
                    }
                }
            },
            _ if numeric => {
                if let Err(kind) = number_of(&value) {
                    deferred = Some(Value::Error(kind));
                }
            }
            _ => {}
        }
    }
    deferred.map(Operand::Scalar)
}

/// Whether an operand is a range of several sheets, which a calculation item by item rejects.
fn spans_sheets(operand: &Operand) -> bool {
    matches!(operand, Operand::Area(area) if area.sheets.0 != area.sheets.1)
}

/// Calculates a call item by item where an argument is a rectangle of more than one value.
fn map_call(spec: &Spec, args: &mut Args<'_, '_>) -> Option<Operand> {
    let operands: Vec<Operand> = (0..args.len())
        .map(|at| {
            if args.missing[at] {
                Operand::Scalar(Value::Empty)
            } else {
                args.operand(at)
            }
        })
        .collect();
    if operands.iter().any(spans_sheets) {
        return Some(parameter_error());
    }
    let grids: Vec<Option<Grid>> = operands
        .iter()
        .map(|operand| crate::eval::grid_mapped(args.site, operand, args.frame.inline_only))
        .collect();
    if grids.iter().all(Option::is_none) {
        return None;
    }
    let (mut rows, mut columns) = (1, 1);
    for grid in grids.iter().flatten() {
        match (stretch(rows, grid.rows), stretch(columns, grid.columns)) {
            (Some(r), Some(c)) => (rows, columns) = (r, c),
            _ => return Some(error(ErrorKind::Value)),
        }
    }
    let singles: Vec<Value> = operands
        .iter()
        .zip(&grids)
        .map(|(operand, grid)| match grid {
            Some(_) => Value::Empty,
            None => args.site.scalar(operand.clone()),
        })
        .collect();
    let mut values = Vec::with_capacity(rows * columns);
    for row in 0..rows {
        for column in 0..columns {
            let nodes: Vec<Node> = grids
                .iter()
                .zip(&singles)
                .map(|(grid, single)| {
                    let value = grid.as_ref().map_or_else(
                        || single.clone(),
                        |grid| {
                            grid.values[(row % grid.rows) * grid.columns + column % grid.columns]
                                .clone()
                        },
                    );
                    constant(Operand::Scalar(value))
                })
                .collect();
            let mut inner = Args {
                site: args.site,
                nodes: &nodes,
                missing: args.missing,
                fixed: &[],
                frame: &mut Frame::default(),
            };
            let operand = (spec.run)(&mut inner);
            values.push(args.site.scalar(operand));
        }
    }
    Some(Operand::Array(Array { columns, values }))
}

impl Args<'_, '_> {
    fn len(&self) -> usize {
        self.nodes.len()
    }

    /// The argument at `at` as the one that the function takes, which tells the number format of
    /// the result.
    fn take(&mut self, at: usize) -> Operand {
        let operand = self.operand(at);
        self.frame.taken = Some(at);
        operand
    }

    fn operand(&mut self, at: usize) -> Operand {
        if let Some(Some(value)) = self.fixed.get(at) {
            return Operand::Scalar(value.clone());
        }
        (self.nodes[at])(self.site, self.frame)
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
        self.walk_units(|item| {
            if let Some(item) = item {
                visit(item);
            }
        });
    }

    /// Like [`Args::walk`], and hands `None` after each unit that `LibreOffice` adds up apart
    /// before it adds the results: a value written in the call, an array, and each column of a
    /// reference.
    fn walk_units(&mut self, visit: impl FnMut(Option<Item<'_>>)) {
        let ats: Vec<usize> = (0..self.len()).collect();
        self.walk_units_of(&ats, visit);
    }

    /// Like [`Args::walk_units`], for the arguments at `ats`, in that order.
    fn walk_units_of(&mut self, ats: &[usize], mut visit: impl FnMut(Option<Item<'_>>)) {
        self.walk_blocks_of(ats, |item, _| visit(item));
    }

    /// Like [`Args::walk_units_of`], and tells with each item whether it opens a block: the cells
    /// of a column whose formulas follow each other are a block that `LibreOffice` reads together.
    fn walk_blocks_of(&mut self, ats: &[usize], mut visit: impl FnMut(Option<Item<'_>>, bool)) {
        for at in ats.iter().copied() {
            if self.missing[at] {
                visit(Some(Item::Direct(&Value::Number(0.0))), true);
                visit(None, false);
                continue;
            }
            match self.operand(at) {
                Operand::Scalar(value) => {
                    visit(Some(Item::Direct(&value)), true);
                    visit(None, false);
                }
                Operand::Area(area) => each_cell_by_column(self.site, area, &mut visit),
                Operand::Areas(areas) => {
                    for area in areas {
                        each_cell_by_column(self.site, area, &mut visit);
                    }
                }
                Operand::Array(array) => {
                    if array
                        .values
                        .iter()
                        .any(|value| matches!(value, Value::Text(_)))
                    {
                        self.frame.array_text = true;
                    }
                    for value in &array.values {
                        visit(Some(Item::Cell(as_ref(value))), true);
                    }
                    visit(None, false);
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
        Value::EmptyResult => ValueRef::Number(0.0),
        Value::Number(number) => ValueRef::Number(*number),
        Value::Bool(flag) => ValueRef::Bool(*flag),
        Value::Text(text) => ValueRef::Text(text),
        Value::Error(kind) => ValueRef::Error(kind.clone()),
    }
}

/// Hands the cells of `area` that hold something to `visit`, column by column.
fn each_cell(site: &Site<'_>, area: Resolved, visit: &mut impl FnMut(Item<'_>)) {
    each_cell_by_column(site, area, &mut |item, _| {
        if let Some(item) = item {
            visit(item);
        }
    });
}

/// Like [`each_cell`], and hands `None` after the cells of each column. The flag that comes with a
/// cell is true when it opens a block: a cell that holds a formula (or an error, which only a
/// formula gives) directly under another one of the same column belongs to the block of that one.
fn each_cell_by_column(
    site: &Site<'_>,
    area: Resolved,
    visit: &mut impl FnMut(Option<Item<'_>>, bool),
) {
    let count = area.sheets.1 - area.sheets.0 + 1;
    for (offset, view) in site
        .workbook
        .sheets()
        .skip(area.sheets.0)
        .take(count)
        .enumerate()
    {
        let sheet = area.sheets.0 + offset;
        let first = sheetrs_core::CellPos {
            row: area.rows.0,
            col: area.columns.0,
        };
        let last = sheetrs_core::CellPos {
            row: area.rows.1,
            col: area.columns.1,
        };
        let mut column = None;
        // The row of the last cell of the column when it holds a formula.
        let mut formula_row: Option<u32> = None;
        for (pos, cell) in view.cells_in(first, last) {
            if column.is_some_and(|before| before != pos.col) {
                visit(None, false);
                formula_row = None;
            }
            column = Some(pos.col);
            let formula = cell.formula.is_some() || matches!(cell.value, ValueRef::Error(_));
            let opens = !(formula && formula_row.is_some_and(|row| row + 1 == pos.row));
            formula_row = formula.then_some(pos.row);
            match site.read_as_shown(sheet, pos, &cell) {
                Some(value) => visit(Some(Item::Cell(as_ref(&value))), opens),
                None => visit(Some(Item::Cell(cell.value)), opens),
            }
        }
        if column.is_some() {
            visit(None, false);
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
    let first = args.operand(0);
    // A condition of several values chooses item by item, where the formula is an array formula or
    // the condition is written as an array; a range is one value where the folding of a function
    // forces the array mode only for what is written in the call.
    let ranges_map = args.frame.array && !args.frame.inline_only;
    if (ranges_map || !matches!(first, Operand::Area(_) | Operand::Areas(_)))
        && let Some(grid) = crate::eval::grid_of(args.site, &first)
    {
        return if_items(args, &grid);
    }
    let condition = match number_of(&args.site.scalar(first)) {
        Ok(number) => !same(number, 0.0),
        Err(kind) => return error(kind),
    };
    let at = if condition { 1 } else { 2 };
    if at < args.len() {
        args.take(at)
    } else {
        boolean(condition)
    }
}

/// `IF` over the items of a condition: each takes the value of the item at its place of the
/// argument that its truth picks, or the argument itself when it is one value.
fn if_items(args: &mut Args<'_, '_>, grid: &crate::eval::Grid) -> Operand {
    let mut branches: [Option<Operand>; 2] = [None, None];
    let mut values = Vec::with_capacity(grid.values.len());
    for (index, value) in grid.values.iter().enumerate() {
        let truth = match value {
            Value::Error(kind) => Err(kind.clone()),
            other => crate::eval::number_of(other).map(|number| !same(number, 0.0)),
        };
        let truth = match truth {
            Ok(truth) => truth,
            Err(kind) => {
                values.push(Value::Error(kind));
                continue;
            }
        };
        let which = usize::from(!truth);
        let branch = if which + 1 < args.len() {
            branches[which]
                .get_or_insert_with(|| args.operand(which + 1))
                .clone()
        } else {
            boolean(truth)
        };
        let (row, column) = (index / grid.columns, index % grid.columns);
        values.push(match crate::eval::grid_of(args.site, &branch) {
            Some(grid) => grid.item_or_unavailable(row, column),
            None => args.site.scalar(branch),
        });
    }
    Operand::Array(Array {
        columns: grid.columns,
        values,
    })
}

fn iferror(args: &mut Args<'_, '_>) -> Operand {
    if args.missing[0] {
        return error(ErrorKind::Other(MISSING_FIRST_ARGUMENT.into()));
    }
    let first = args.operand(0);
    // A union is no error, though no single value can be read from it.
    if matches!(first, Operand::Areas(_)) {
        args.frame.taken = Some(0);
        return first;
    }
    match args.site.scalar(first.clone()) {
        Value::Error(_) if args.missing[1] => number(0.0),
        Value::Error(_) => args.take(1),
        _ => {
            args.frame.taken = Some(0);
            first
        }
    }
}

/// `AND` and `OR`: the logical values of the arguments, and the error of the last argument that has one (the first
/// of its cells), where an error written in the call comes before the others.
fn logical(args: &mut Args<'_, '_>, all: bool) -> Operand {
    let mut written = None;
    let mut from_cell = None;
    let mut seen = false;
    let mut result = all;
    args.frame.array_text = false;
    let ats: Vec<usize> = (0..args.len()).rev().collect();
    args.walk_units_of(&ats, |item| {
        let Some(item) = item else { return };
        let flag = match item {
            Item::Direct(Value::Number(n)) => Some(!same(*n, 0.0)),
            Item::Direct(Value::Bool(b)) => Some(*b),
            Item::Direct(Value::Error(kind)) => {
                // The first of those written, which is the last found from the end.
                written = Some(kind.clone());
                None
            }
            Item::Direct(Value::Empty | Value::EmptyResult) => Some(false),
            Item::Direct(Value::Text(_)) => {
                written = Some(ErrorKind::Value);
                None
            }
            Item::Cell(ValueRef::Number(n)) => Some(!same(n, 0.0)),
            Item::Cell(ValueRef::Bool(b)) => Some(b),
            Item::Cell(ValueRef::Error(kind)) => {
                from_cell.get_or_insert(kind);
                None
            }
            Item::Cell(ValueRef::Empty | ValueRef::Text(_)) => None,
        };
        if let Some(flag) = flag {
            seen = true;
            result = if all { result && flag } else { result || flag };
        }
    });
    if args.frame.array_text {
        // A text in an array written in the call is an invalid argument.
        return error(ErrorKind::Other("Err:502".into()));
    }
    match written.or(from_cell) {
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
    sum: Sum,
    /// The sum of the unit that is being added, when the units are added apart.
    unit: Sum,
    smallest: f64,
    largest: f64,
    error: Option<ErrorKind>,
}

impl Summary {
    fn take(&mut self, value: f64, by_unit: bool) {
        if by_unit {
            self.unit.push(value);
        } else {
            self.sum.push(value);
        }
        // The first of two equal numbers in the order of the walk is kept, which tells `-0` from `0`.
        if self.count < 1.0 || value < self.smallest {
            self.smallest = value;
        }
        if self.count < 1.0 || value > self.largest {
            self.largest = value;
        }
        self.count += 1.0;
    }
}

/// Folds the numbers the arguments of an aggregate stand for, from the last argument to the
/// first as the oracle does; `on_text` is the error of a text written in the call. The result is
/// the error written in the call (the first written) or else the first of the others in the order
/// of the walk: the error of a text written in the call, and the error that a column of a reference
/// gives. A column gives its first error and, for the sums (`by_unit`), the first error of the
/// last block of formulas that has one.
fn summarize(args: &mut Args<'_, '_>, on_text: &ErrorKind, by_unit: bool) -> Summary {
    let mut summary = Summary {
        count: 0.0,
        sum: Sum::default(),
        unit: Sum::default(),
        smallest: 0.0,
        largest: 0.0,
        error: None,
    };
    let (mut written, mut walked, mut column, mut in_error_block): (
        Option<ErrorKind>,
        Option<ErrorKind>,
        Option<ErrorKind>,
        bool,
    ) = (None, None, None, false);
    let ats: Vec<usize> = (0..args.len()).rev().collect();
    args.walk_blocks_of(&ats, |item, opens| {
        let Some(item) = item else {
            if by_unit {
                let unit = std::mem::take(&mut summary.unit);
                summary.sum.push(unit.result());
            }
            let ended = column.take();
            if walked.is_none() {
                walked = ended;
            }
            in_error_block = false;
            return;
        };
        if opens {
            in_error_block = false;
        }
        let outcome = match item {
            Item::Direct(Value::Number(n)) => Ok(Some(*n)),
            Item::Direct(Value::Bool(b)) => Ok(Some(f64::from(u8::from(*b)))),
            Item::Direct(Value::Empty | Value::EmptyResult) => Ok(Some(0.0)),
            Item::Direct(Value::Text(_)) => {
                walked.get_or_insert_with(|| on_text.clone());
                Ok(None)
            }
            Item::Direct(Value::Error(kind)) => {
                written = Some(kind.clone());
                Ok(None)
            }
            Item::Cell(ValueRef::Number(n)) => Ok(Some(n)),
            Item::Cell(ValueRef::Bool(b)) => Ok(Some(f64::from(u8::from(b)))),
            Item::Cell(ValueRef::Empty | ValueRef::Text(_)) => Ok(None),
            Item::Cell(ValueRef::Error(kind)) => Err(kind),
        };
        match outcome {
            Ok(Some(n)) => summary.take(n, by_unit),
            Ok(None) => {}
            Err(kind) if by_unit => {
                if !in_error_block {
                    column = Some(kind);
                    in_error_block = true;
                }
            }
            Err(kind) => {
                column.get_or_insert(kind);
            }
        }
    });
    summary.error = written.or(walked);
    summary
}

fn count_as_float(count: usize) -> f64 {
    f64::from(u32::try_from(count).unwrap_or(u32::MAX))
}

fn finite(value: f64) -> Operand {
    if value.is_finite() {
        number(value)
    } else {
        error(ErrorKind::Num)
    }
}

fn sum(args: &mut Args<'_, '_>) -> Operand {
    let summary = summarize(args, &ErrorKind::Value, true);
    summary
        .error
        .map_or_else(|| finite(summary.sum.result()), error)
}

fn average(args: &mut Args<'_, '_>) -> Operand {
    let summary = summarize(args, &ErrorKind::Value, false);
    match summary.error {
        Some(kind) => error(kind),
        None if summary.count < 1.0 => error(ErrorKind::DivZero),
        None => {
            let total = summary.sum.result();
            if total.is_finite() {
                number(total / summary.count)
            } else {
                error(ErrorKind::Num)
            }
        }
    }
}

fn extreme(args: &mut Args<'_, '_>, smallest: bool) -> Operand {
    let summary = summarize(args, &ErrorKind::Other(TEXT_IN_PARAMETERS.into()), false);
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
            Item::Direct(Value::Number(_) | Value::Bool(_) | Value::Empty | Value::EmptyResult)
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
pub(crate) enum Rounding {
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

pub(crate) fn round_to(value: f64, digits: f64, mode: Rounding) -> f64 {
    if digits >= 0.0 {
        let scale = fmath::powf(10_f64, digits);
        let scaled = value * scale;
        if !scaled.is_finite() {
            return value;
        }
        let result = round_scaled(scaled, mode) / scale;
        if result.is_finite() { result } else { value }
    } else {
        let scale = fmath::powf(10_f64, -digits);
        if !scale.is_finite() {
            return 0.0;
        }
        round_scaled(value / scale, mode) * scale
    }
}

/// What the oracle adds before it cuts a number scaled to the places of a rounding, so that a
/// number that is a few units of the last place of 15 digits under a half is rounded as if it were it:
/// for a number whose first digit is the power of ten `e` from 0 to 13, `9E-(15-e)`; `9E-15` under 1; and
/// none from `1E14`.
const CORRECTIONS: &[f64] = &[
    9e-15, 9e-14, 9e-13, 9e-12, 9e-11, 9e-10, 9e-9, 9e-8, 9e-7, 9e-6, 9e-5, 9e-4, 9e-3, 9e-2,
];

fn correction(magnitude: f64) -> f64 {
    if magnitude <= 0.0 {
        return CORRECTIONS[0];
    }
    let exponent = fmath::log10(magnitude).floor();
    if exponent < 0.0 {
        CORRECTIONS[0]
    } else if exponent >= 14.0 {
        0.0
    } else {
        CORRECTIONS[usize::try_from(crate::numbers::whole(exponent).unwrap_or(0)).unwrap_or(0)]
    }
}

fn round_scaled(scaled: f64, mode: Rounding) -> f64 {
    let magnitude = scaled.abs();
    let corrected = match mode {
        Rounding::Nearest => (magnitude + 0.5 + correction(magnitude)).floor(),
        Rounding::AwayFromZero => {
            let cut = (magnitude - correction(magnitude)).ceil();
            if cut <= 0.0 && magnitude > 0.0 {
                1.0
            } else {
                cut
            }
        }
        Rounding::TowardZero => cut_to_whole(magnitude),
    };
    corrected.copysign(scaled)
}

/// Cuts a number that is not negative to its whole part as the oracle does: the number rounded first to
/// 15 significant digits (a half away from zero), so that one within half a unit of the 15th digit under
/// a whole number is that number; under `0.1`, which that rounding cannot take to 1, and from `1E12` the
/// number is cut as it is. The 15 digits are counted
/// from the logarithm of the number, which `fmath` takes from `libm`: within a unit of the last place
/// of a power of ten it can be the other power than the oracle's.
fn cut_to_whole(magnitude: f64) -> f64 {
    if magnitude >= 1e12 || magnitude < 0.1 {
        return magnitude.floor();
    }
    let exponent = fmath::log10(magnitude).floor();
    let scale = fmath::powf(10_f64, 14.0 - exponent);
    ((magnitude * scale + 0.5).floor() / scale).floor()
}

fn modulo(args: &mut Args<'_, '_>) -> Operand {
    // The divisor is read first: an error in it, and then a zero in it, come before an error in the dividend.
    let divisor = args.number(1);
    let b = match divisor {
        Ok(b) if same(b, 0.0) => return error(ErrorKind::DivZero),
        Ok(b) => b,
        Err(kind) => return error(kind),
    };
    let a = match args.number(0) {
        Ok(a) => a,
        Err(kind) => return error(kind),
    };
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
    crate::numbers::whole(value.max(0.0))
        .and_then(|count| usize::try_from(count).ok())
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
    Operand::Scalar(text_value(text))
}

/// The most UTF-16 units that a text of the office holds.
pub(crate) const MAX_TEXT_UNITS: usize = (1 << 28) - 1;

/// Whether a text being built is already longer than one of the office, as a unit takes at most
/// three bytes: what builds a text stops there instead of exhausting memory.
pub(crate) fn overflows(built: &str) -> bool {
    built.len() > 3 * MAX_TEXT_UNITS
}

/// The value of the text that a function or an operator builds: `Err:513` when it is longer than
/// a text of the office.
pub(crate) fn text_value(text: String) -> Value {
    // A text has at least as many bytes as units, so most are not counted.
    if text.len() > MAX_TEXT_UNITS && text.encode_utf16().count() > MAX_TEXT_UNITS {
        Value::Error(ErrorKind::Other("Err:513".into()))
    } else {
        Value::Text(text.into())
    }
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
            Operand::Area(area) => values.extend(ordered_values_read(args.site, area, dense)),
            Operand::Areas(areas) => {
                for area in areas {
                    values.extend(ordered_values_read(args.site, area, dense));
                }
            }
            Operand::Array(array) => values.extend(array.values),
        }
    }
    values
}

/// What the oracle gives for `CHAR` of a code from 128 to 255 on Linux with a UTF-8 locale.
const LONE_BYTE: char = '\u{FFFD}';

/// `CHAR`: the character of a code from 0 to 127, and [`LONE_BYTE`] for a code up to 255; the
/// decimals are cut before the code is checked against that range.
fn character(args: &mut Args<'_, '_>) -> Operand {
    let code = match args.number(0) {
        Ok(code) => code,
        Err(kind) => return error(kind),
    };
    let Some(code) = crate::numbers::whole(code).and_then(|code| u8::try_from(code).ok()) else {
        return invalid();
    };
    let character = if code < 128 {
        char::from(code)
    } else {
        LONE_BYTE
    };
    string(character.to_string())
}

/// What makes two values the same item for `UNIQUE`: texts that differ only in case are one, and
/// so are a number, the boolean that is that number and the text that writes it.
#[derive(PartialEq, Eq, Hash)]
enum Identity {
    Empty,
    Error(String),
    Item(String),
}

fn identity(value: &Value) -> Identity {
    match value {
        Value::Empty => Identity::Empty,
        Value::Error(kind) => Identity::Error(kind.as_text().to_owned()),
        Value::Text(text) => Identity::Item(text.to_lowercase()),
        other => Identity::Item(text_of(other)),
    }
}

/// `UNIQUE`: the rows of a rectangle, or its columns, without the repeated ones, or only the ones
/// that are not repeated. A single value written in the call is not a rectangle.
fn unique(args: &mut Args<'_, '_>) -> Operand {
    let (rows, columns, values) = match args.operand(0) {
        Operand::Area(area) if area.sheets.0 == area.sheets.1 => {
            let size =
                |span: (u32, u32)| usize::try_from(span.1 - span.0 + 1).unwrap_or(usize::MAX);
            (
                size(area.rows),
                size(area.columns),
                ordered_values(args.site, area, true),
            )
        }
        Operand::Array(array) => {
            let columns = array.columns.max(1);
            (array.values.len() / columns, columns, array.values)
        }
        Operand::Area(_) => return error(ErrorKind::Value),
        Operand::Scalar(Value::Error(kind)) => return error(kind),
        Operand::Scalar(_) | Operand::Areas(_) => return parameter_error(),
    };
    let mut flags = [false; 2];
    for (at, flag) in flags.iter_mut().enumerate() {
        if args.len() > at + 1 {
            match args.number(at + 1) {
                Ok(number) => *flag = !same(number, 0.0),
                Err(kind) => return error(kind),
            }
        }
    }
    let [by_column, exactly_once] = flags;
    let (lines, length) = if by_column {
        (columns, rows)
    } else {
        (rows, columns)
    };
    let item = |line: usize, at: usize| {
        if by_column {
            &values[at * columns + line]
        } else {
            &values[line * columns + at]
        }
    };
    let keys: Vec<Vec<Identity>> = (0..lines)
        .map(|line| (0..length).map(|at| identity(item(line, at))).collect())
        .collect();
    let mut counts: HashMap<&Vec<Identity>, usize> = HashMap::new();
    if exactly_once {
        for key in &keys {
            *counts.entry(key).or_default() += 1;
        }
    }
    let mut seen = HashSet::new();
    let chosen: Vec<usize> = (0..lines)
        .filter(|&line| {
            let key = &keys[line];
            if exactly_once {
                counts[key] == 1
            } else {
                seen.insert(key)
            }
        })
        .collect();
    if chosen.is_empty() {
        return error(ErrorKind::Na);
    }
    let result: Vec<Value> = if by_column {
        (0..length)
            .flat_map(|at| chosen.iter().map(move |&line| (line, at)))
            .map(|(line, at)| item(line, at).clone())
            .collect()
    } else {
        chosen
            .iter()
            .flat_map(|&line| (0..length).map(move |at| (line, at)))
            .map(|(line, at)| item(line, at).clone())
            .collect()
    };
    Operand::Array(Array {
        columns: if by_column { chosen.len() } else { columns },
        values: result,
    })
}

fn concatenate(args: &mut Args<'_, '_>) -> Operand {
    let mut joined = String::new();
    for at in 0..args.len() {
        match text(args, at) {
            Ok(part) if !overflows(&joined) => joined.push_str(&part),
            // The arguments that follow are read all the same, for their errors.
            Ok(_) => {}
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
            other if !overflows(&joined) => joined.push_str(&text_of(&other)),
            _ => {}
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
        if overflows(&joined) {
            break;
        }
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
    let (needle, haystack, start) = (text(args, 0), text(args, 1), count_arg(args, 2, 1.0));
    // A start under 1 or past the end of the text is `#VALUE!` before the error of the text to find is read.
    if let (Ok(haystack), Ok(start)) = (&haystack, &start)
        && !(1.0..=count_as_float(haystack.chars().count())).contains(&start.trunc())
    {
        return error(ErrorKind::Value);
    }
    let (needle, haystack, start) = match (needle, haystack, start) {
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
    while let Some(at) = rest.find(&old)
        && !overflows(&result)
    {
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
fn resolve_area(args: &mut Args<'_, '_>, at: usize) -> Option<Resolved> {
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
    let Some(area) = resolve_area(args, 0) else {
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
    let area = resolve_area(args, 0)?;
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
    let several_cells = resolve_area(args, 0)
        .is_some_and(|area| area.rows.0 != area.rows.1 || area.columns.0 != area.columns.1);
    match single_cell(args) {
        None if several_cells => error(ErrorKind::Value),
        None => error(ErrorKind::Na),
        Some((sheet, row, column)) => {
            let braced = args.site.in_array(sheet, row, column);
            args.site.formula_text(sheet, row, column).map_or_else(
                || error(ErrorKind::Na),
                |text| {
                    string(if braced {
                        format!("{{={text}}}")
                    } else {
                        format!("={text}")
                    })
                },
            )
        }
    }
}

/// The rows and columns a rectangle of values has.
struct Size {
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
fn index_cell(grid: &Size, row: usize, column: usize, only_row: bool) -> (usize, usize) {
    if only_row && grid.rows == 1 {
        (1, row)
    } else {
        (row, column)
    }
}

fn pick_area(area: Resolved, row: usize, column: usize, only_row: bool) -> Operand {
    let grid = Size {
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
    let grid = Size {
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
    crate::matcher::wildcard_whole(pattern, text)
}

/// A row or a column of cells that a lookup looks at one by one, so that it reads only the cells
/// it needs.
enum Line {
    /// The cells from the first one, as many as the length, down a column or along a row.
    Cells {
        sheet: usize,
        row: u32,
        column: u32,
        vertical: bool,
        length: usize,
    },
    Values(Vec<Value>),
}

impl Line {
    /// The indexes of the cells that hold something, without reading their values.
    fn present(&self, site: &Site<'_>) -> Vec<usize> {
        match self {
            Self::Values(values) => (0..values.len())
                .filter(|at| !matches!(values[*at], Value::Empty))
                .collect(),
            Self::Cells {
                sheet,
                row,
                column,
                vertical,
                length,
            } => {
                let last = u32::try_from(length.saturating_sub(1)).unwrap_or(u32::MAX);
                let (end_row, end_column) = if *vertical {
                    (row.saturating_add(last), *column)
                } else {
                    (*row, column.saturating_add(last))
                };
                let Some(view) = site.workbook.sheets().nth(*sheet) else {
                    return Vec::new();
                };
                view.cells_in(
                    sheetrs_core::CellPos {
                        row: *row,
                        col: *column,
                    },
                    sheetrs_core::CellPos {
                        row: end_row,
                        col: end_column,
                    },
                )
                .filter_map(|(pos, _)| {
                    let offset = if *vertical {
                        pos.row - row
                    } else {
                        pos.col - column
                    };
                    usize::try_from(offset).ok()
                })
                .collect()
            }
        }
    }

    /// The value of the cell at `index`.
    fn value(&self, site: &Site<'_>, index: usize) -> Value {
        match self {
            Self::Values(values) => values[index].clone(),
            Self::Cells {
                sheet,
                row,
                column,
                vertical,
                ..
            } => {
                let offset = u32::try_from(index).unwrap_or(u32::MAX);
                if *vertical {
                    site.cell_value(*sheet, row.saturating_add(offset), *column)
                } else {
                    site.cell_value(*sheet, *row, column.saturating_add(offset))
                }
            }
        }
    }
}

/// The row or column that a lookup argument stands for, when it is one.
fn lookup_line(args: &mut Args<'_, '_>, at: usize) -> Option<Line> {
    match args.operand(at) {
        Operand::Area(area) => {
            if area.rows.0 != area.rows.1 && area.columns.0 != area.columns.1 {
                return None;
            }
            let vertical = area.rows.0 != area.rows.1;
            let span = if vertical {
                area.rows.1 - area.rows.0
            } else {
                area.columns.1 - area.columns.0
            };
            Some(Line::Cells {
                sheet: area.sheets.0,
                row: area.rows.0,
                column: area.columns.0,
                vertical,
                length: usize::try_from(span).ok()? + 1,
            })
        }
        Operand::Array(array) => {
            if array.columns > 1 && array.values.len() > array.columns {
                return None;
            }
            Some(Line::Values(array.values))
        }
        Operand::Scalar(value) => Some(Line::Values(vec![value])),
        Operand::Areas(_) => None,
    }
}

fn matching(args: &mut Args<'_, '_>) -> Operand {
    // The error of a cell that holds the searched value is the error of the call, the one of a value
    // calculated in the call is a wrong parameter.
    let from_cell = matches!(args.operand(0), Operand::Area(_));
    let wanted = args.scalar(0);

    let kind = if args.len() > 2 {
        match args.number(2) {
            Ok(n) => n.trunc(),
            Err(e) => return error(e),
        }
    } else {
        1.0
    };
    let Some(line) = lookup_line(args, 1) else {
        return parameter_error();
    };
    if from_cell && let Value::Error(kind) = &wanted {
        return error(kind.clone());
    }
    if matches!(wanted, Value::Error(_)) || kind.abs() > 1.0 {
        return parameter_error();
    }
    let found = if same(kind, 0.0) {
        first_equal(args.site, &line, &wanted)
    } else {
        sorted_match(args.site, &line, &wanted, kind > 0.0, false)
    };
    found.map_or_else(|| error(ErrorKind::Na), |at| count_result(at + 1))
}

/// The index of the first cell of the line that holds what `wanted` finds, reading cells until
/// it is found.
fn first_equal(site: &Site<'_>, line: &Line, wanted: &Value) -> Option<usize> {
    let matcher = match wanted {
        Value::Text(pattern) => Some(Matcher::for_cells(site.workbook.config(), pattern)),
        _ => None,
    };
    line.present(site)
        .into_iter()
        .find(|at| exact_match(wanted, matcher.as_ref(), &line.value(site, *at)))
}

fn exact_match(wanted: &Value, matcher: Option<&Matcher>, value: &Value) -> bool {
    match (wanted, value) {
        (Value::Text(_), Value::Text(text)) => {
            matcher.is_some_and(|matcher| matcher.is_match(text))
        }
        // A text finds the number or the boolean that is written as it is.
        (Value::Text(text), Value::Number(n)) => {
            text.as_ref() == crate::eval::text_of(&Value::Number(*n))
        }
        (Value::Text(text), Value::Bool(flag)) => {
            crate::locale_scope::with(|locale| locale.boolean_of(text)) == Some(*flag)
        }
        (Value::Text(_) | Value::Empty, _) | (_, Value::Text(_) | Value::Empty) => false,
        _ => crate::eval::compare(wanted, value, false).is_eq(),
    }
}

/// The index of the last value not over `wanted` in a line that is in order (or, if not
/// `ascending`, the last not under it), after the leading cells of a sheet that are of the other
/// kind than `wanted` (see the lookups in `values.md`). With `equal_goes_past` an item equal to
/// `wanted` is one that the search goes past, which is how `LOOKUP` and `VLOOKUP` search; otherwise
/// the search stops at it. A list written in the call is halved from
/// both ends ([`halve_list`]), a row of cells is read from its start while its cells are not over
/// `wanted`, and a column is halved to the cells that hold something, reading only those it
/// halves to.
fn sorted_match(
    site: &Site<'_>,
    line: &Line,
    wanted: &Value,
    ascending: bool,
    equal_goes_past: bool,
) -> Option<usize> {
    let is_text = |value: &Value| matches!(value, Value::Text(_));
    let mut places = line.present(site);
    // The cells of a sheet start where the first one of the kind of `wanted` is, so that a
    // header of texts above numbers is not looked at.
    if ascending && matches!(line, Line::Cells { .. }) {
        let header = places
            .iter()
            .take_while(|at| is_text(&line.value(site, **at)) != is_text(wanted))
            .count();
        places.drain(..header);
    }
    // Where the value at the `at`-th place is, against `wanted`, in the order of the search: `Less`
    // is a value that the search goes past.
    let compare_at = |at: usize| {
        let ordering = crate::eval::compare(&line.value(site, places[at]), wanted, false);
        match (ascending, ordering) {
            (_, Ordering::Equal) if equal_goes_past => Ordering::Less,
            (true, ordering) => ordering,
            (false, ordering) => ordering.reverse(),
        }
    };
    let found = match line {
        Line::Values(_) => halve_list(places.len(), compare_at),
        Line::Cells {
            vertical: false, ..
        } => scan_row(places.len(), compare_at),
        Line::Cells { .. } => {
            let (mut low, mut high) = (1_usize, places.len());
            while low <= high {
                let middle = low + (high - low) / 2;
                if compare_at(middle - 1).is_le() {
                    low = middle + 1;
                } else {
                    high = middle - 1;
                }
            }
            high.checked_sub(1)
        }
    };
    let found = places.get(found?).copied()?;
    // A text finds no number and a number finds no text.
    (is_text(&line.value(site, found)) == is_text(wanted)).then_some(found)
}

/// The last of the equal items that follow the item `from`, which is one of them.
fn last_equal(count: usize, compare_at: &impl Fn(usize) -> Ordering, from: usize) -> usize {
    (from + 1..count)
        .take_while(|at| compare_at(*at).is_eq())
        .last()
        .unwrap_or(from)
}

/// The position that the oracle finds in a row of `count` cells that is not in order, where
/// `compare_at` tells a cell against the searched value (`Less` for a cell to go past): the cells
/// are read from the start up to the first one that is not gone past, and an equal one gives the
/// last of the equal cells that follow it.
fn scan_row(count: usize, compare_at: impl Fn(usize) -> Ordering) -> Option<usize> {
    let mut gone_past = None;
    for at in 0..count {
        match compare_at(at) {
            Ordering::Less => gone_past = Some(at),
            Ordering::Equal => return Some(last_equal(count, &compare_at, at)),
            Ordering::Greater => break,
        }
    }
    gone_past
}

/// The position that the oracle finds in a list of `count` items that is not in order, where
/// `compare_at` tells an item against the searched value (`Less` for an item to go past). The
/// search keeps the last item it went past and the first one it did not, starts with the first and
/// the last item and halves what is between them, and stops at an equal item, which gives the last
/// of the equal items that follow it. When the first item was never gone past, it is the only
/// one looked at, to say that none is.
fn halve_list(count: usize, compare_at: impl Fn(usize) -> Ordering) -> Option<usize> {
    let last_equal = |from: usize| last_equal(count, &compare_at, from);
    let (mut low, mut high) = (0_usize, count.checked_sub(1)?);
    while high - low > 1 {
        let middle = low + (high - low) / 2;
        match compare_at(middle) {
            Ordering::Less => low = middle,
            Ordering::Equal => return Some(last_equal(middle)),
            Ordering::Greater => high = middle,
        }
    }
    if low == 0 {
        match compare_at(0) {
            Ordering::Equal => return Some(last_equal(0)),
            Ordering::Greater => return None,
            Ordering::Less => {}
        }
    }
    if high != low {
        match compare_at(high) {
            Ordering::Equal => return Some(last_equal(high)),
            Ordering::Less => return Some(high),
            Ordering::Greater => {}
        }
    }
    Some(low)
}

/// The cells of the table that `VLOOKUP` and `HLOOKUP` look in.
enum Table {
    Area(Resolved),
    Array(Array),
}

impl Table {
    fn rows(&self) -> usize {
        match self {
            Self::Area(area) => usize::try_from(area.rows.1 - area.rows.0 + 1).unwrap_or(0),
            Self::Array(array) => array.values.len() / array.columns.max(1),
        }
    }

    fn columns(&self) -> usize {
        match self {
            Self::Area(area) => usize::try_from(area.columns.1 - area.columns.0 + 1).unwrap_or(0),
            Self::Array(array) => array.columns.max(1),
        }
    }

    /// The first column, or the first row, which holds the values that are looked up.
    fn keys(&self, vertical: bool) -> Line {
        match self {
            Self::Area(area) => Line::Cells {
                sheet: area.sheets.0,
                row: area.rows.0,
                column: area.columns.0,
                vertical,
                length: if vertical {
                    self.rows()
                } else {
                    self.columns()
                },
            },
            Self::Array(array) => {
                let columns = self.columns();
                Line::Values(if vertical {
                    array.values.iter().step_by(columns).cloned().collect()
                } else {
                    array.values[..columns].to_vec()
                })
            }
        }
    }

    fn cell(&self, site: &Site<'_>, row: usize, column: usize) -> Value {
        match self {
            Self::Area(area) => site.cell_value(
                area.sheets.0,
                area.rows.0 + u32::try_from(row).unwrap_or(u32::MAX),
                area.columns.0 + u32::try_from(column).unwrap_or(u32::MAX),
            ),
            Self::Array(array) => array.values[row * self.columns() + column].clone(),
        }
    }
}

/// `VLOOKUP` and `HLOOKUP`: the cell of a table in the row (or column) given by the index, where
/// the first column (or row) holds the value looked up.
fn table_lookup(args: &mut Args<'_, '_>, vertical: bool) -> Operand {
    let wanted = args.scalar(0);
    let table = match args.operand(1) {
        Operand::Area(area) => Table::Area(area),
        Operand::Array(array) => Table::Array(array),
        _ => {
            return match wanted {
                Value::Error(_) => parameter_error(),
                _ => error(ErrorKind::Na),
            };
        }
    };
    if table.rows() == 0 || table.columns() == 0 {
        return error(ErrorKind::Na);
    }
    let index = match args.number(2) {
        Ok(n) => n.trunc(),
        Err(kind) => return error(kind),
    };
    let size = if vertical {
        table.columns()
    } else {
        table.rows()
    };
    // The index is checked before the searched value is read.
    if index < 1.0 || whole(index) > size {
        return invalid();
    }
    if let Value::Error(kind) = &wanted {
        // An error written in the call is a parameter error; the one of a cell is the result.
        return if matches!(args.operand(0), Operand::Area(_)) {
            error(kind.clone())
        } else {
            parameter_error()
        };
    }
    let exact = if args.len() > 3 {
        match args.number(3) {
            Ok(n) => same(n, 0.0),
            Err(kind) => return error(kind),
        }
    } else {
        false
    };
    let keys = table.keys(vertical);
    let found = if exact {
        first_equal(args.site, &keys, &wanted)
    } else {
        sorted_match(args.site, &keys, &wanted, true, true)
    };
    let line = whole(index) - 1;
    found.map_or_else(
        || error(ErrorKind::Na),
        |at| {
            let (row, column) = if vertical { (at, line) } else { (line, at) };
            Operand::Scalar(table.cell(args.site, row, column))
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
        Value::Empty | Value::EmptyResult => 0.0,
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
            Value::Empty | Value::EmptyResult | Value::Text(_) => {}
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

/// The numbers of a rectangle of values for `SUMPRODUCT`: a boolean is 0 or 1 and a text or an
/// empty cell is 0.
fn product_item(value: &Value) -> Result<f64, ErrorKind> {
    match value {
        Value::Number(n) => Ok(*n),
        Value::Bool(flag) => Ok(f64::from(u8::from(*flag))),
        Value::Empty | Value::EmptyResult | Value::Text(_) => Ok(0.0),
        Value::Error(kind) => Err(kind.clone()),
    }
}

fn sumproduct(args: &mut Args<'_, '_>) -> Operand {
    let before = std::mem::replace(&mut args.frame.array, true);
    let operands: Vec<Operand> = (0..args.len())
        .map(|at| {
            if args.missing[at] {
                Operand::Scalar(Value::Empty)
            } else {
                args.operand(at)
            }
        })
        .collect();
    args.frame.array = before;
    if operands.iter().any(spans_sheets) {
        return parameter_error();
    }
    let grids: Vec<Grid> = operands
        .iter()
        .map(|operand| {
            grid_of(args.site, operand).unwrap_or_else(|| Grid {
                rows: 1,
                columns: 1,
                values: vec![args.site.scalar(operand.clone())],
            })
        })
        .collect();
    let Some(first) = grids.first() else {
        return error(ErrorKind::Value);
    };
    if grids
        .iter()
        .any(|grid| grid.rows != first.rows || grid.columns != first.columns)
    {
        return error(ErrorKind::Value);
    }
    let mut sum = Sum::default();
    for at in 0..first.values.len() {
        // The error of the last argument decides first, the numbers multiply from the first.
        let mut items = Vec::with_capacity(grids.len());
        for grid in grids.iter().rev() {
            match product_item(&grid.values[at]) {
                Ok(n) => items.push(n),
                Err(kind) => return error(kind),
            }
        }
        sum.push(items.iter().rev().product::<f64>());
    }
    let total = sum.result();
    if total.is_finite() {
        number(total)
    } else {
        error(ErrorKind::Num)
    }
}

#[derive(Clone, Copy, PartialEq)]
enum Comparison {
    Equal,
    NotEqual,
    Less,
    LessEqual,
    Greater,
    GreaterEqual,
}

/// What a criterion of `COUNTIF` and its relatives asks of a cell.
enum Target {
    /// A number, and the text it was written as when it was written as a text.
    Number(f64, Option<String>),
    /// A text, which is a pattern as the settings of the document say, and the matcher of it.
    Text(String, Matcher),
    /// An empty cell or an empty text.
    Blank,
    Error(ErrorKind),
}

struct Criterion {
    comparison: Comparison,
    target: Target,
}

/// Whether two texts are the same whatever their case.
fn same_in_search_fold(left: &str, right: &str) -> bool {
    let fold = |text: &str| {
        let mut folded = Vec::with_capacity(text.len());
        for letter in text.chars() {
            crate::matcher::search_fold(letter, &mut folded);
        }
        folded
    };
    fold(left) == fold(right)
}

impl Criterion {
    fn of(value: &Value, settings: &Settings) -> Result<Self, ErrorKind> {
        let equal = |target| Self {
            comparison: Comparison::Equal,
            target,
        };
        match value {
            Value::Error(kind) => Err(kind.clone()),
            Value::Number(n) => Ok(equal(Target::Number(*n, None))),
            Value::Bool(flag) => Ok(equal(Target::Number(f64::from(u8::from(*flag)), None))),
            Value::Empty | Value::EmptyResult => Ok(equal(Target::Number(0.0, None))),
            Value::Text(text) => Ok(Self::of_text(text, settings)),
        }
    }

    fn of_text(text: &str, settings: &Settings) -> Self {
        let (comparison, rest) = ["<>", "<=", ">=", "=", "<", ">"]
            .iter()
            .find_map(|prefix| text.strip_prefix(prefix).map(|rest| (*prefix, rest)))
            .map_or((Comparison::Equal, text), |(prefix, rest)| {
                let comparison = match prefix {
                    "<>" => Comparison::NotEqual,
                    "<=" => Comparison::LessEqual,
                    ">=" => Comparison::GreaterEqual,
                    "<" => Comparison::Less,
                    ">" => Comparison::Greater,
                    _ => Comparison::Equal,
                };
                (comparison, rest)
            });
        let target = if rest.is_empty() {
            Target::Blank
        } else if let Some(n) = text_number(rest) {
            Target::Number(n, Some(rest.to_owned()))
        } else if rest.starts_with('#')
            && ErrorKind::from_text(rest) != ErrorKind::Other(rest.into())
        {
            Target::Error(ErrorKind::from_text(rest))
        } else {
            Target::Text(rest.to_owned(), Matcher::for_cells(settings, rest))
        };
        Self { comparison, target }
    }

    /// Whether an empty cell is one the criterion picks.
    fn picks_empty(&self) -> bool {
        match (&self.target, self.comparison) {
            (Target::Blank, comparison) => comparison == Comparison::Equal,
            (_, comparison) => comparison == Comparison::NotEqual,
        }
    }

    /// Whether a cell that holds something is one the criterion picks.
    fn picks(&self, cell: &Value) -> bool {
        // The result of a reference to an empty cell is a 0 for the criteria.
        let cell = if *cell == Value::EmptyResult {
            &Value::Number(0.0)
        } else {
            cell
        };
        let equal = self.is_equal(cell);
        match self.comparison {
            Comparison::Equal => equal,
            Comparison::NotEqual => !equal,
            _ => self.ordered(cell),
        }
    }

    fn is_equal(&self, cell: &Value) -> bool {
        match (&self.target, cell) {
            (Target::Blank, Value::Text(text)) => text.is_empty(),
            (Target::Number(n, _), Value::Number(x)) => same(*x, *n),
            (Target::Number(n, _), Value::Bool(flag)) => same(f64::from(u8::from(*flag)), *n),
            (Target::Number(_, Some(written)), Value::Text(text)) => {
                same_in_search_fold(text, written)
            }
            (Target::Text(_, matcher), Value::Text(text)) => matcher.is_match(text),
            // A pattern reads a number, a boolean and an error as the text the cell shows.
            (Target::Text(_, matcher), Value::Number(x)) => {
                matcher.is_match(&text_of(&Value::Number(*x)))
            }
            (Target::Text(_, matcher), Value::Bool(flag)) => {
                matcher.is_match(crate::locale_scope::with(|locale| {
                    locale.boolean_word(*flag)
                }))
            }
            (Target::Text(_, matcher), Value::Error(kind)) => matcher.is_match(kind.as_text()),
            (Target::Error(kind), Value::Error(found)) => kind == found,
            _ => false,
        }
    }

    fn ordered(&self, cell: &Value) -> bool {
        use Ordering;
        let ordering = match (&self.target, cell) {
            (Target::Number(n, _), Value::Number(x)) => x.partial_cmp(n),
            (Target::Number(n, _), Value::Bool(flag)) => f64::from(u8::from(*flag)).partial_cmp(n),
            (Target::Text(pattern, _), Value::Text(text)) => {
                Some(crate::collation::compare(text, pattern, false))
            }
            _ => None,
        };
        match (self.comparison, ordering) {
            (Comparison::Less, Some(o)) => o == Ordering::Less,
            (Comparison::LessEqual, Some(o)) => o != Ordering::Greater,
            (Comparison::Greater, Some(o)) => o == Ordering::Greater,
            (Comparison::GreaterEqual, Some(o)) => o != Ordering::Less,
            _ => false,
        }
    }
}

/// The cells of a range argument that hold something, with their place in it, and its size.
struct Source {
    area: Option<Resolved>,
    rows: usize,
    columns: usize,
    cells: Vec<(usize, usize, Value)>,
}

/// The cells of an area that hold something, with their place in it.
fn area_source(site: &Site<'_>, area: Resolved) -> Source {
    let rows = usize::try_from(area.rows.1 - area.rows.0 + 1).unwrap_or(usize::MAX);
    let columns = usize::try_from(area.columns.1 - area.columns.0 + 1).unwrap_or(usize::MAX);
    let mut cells = Vec::new();
    for sheet in area.sheets.0..=area.sheets.1 {
        if let Some(view) = site.workbook.sheets().nth(sheet) {
            let first = sheetrs_core::CellPos {
                row: area.rows.0,
                col: area.columns.0,
            };
            let last = sheetrs_core::CellPos {
                row: area.rows.1,
                col: area.columns.1,
            };
            for (pos, cell) in view.cells_in(first, last) {
                let value = site
                    .read_as_shown(sheet, pos, &cell)
                    .unwrap_or_else(|| crate::eval::owned(cell.value));
                cells.push((
                    usize::try_from(pos.row - area.rows.0).unwrap_or(usize::MAX),
                    usize::try_from(pos.col - area.columns.0).unwrap_or(usize::MAX),
                    value,
                ));
            }
        }
    }
    Source {
        area: Some(area),
        rows,
        columns,
        cells,
    }
}

/// The range of values that some cells of are read, which is not looked at cell by cell: only the
/// cells that are picked are read, so that a formula that depends on the others does not wait
/// for them.
fn value_source(args: &mut Args<'_, '_>, at: usize) -> Result<Source, Operand> {
    if args.missing[at] {
        return Err(parameter_error());
    }
    match args.operand(at) {
        Operand::Area(area) => Ok(Source {
            area: Some(area),
            rows: usize::try_from(area.rows.1 - area.rows.0 + 1).unwrap_or(usize::MAX),
            columns: usize::try_from(area.columns.1 - area.columns.0 + 1).unwrap_or(usize::MAX),
            cells: Vec::new(),
        }),
        Operand::Array(array) => Ok(array_source(array)),
        Operand::Scalar(Value::Error(kind)) => Err(error(kind)),
        Operand::Scalar(_) | Operand::Areas(_) => Err(parameter_error()),
    }
}

/// The values that the functions of several criteria take, which may be one value, a range of one
/// cell.
fn values_of_criteria(args: &mut Args<'_, '_>) -> Result<Source, Operand> {
    if !args.missing[0]
        && let Operand::Scalar(value) = args.operand(0)
        && !matches!(value, Value::Error(_))
    {
        return Ok(Source {
            area: None,
            rows: 1,
            columns: 1,
            cells: vec![(0, 0, value)],
        });
    }
    value_source(args, 0)
}

fn source_of(args: &mut Args<'_, '_>, at: usize) -> Result<Source, Operand> {
    if args.missing[at] {
        return Err(parameter_error());
    }
    match args.operand(at) {
        Operand::Area(area) => Ok(area_source(args.site, area)),
        Operand::Array(array) => {
            let columns = array.columns.max(1);
            let rows = array.values.len() / columns;
            let cells = array
                .values
                .into_iter()
                .enumerate()
                .filter(|(_, value)| !matches!(value, Value::Empty))
                .map(|(at, value)| (at / columns, at % columns, value))
                .collect();
            Ok(Source {
                area: None,
                rows,
                columns,
                cells,
            })
        }
        Operand::Scalar(Value::Error(kind)) => Err(error(kind)),
        Operand::Scalar(_) | Operand::Areas(_) => Err(parameter_error()),
    }
}

/// The items of an array that hold something, with their place in it.
fn array_source(array: Array) -> Source {
    let columns = array.columns.max(1);
    let rows = array.values.len() / columns;
    let cells = array
        .values
        .into_iter()
        .enumerate()
        .filter(|(_, value)| !matches!(value, Value::Empty))
        .map(|(at, value)| (at / columns, at % columns, value))
        .collect();
    Source {
        area: None,
        rows,
        columns,
        cells,
    }
}

impl Source {
    /// How many cells a criterion picks.
    fn picked_count(&self, criterion: &Criterion) -> usize {
        let held = self
            .cells
            .iter()
            .filter(|(_, _, value)| !matches!(value, Value::Empty))
            .count();
        let mut count = self
            .cells
            .iter()
            .filter(|(_, _, value)| criterion.picks(value))
            .count();
        if criterion.picks_empty() {
            count += (self.rows * self.columns).saturating_sub(held);
        }
        count
    }

    /// The places of the cells a criterion picks.
    fn picked(&self, criterion: &Criterion) -> Vec<(usize, usize)> {
        let mut found: Vec<(usize, usize)> = self
            .cells
            .iter()
            .filter(|(_, _, value)| criterion.picks(value))
            .map(|(row, column, _)| (*row, *column))
            .collect();
        if criterion.picks_empty() {
            let held: std::collections::HashSet<(usize, usize)> = self
                .cells
                .iter()
                .filter(|(_, _, value)| !matches!(value, Value::Empty))
                .map(|(row, column, _)| (*row, *column))
                .collect();
            for row in 0..self.rows {
                for column in 0..self.columns {
                    if !held.contains(&(row, column)) {
                        found.push((row, column));
                    }
                }
            }
        }
        found
    }

    /// The value at a place of a range of the size of this source that starts at its first cell.
    fn value_at(&self, site: &Site<'_>, row: usize, column: usize) -> Value {
        match self.area {
            Some(area) => site.cell_value(
                area.sheets.0,
                area.rows.0 + u32::try_from(row).unwrap_or(u32::MAX),
                area.columns.0 + u32::try_from(column).unwrap_or(u32::MAX),
            ),
            None => self
                .cells
                .iter()
                .find(|(r, c, _)| *r == row && *c == column)
                .map_or(Value::Empty, |(_, _, value)| value.clone()),
        }
    }
}

fn countif(args: &mut Args<'_, '_>) -> Operand {
    if let Some(result) = with_criteria_items(args, &[1], countif) {
        return result;
    }
    let sources = match args.operand(0) {
        Operand::Areas(areas) => areas
            .into_iter()
            .map(|area| area_source(args.site, area))
            .collect(),
        Operand::Area(area) => vec![area_source(args.site, area)],
        Operand::Array(array) => vec![array_source(array)],
        Operand::Scalar(Value::Error(kind)) => return error(kind),
        Operand::Scalar(_) => return parameter_error(),
    };
    match Criterion::of(&args.scalar(1), args.site.workbook.config()) {
        Ok(criterion) => count_result(
            sources
                .iter()
                .map(|source| source.picked_count(&criterion))
                .sum(),
        ),
        Err(kind) => error(kind),
    }
}

/// Calculates a call once for each item of the arguments at `positions` that are rectangles, in
/// an array, with those arguments standing for the item; `None` when none is a rectangle.
fn with_criteria_items(args: &mut Args<'_, '_>, positions: &[usize], run: Run) -> Option<Operand> {
    if !args.frame.array {
        return None;
    }
    let present: Vec<usize> = positions
        .iter()
        .copied()
        .filter(|at| *at < args.len() && !args.missing[*at])
        .collect();
    let operands: Vec<(usize, Operand)> = present
        .into_iter()
        .map(|at| (at, args.operand(at)))
        .collect();
    let grids: Vec<(usize, Option<Grid>)> = operands
        .iter()
        .map(|(at, operand)| (*at, grid_of(args.site, operand)))
        .collect();
    if grids.iter().all(|(_, grid)| grid.is_none()) {
        return None;
    }
    let (mut rows, mut columns) = (1, 1);
    for (_, grid) in &grids {
        let Some(grid) = grid else { continue };
        match (stretch(rows, grid.rows), stretch(columns, grid.columns)) {
            (Some(r), Some(c)) => (rows, columns) = (r, c),
            _ => return Some(error(ErrorKind::Value)),
        }
    }
    let mut values = Vec::with_capacity(rows * columns);
    for row in 0..rows {
        for column in 0..columns {
            let mut fixed: Vec<Option<Value>> = vec![None; args.len()];
            for ((at, operand), (_, grid)) in operands.iter().zip(&grids) {
                fixed[*at] = Some(match grid {
                    Some(grid) => grid.item(row, column).clone(),
                    None => args.site.scalar(operand.clone()),
                });
            }
            let mut inner = Args {
                site: args.site,
                nodes: args.nodes,
                missing: args.missing,
                fixed: &fixed,
                frame: &mut Frame::default(),
            };
            let operand = run(&mut inner);
            values.push(args.site.scalar(operand));
        }
    }
    Some(Operand::Array(Array { columns, values }))
}

/// The cells the pairs of ranges and criteria from `first` pick together, as places in the
/// ranges, which must have the size of `size`; the error of a call that cannot be calculated.
fn picked_by_pairs(
    args: &mut Args<'_, '_>,
    first: usize,
    mut size: Option<(usize, usize)>,
) -> Result<Vec<(usize, usize)>, Operand> {
    let mut common: Option<std::collections::HashSet<(usize, usize)>> = None;
    let mut at = first;
    while at + 1 < args.len() {
        let source = source_of(args, at)?;
        if *size.get_or_insert((source.rows, source.columns)) != (source.rows, source.columns) {
            return Err(invalid());
        }
        let criterion = match Criterion::of(&args.scalar(at + 1), args.site.workbook.config()) {
            Ok(criterion) => criterion,
            Err(kind) => return Err(error(kind)),
        };
        let picked: std::collections::HashSet<(usize, usize)> =
            source.picked(&criterion).into_iter().collect();
        common = Some(match common {
            Some(held) => held.intersection(&picked).copied().collect(),
            None => picked,
        });
        at += 2;
    }
    let mut places: Vec<(usize, usize)> = common.unwrap_or_default().into_iter().collect();
    places.sort_unstable();
    Ok(places)
}

/// The numbers at some places of a range: a boolean is 0 or 1, a text 0, and an error stops.
fn numbers_at(
    source: &Source,
    site: &Site<'_>,
    places: &[(usize, usize)],
    skip_non_numbers: bool,
) -> Result<Vec<f64>, ErrorKind> {
    let mut found = Vec::new();
    for (row, column) in places {
        match source.value_at(site, *row, *column) {
            Value::Number(n) => found.push(n),
            Value::Bool(flag) => found.push(f64::from(u8::from(flag))),
            Value::Error(kind) => return Err(kind),
            Value::Empty | Value::EmptyResult | Value::Text(_) if skip_non_numbers => {}
            Value::Empty | Value::EmptyResult | Value::Text(_) => found.push(0.0),
        }
    }
    Ok(found)
}

fn sumif(args: &mut Args<'_, '_>) -> Operand {
    if let Some(result) = with_criteria_items(args, &[1], sumif) {
        return result;
    }
    let range = match source_of(args, 0) {
        Ok(source) => source,
        Err(failure) => return failure,
    };
    let criterion = match Criterion::of(&args.scalar(1), args.site.workbook.config()) {
        Ok(criterion) => criterion,
        Err(kind) => return error(kind),
    };
    let own_sum_range;
    let sum_range = if args.len() > 2 {
        match value_source(args, 2) {
            Ok(source) => {
                own_sum_range = source;
                &own_sum_range
            }
            Err(failure) => return failure,
        }
    } else {
        &range
    };
    let mut places = range.picked(&criterion);
    places.sort_unstable();
    match numbers_at(sum_range, args.site, &places, false) {
        Ok(values) => finite(Sum::of(&values)),
        Err(kind) => error(kind),
    }
}

fn averageif(args: &mut Args<'_, '_>) -> Operand {
    if let Some(result) = with_criteria_items(args, &[1], averageif) {
        return result;
    }
    let range = match source_of(args, 0) {
        Ok(source) => source,
        Err(failure) => return failure,
    };
    let criterion = match Criterion::of(&args.scalar(1), args.site.workbook.config()) {
        Ok(criterion) => criterion,
        Err(kind) => return error(kind),
    };
    let own_range;
    let values = if args.len() > 2 {
        match value_source(args, 2) {
            Ok(source) => {
                own_range = source;
                &own_range
            }
            Err(failure) => return failure,
        }
    } else {
        &range
    };
    let mut places = range.picked(&criterion);
    places.sort_unstable();
    match numbers_at(values, args.site, &places, true) {
        Ok(found) if found.is_empty() => error(ErrorKind::DivZero),
        Ok(found) => finite(Sum::of(&found) / count_as_float(found.len())),
        Err(kind) => error(kind),
    }
}

#[derive(Clone, Copy)]
enum Conditional {
    Sum,
    Count,
    Average,
    Largest,
    Smallest,
}

fn conditional(args: &mut Args<'_, '_>, kind: Conditional) -> Operand {
    let counting = matches!(kind, Conditional::Count);
    let first_pair = usize::from(!counting);
    let criteria: Vec<usize> = (first_pair + 1..args.len()).step_by(2).collect();
    let run: Run = match kind {
        Conditional::Sum => |a| conditional(a, Conditional::Sum),
        Conditional::Count => |a| conditional(a, Conditional::Count),
        Conditional::Average => |a| conditional(a, Conditional::Average),
        Conditional::Largest => |a| conditional(a, Conditional::Largest),
        Conditional::Smallest => |a| conditional(a, Conditional::Smallest),
    };
    if let Some(result) = with_criteria_items(args, &criteria, run) {
        return result;
    }
    if !(args.len() - first_pair).is_multiple_of(2) {
        return error(ErrorKind::Other(MISSING_ARGUMENT.into()));
    }
    let values = if counting {
        None
    } else {
        match values_of_criteria(args) {
            Ok(source) => Some(source),
            Err(failure) => return failure,
        }
    };
    let size = values.as_ref().map(|source| (source.rows, source.columns));
    let places = match picked_by_pairs(args, first_pair, size) {
        Ok(places) => places,
        Err(failure) => return failure,
    };
    let Some(values) = values else {
        return count_result(places.len());
    };
    match numbers_at(
        &values,
        args.site,
        &places,
        !matches!(kind, Conditional::Sum),
    ) {
        Err(kind) => error(kind),
        Ok(found) => match kind {
            Conditional::Average if found.is_empty() => error(ErrorKind::DivZero),
            Conditional::Average => finite(Sum::of(&found) / count_as_float(found.len())),
            Conditional::Largest => number(found.iter().copied().reduce(f64::max).unwrap_or(0.0)),
            Conditional::Smallest => number(found.iter().copied().reduce(f64::min).unwrap_or(0.0)),
            _ => finite(Sum::of(&found)),
        },
    }
}

/// The most cells that `SEQUENCE`, `MUNIT`, `RANDARRAY` and `EXPAND` build; more is `Err:502`. It is a choice of
/// memory and not an observation of the oracle, which stops only where the memory it can take ends: an array
/// takes about 32 bytes a cell at its peak here, so the peak of this cap is about 1.2 GiB (the measurements of
/// both are in `docs/specs/formulas/values.md`). It is not the limit of `sheetrs_core` for a table of cells.
pub(crate) const MAX_FORMULA_ARRAY_CELLS: usize = if cfg!(target_family = "wasm") {
    WASM_ARRAY_CELLS
} else {
    40_000_000
};

/// The cap on WebAssembly, whose memory is of 2 GiB or less: 40 million cells peak at about 1.15 GiB there
/// (measured under `wasmtime`, where a limit of 1 GiB traps and one of 1.25 GiB passes), so the cap is 16
/// million cells.
const WASM_ARRAY_CELLS: usize = 16_000_000;

/// A sum that carries the error of each addition to the next, as the oracle adds numbers. The last
/// number added is the one that cancels the others: the result is zero when it is the opposite of
/// what the others add up to (see [`approx_equal`]).
#[derive(Clone, Copy, Default)]
struct Sum {
    total: f64,
    carried: f64,
    last: Option<f64>,
}

impl Sum {
    fn push(&mut self, value: f64) {
        if let Some(previous) = self.last.replace(value) {
            self.add(previous);
        }
    }

    fn add(&mut self, value: f64) {
        let next = self.total + value;
        self.carried += if self.total.abs() >= value.abs() {
            (self.total - next) + value
        } else {
            (value - next) + self.total
        };
        self.total = next;
    }

    fn result(mut self) -> f64 {
        let Some(last) = self.last else {
            return self.total + self.carried;
        };
        let others = self.total + self.carried;
        if (others < 0.0) != (last < 0.0) && approx_equal(others.abs(), last.abs()) {
            return 0.0;
        }
        self.add(last);
        self.total + self.carried
    }

    fn of(values: &[f64]) -> f64 {
        let mut sum = Self::default();
        for value in values {
            sum.push(*value);
        }
        sum.result()
    }
}

fn ifs(args: &mut Args<'_, '_>) -> Operand {
    if args.len() == 0 {
        return error(ErrorKind::Na);
    }
    if args.len() == 1 {
        return error(ErrorKind::Other(MISSING_ARGUMENT.into()));
    }
    for at in (0..args.len() - 1).step_by(2) {
        match args.number(at) {
            Err(kind) => return error(kind),
            Ok(n) if !same(n, 0.0) => {
                if args.missing[at + 1] {
                    return error(ErrorKind::Other(MISSING_FIRST_ARGUMENT.into()));
                }
                return args.take(at + 1);
            }
            Ok(_) => {}
        }
    }
    error(ErrorKind::Na)
}

/// `SQRT`: the square root of a number that is not negative.
fn sqrt(args: &mut Args<'_, '_>) -> Operand {
    match args.number(0) {
        Err(kind) => error(kind),
        Ok(value) if value < 0.0 => invalid(),
        Ok(value) => number(value.sqrt()),
    }
}

/// `LN`: the natural logarithm of a number over zero.
fn ln(args: &mut Args<'_, '_>) -> Operand {
    match args.number(0) {
        Err(kind) => error(kind),
        Ok(value) if value <= 0.0 => invalid(),
        Ok(value) => number(fmath::ln(value)),
    }
}

fn power_function(args: &mut Args<'_, '_>) -> Operand {
    let (base, exponent) = (args.number(0), args.number(1));
    match (base, exponent) {
        (Err(kind), _) | (_, Err(kind)) => error(kind),
        (Ok(base), Ok(exponent)) => crate::eval::power(base, exponent).map_or_else(error, number),
    }
}

#[derive(Clone, Copy)]
enum DatePart {
    Year,
    Month,
}

/// The days that a serial date is from 1970-01-01, and from the first day the oracle counts;
/// `None` for a serial that is out of the range of a date.
fn days_of(args: &Args<'_, '_>, serial: f64) -> Option<(i64, i64)> {
    let days = crate::numbers::whole(serial.floor())?;
    let limit = i64::from(i32::MAX);
    if !(-limit - 1..=limit).contains(&days) {
        return None;
    }
    let zero = crate::dates::zero_of(args.site.workbook.date_system());
    let since_first_day =
        days.checked_add(zero.checked_sub(crate::dates::days_from_civil(0, 12, 31))?)?;
    Some((days.checked_add(zero)?, since_first_day))
}

/// The year, month and day that the office reads of the date of `serial`. The years before the
/// year 1 are numbered from -1. A year outside the range of 16 bits gives the last day of the
/// largest year or the first day of the smallest; a serial whose days overflow 32 bits wraps to
/// the smallest. `None` when the serial is outside the range of 32 bits.
fn office_date(args: &Args<'_, '_>, serial: f64) -> Option<(i64, i64, i64)> {
    let (days, since_first_day) = days_of(args, serial)?;
    let (year, month, day) = crate::dates::civil_from_days(days);
    let year = if year <= 0 { year - 1 } else { year };
    Some(
        if since_first_day > i64::from(i32::MAX) || year < i64::from(i16::MIN) {
            (i64::from(i16::MIN), 1, 1)
        } else if year > i64::from(i16::MAX) {
            (i64::from(i16::MAX), 12, 31)
        } else {
            (year, month, day)
        },
    )
}

fn date_part(args: &mut Args<'_, '_>, part: DatePart) -> Operand {
    let serial = match args.number(0) {
        Ok(serial) => serial,
        Err(kind) => return error(kind),
    };
    let Some((year, month, _)) = office_date(args, serial) else {
        return invalid();
    };
    let shown = match part {
        DatePart::Month => month,
        DatePart::Year => year,
    };
    number(crate::numbers::float(shown))
}

/// A whole number from an argument, cut towards zero, within the range of 16 bits.
fn small_whole(value: f64) -> Result<i64, Operand> {
    crate::numbers::whole(value)
        .filter(|whole| (i64::from(i16::MIN)..=i64::from(i16::MAX)).contains(whole))
        .ok_or_else(invalid)
}

fn date_function(args: &mut Args<'_, '_>) -> Operand {
    let (year, month, day) = match (args.number(0), args.number(1), args.number(2)) {
        (Ok(year), Ok(month), Ok(day)) => (year, month, day),
        (Err(kind), _, _) | (_, Err(kind), _) | (_, _, Err(kind)) => return error(kind),
    };
    let year = match crate::numbers::whole(year) {
        Some(year) if (0..=i64::from(i16::MAX)).contains(&year) => year,
        _ => return invalid(),
    };
    let (month, day) = match (small_whole(month), small_whole(day)) {
        (Ok(month), Ok(day)) => (month, day),
        (Err(failure), _) | (_, Err(failure)) => return failure,
    };
    // A year of two digits is of the 2000s under 50 and of the 1900s from it.
    let year = match year {
        0..=49 => year + 2000,
        50..=99 => year + 1900,
        _ => year,
    };
    let months = year * 12 + month - 1;
    let (year, month) = (months.div_euclid(12), months.rem_euclid(12) + 1);
    let days = crate::dates::days_from_civil(year, month, 1) + day - 1;
    let (year, month, day) = crate::dates::civil_from_days(days);
    // The first date is the day the Gregorian calendar began and the last is in the year 32767.
    if (year, month, day) < (1582, 10, 15) || year > i64::from(i16::MAX) {
        return error(ErrorKind::Value);
    }
    let zero = crate::dates::zero_of(args.site.workbook.date_system());
    days.checked_sub(zero)
        .map_or_else(invalid, |serial| number(crate::numbers::float(serial)))
}

fn days360(args: &mut Args<'_, '_>) -> Operand {
    let (start, end) = match (args.number(0), args.number(1)) {
        (Ok(start), Ok(end)) => (start, end),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let european = if args.len() > 2 {
        match args.number(2) {
            Ok(method) => !same(method, 0.0),
            Err(kind) => return error(kind),
        }
    } else {
        false
    };
    let (Some((start_year, start_month, mut start_day)), Some((end_year, end_month, mut end_day))) =
        (office_date(args, start), office_date(args, end))
    else {
        return invalid();
    };
    if european {
        start_day = start_day.min(30);
        end_day = end_day.min(30);
    } else {
        if start_day == 31
            || (start_month == 2
                && crate::dates::is_last_day_of_february(
                    start_year + i64::from(start_year < 0),
                    start_day,
                ))
        {
            start_day = 30;
        }
        if end_day == 31 && start_day >= 30 {
            end_day = 30;
        }
    }
    let days =
        (end_year - start_year) * 360 + (end_month - start_month) * 30 + (end_day - start_day);
    number(crate::numbers::float(days))
}

/// `OFFSET`: the reference that is `rows` and `columns` away from a reference, of its size or of
/// the height and width given.
fn offset(args: &mut Args<'_, '_>) -> Operand {
    let Some(area) = resolve_area(args, 0) else {
        return parameter_error();
    };
    let (rows, columns) = match (small_shift(args, 1), small_shift(args, 2)) {
        (Ok(rows), Ok(columns)) => (rows, columns),
        (Err(failure), _) | (_, Err(failure)) => return failure,
    };
    let size = |args: &mut Args<'_, '_>, at: usize, current: u32| -> Result<i64, Operand> {
        if at >= args.len() || args.missing[at] {
            return Ok(i64::from(current));
        }
        let value = args.number(at).map_err(error)?.trunc();
        let parsed = format!("{value:.0}").parse::<i64>().unwrap_or(i64::MIN);
        if parsed < 1 {
            Err(invalid())
        } else {
            Ok(parsed)
        }
    };
    let current_height = area.rows.1 - area.rows.0 + 1;
    let current_width = area.columns.1 - area.columns.0 + 1;
    let (height, width) = match (size(args, 3, current_height), size(args, 4, current_width)) {
        (Ok(height), Ok(width)) => (height, width),
        (Err(failure), _) | (_, Err(failure)) => return failure,
    };
    let (Some(first_row), Some(first_column)) = (
        i64::from(area.rows.0).checked_add(rows),
        i64::from(area.columns.0).checked_add(columns),
    ) else {
        return invalid();
    };
    let inside = first_row >= 0
        && first_column >= 0
        && first_row + height <= i64::from(sheetrs_core::MAX_ROWS)
        && first_column + width <= i64::from(sheetrs_core::MAX_COLS);
    if !inside {
        return invalid();
    }
    let place = |value: i64| u32::try_from(value).unwrap_or(0);
    Operand::Area(Resolved {
        sheets: area.sheets,
        rows: (place(first_row), place(first_row + height - 1)),
        columns: (place(first_column), place(first_column + width - 1)),
    })
}

/// A number of rows or columns to move by, cut towards zero; a missing one is 0.
fn small_shift(args: &mut Args<'_, '_>, at: usize) -> Result<i64, Operand> {
    let value = args.number(at).map_err(error)?;
    crate::numbers::whole(value).ok_or_else(invalid)
}

/// `TEXT`: a value written with a number format.
fn text_function(args: &mut Args<'_, '_>) -> Operand {
    let value = args.scalar(0);
    let format = match text(args, 1) {
        Ok(format) => format,
        Err(kind) => return error(kind),
    };
    // A text that reads as a number (with the separators of the locale) is written as that number.
    let value = match value {
        Value::Text(source)
            if !source.is_empty() && number_of(&Value::Text(source.clone())).is_ok() =>
        {
            Value::Number(number_of(&Value::Text(source)).unwrap_or_default())
        }
        other => other,
    };
    match value {
        Value::Error(kind) => error(kind),
        Value::Text(source) => string(crate::format::text_with(&format, &source)),
        other => match number_of(&other) {
            Ok(_) if crate::format::format_refused(&format) => {
                error(ErrorKind::Other("Err:502".into()))
            }
            Ok(n) => match crate::format::fraction_text(&format, n) {
                Some(Ok(text)) => string(text),
                Some(Err(())) => error(ErrorKind::Other("Err:502".into())),
                None => string(crate::format::number_with(&format, n)),
            },
            Err(kind) => error(kind),
        },
    }
}

/// `DOLLAR`: a number rounded to some decimals and written as an amount of dollars.
fn dollar(args: &mut Args<'_, '_>) -> Operand {
    let value = match args.number(0) {
        Ok(value) => value,
        Err(kind) => return error(kind),
    };
    let decimals = if args.len() > 1 {
        match args.number(1) {
            Ok(decimals) => decimals.floor(),
            Err(kind) => return error(kind),
        }
    } else {
        2.0
    };
    if decimals > 15.0 {
        return invalid();
    }
    let rounded = round_to(value, decimals, Rounding::Nearest);
    let places = crate::numbers::whole(decimals.max(0.0)).unwrap_or(0);
    let pattern = if places > 0 {
        format!("#,##0.{}", "0".repeat(usize::try_from(places).unwrap_or(0)))
    } else {
        "#,##0".to_owned()
    };
    let negative = rounded < 0.0;
    let amount = crate::format::number_with_english(&pattern, rounded.abs());
    string(crate::locale_scope::with(|locale| {
        locale.money(&amount, negative)
    }))
}
