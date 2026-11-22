//! The functions of the catalog that sum up a list in a way of their own.

use crate::fmath;
use sheetrs_core::{CellPos, ErrorKind, Value};

use super::{Args, MANY, Operand, Rounding, Run, error, lookup, number, round_to};
use crate::eval::{Array, Frame, Node, Site, constant, ordered_values, owned};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "SUBTOTAL" => (2, MANY, subtotal),
        "AGGREGATE" => (3, MANY, aggregate),
        "SERIESSUM" => (4, 4, series_sum),
        "RAWSUBTRACT" => (2, MANY, raw_subtract),
        "ROUNDSIG" => (2, 2, round_significant),
        _ => return None,
    })
}

/// What an array written with an error in it gives.
const ARRAY_WITH_ERROR: &str = "Err:539";

fn invalid() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

/// The function that a code of `SUBTOTAL` stands for.
fn subtotal_function(code: f64) -> Option<&'static str> {
    let code = code.trunc();
    let code = if (101.0..=111.0).contains(&code) {
        code - 100.0
    } else {
        code
    };
    Some(match code {
        1.0 => "AVERAGE",
        2.0 => "COUNT",
        3.0 => "COUNTA",
        4.0 => "MAX",
        5.0 => "MIN",
        6.0 => "PRODUCT",
        7.0 => "STDEV",
        8.0 => "STDEVP",
        9.0 => "SUM",
        10.0 => "VAR",
        11.0 => "VARP",
        _ => return None,
    })
}

/// The cells of a reference that a call leaves out of what it adds up.
#[derive(Clone, Copy)]
struct Leave {
    /// The cells in the rows that are hidden by hand.
    hidden_rows: bool,
    /// The cells in the rows that a filter hides.
    filtered_rows: bool,
    /// The cells whose formula calls `SUBTOTAL` or `AGGREGATE`.
    subtotals: bool,
}

impl Leave {
    /// Whether the call leaves out rows of any kind.
    fn rows(self) -> bool {
        self.hidden_rows || self.filtered_rows
    }
}

/// Whether `row` is in one of the `runs` of rows, which are in order.
fn in_runs(runs: &[(u32, u32)], row: u32) -> bool {
    let at = runs.partition_point(|(_, last)| *last < row);
    runs.get(at).is_some_and(|(first, _)| *first <= row)
}

/// The operand with the cells that `leave` names taken out: a reference becomes the array of the
/// values of its cells that remain, by rows when `by_rows` and as the cells are stored otherwise.
fn leaving_out(site: &Site<'_>, operand: Operand, leave: Leave, by_rows: bool) -> Operand {
    let areas = match operand {
        Operand::Area(area) if leave.rows() || leave.subtotals => vec![area],
        Operand::Areas(areas) if leave.rows() || leave.subtotals => areas,
        other => return other,
    };
    let mut values = Vec::new();
    for area in areas {
        for sheet in area.sheets.0..=area.sheets.1 {
            let Some(view) = site.workbook.sheets().nth(sheet) else {
                continue;
            };
            let hidden = if leave.rows() {
                site.hidden_row_runs(sheet, area.rows, leave.hidden_rows, leave.filtered_rows)
            } else {
                Vec::new()
            };
            let first = CellPos {
                row: area.rows.0,
                col: area.columns.0,
            };
            let last = CellPos {
                row: area.rows.1,
                col: area.columns.1,
            };
            let mut kept: Vec<(u32, u32, Value)> = view
                .cells_in(first, last)
                .filter(|(pos, cell)| {
                    let subtotal = leave.subtotals
                        && cell.formula.is_some()
                        && site.holds_subtotal(sheet, pos.row, pos.col);
                    !(in_runs(&hidden, pos.row) || subtotal)
                })
                .map(|(pos, cell)| {
                    let value = site
                        .resolved(sheet, pos, &cell)
                        .unwrap_or_else(|| owned(cell.value));
                    (pos.row, pos.col, value)
                })
                .collect();
            if by_rows {
                kept.sort_by_key(|(row, column, _)| (*row, *column));
            }
            values.extend(kept.into_iter().map(|(_, _, value)| value));
        }
    }
    Operand::Array(Array {
        columns: values.len().max(1),
        values,
    })
}

fn subtotal(args: &mut Args<'_, '_>) -> Operand {
    let code = match args.number(0) {
        Ok(code) => code,
        Err(kind) => return error(kind),
    };
    let Some(spec) = subtotal_function(code).and_then(lookup) else {
        return error(invalid());
    };
    let leave = Leave {
        hidden_rows: (101.0..112.0).contains(&code.trunc()),
        filtered_rows: true,
        subtotals: true,
    };
    let mut nodes: Vec<Node> = Vec::new();
    for at in 1..args.len() {
        let operand = if args.missing[at] {
            Operand::Scalar(Value::Number(0.0))
        } else {
            args.operand(at)
        };
        nodes.push(constant(leaving_out(args.site, operand, leave, false)));
    }
    let missing = vec![false; nodes.len()];
    let mut inner = Args {
        site: args.site,
        nodes: &nodes,
        missing: &missing,
        fixed: &[],
        frame: &mut Frame::default(),
    };
    super::call(&spec, &mut inner)
}

fn series_sum(args: &mut Args<'_, '_>) -> Operand {
    let numbers = (args.number(0), args.number(1), args.number(2));
    let (x, first, step) = match numbers {
        (Ok(x), Ok(first), Ok(step)) => (x, first, step),
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
    };
    if x == 0.0 && first == 0.0 {
        return error(ErrorKind::Value);
    }
    let coefficients = match args.operand(3) {
        Operand::Scalar(Value::Error(kind)) => return error(kind),
        Operand::Scalar(value) => vec![value],
        Operand::Area(area) => ordered_values(args.site, area, true),
        Operand::Areas(areas) => areas
            .into_iter()
            .flat_map(|area| ordered_values(args.site, area, true))
            .collect(),
        Operand::Array(array) => array.values,
    };
    let mut total = 0.0;
    for (index, value) in coefficients.iter().enumerate() {
        let coefficient = match value {
            Value::Number(n) => *n,
            Value::Bool(flag) => f64::from(u8::from(*flag)),
            Value::Error(kind) => return error(kind.clone()),
            Value::Empty | Value::EmptyResult | Value::Text(_) => 0.0,
        };
        let exponent = first + step * super::stats::count_float(index);
        total += coefficient * fmath::powf(x, exponent);
    }
    super::finite(total)
}

fn raw_subtract(args: &mut Args<'_, '_>) -> Operand {
    let mut numbers = Vec::with_capacity(args.len());
    for at in 0..args.len() {
        match args.number(at) {
            Ok(n) => numbers.push(n),
            Err(kind) => return error(kind),
        }
    }
    let (first, rest) = numbers
        .split_first()
        .map_or((0.0, &[][..]), |(f, r)| (*f, r));
    number(rest.iter().fold(first, |left, right| left - right))
}

fn round_significant(args: &mut Args<'_, '_>) -> Operand {
    let (value, digits) = match (args.number(0), args.number(1)) {
        (Ok(value), Ok(digits)) => (value, digits.trunc()),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    if digits < 1.0 {
        return error(invalid());
    }
    if value == 0.0 {
        return number(0.0);
    }
    let places = digits - 1.0 - fmath::log10(value.abs()).floor();
    number(round_to(value, places, Rounding::Nearest))
}

/// The function that a code of `AGGREGATE` stands for, and whether it takes a position `k` as its
/// second argument.
fn aggregate_function(code: f64) -> Option<(&'static str, bool)> {
    Some(match code.trunc() {
        1.0 => ("AVERAGE", false),
        2.0 => ("COUNT", false),
        3.0 => ("COUNTA", false),
        4.0 => ("MAX", false),
        5.0 => ("MIN", false),
        6.0 => ("PRODUCT", false),
        7.0 => ("STDEV.S", false),
        8.0 => ("STDEV.P", false),
        9.0 => ("SUM", false),
        10.0 => ("VAR.S", false),
        11.0 => ("VAR.P", false),
        12.0 => ("MEDIAN", false),
        13.0 => ("MODE.SNGL", false),
        14.0 => ("LARGE", true),
        15.0 => ("SMALL", true),
        16.0 => ("PERCENTILE.INC", true),
        17.0 => ("QUARTILE.INC", true),
        18.0 => ("PERCENTILE.EXC", true),
        19.0 => ("QUARTILE.EXC", true),
        _ => return None,
    })
}

/// The operand with the errors of its cells left out.
fn without_errors(site: &crate::eval::Site<'_>, operand: Operand) -> Option<Operand> {
    let kept = |values: Vec<Value>| {
        Operand::Array(Array {
            columns: values.len().max(1),
            values: values
                .into_iter()
                .filter(|value| !matches!(value, Value::Error(_)))
                .collect(),
        })
    };
    match operand {
        Operand::Scalar(Value::Error(_)) => None,
        Operand::Scalar(_) => Some(operand),
        Operand::Area(area) => Some(kept(ordered_values(site, area, true))),
        Operand::Areas(areas) => Some(kept(
            areas
                .into_iter()
                .flat_map(|area| ordered_values(site, area, true))
                .collect(),
        )),
        Operand::Array(array) => Some(kept(array.values)),
    }
}

fn aggregate(args: &mut Args<'_, '_>) -> Operand {
    // An array written in the call with an error in it is that error before anything else.
    for at in 0..args.len() {
        if let Operand::Scalar(Value::Error(ErrorKind::Other(code))) = args.operand(at)
            && &*code == ARRAY_WITH_ERROR
        {
            return error(ErrorKind::Other(code));
        }
    }
    // A text for the function or the option is an invalid argument, not a value error.
    let numeric = |args: &mut Args<'_, '_>, at: usize| match args.scalar(at) {
        Value::Text(_) => Err(invalid()),
        other => crate::eval::number_of(&other),
    };
    let (code, option) = match (numeric(args, 0), numeric(args, 1)) {
        (Ok(code), Ok(option)) => (code, option.trunc()),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let Some((name, positional)) = aggregate_function(code) else {
        return error(invalid());
    };
    if !(0.0..=7.0).contains(&option) {
        return error(invalid());
    }
    let ignore_errors = matches!(option, 2.0..=3.0 | 6.0..=7.0);
    let leave = Leave {
        hidden_rows: matches!(option, 1.0 | 3.0 | 5.0 | 7.0),
        filtered_rows: matches!(option, 1.0 | 3.0 | 5.0 | 7.0),
        subtotals: option < 4.0,
    };
    if positional && args.len() < 4 {
        return error(ErrorKind::Other(super::MISSING_ARGUMENT.into()));
    }
    let last = args.len();
    let data_ats: Vec<usize> = if positional {
        vec![2]
    } else {
        (2..last).collect()
    };
    let mut nodes: Vec<Node> = Vec::new();
    for at in data_ats {
        // The data are read as an array: an operator in them works on every item.
        let before = std::mem::replace(&mut args.frame.array, true);
        let data = args.operand(at);
        args.frame.array = before;
        let operand = leaving_out(args.site, data, leave, true);
        let operand = if ignore_errors {
            without_errors(args.site, operand)
        } else {
            Some(operand)
        };
        if let Some(operand) = operand {
            nodes.push(constant(operand));
        }
    }
    if positional {
        let k = args.operand(3);
        let several = crate::eval::grid_of(args.site, &k).is_some();
        if several && matches!(name, "LARGE" | "SMALL") {
            return error(invalid());
        }
        nodes.push(constant(k));
    }
    let Some(spec) = lookup(name) else {
        return error(invalid());
    };
    let missing = vec![false; nodes.len()];
    let mut inner = Args {
        site: args.site,
        nodes: &nodes,
        missing: &missing,
        fixed: &[],
        frame: &mut Frame::default(),
    };
    super::call(&spec, &mut inner)
}
