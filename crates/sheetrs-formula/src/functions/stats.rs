//! The statistical functions of the catalog.

use crate::fmath;
use sheetrs_core::{ErrorKind, Value, ValueRef};

use super::distributions::{binomial_cdf, f_cdf, normal_cdf, t_cdf};
use super::special::gamma_q;
use super::{
    Args, Item, MANY, Operand, Run, Sum, TEXT_IN_PARAMETERS, count_result, each_cell, error,
    finite, number, whole,
};
use crate::eval::ordered_values;
use crate::eval::same;

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these statistical functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "MEDIAN" => (1, MANY, |a| list(a, Mode::Strict, median)),
        "MODE" | "MODE.SNGL" => (1, MANY, |a| list(a, Mode::Strict, mode)),
        "STDEV" | "STDEV.S" => (0, MANY, |a| {
            list_last_first(a, Mode::Strict, |v| spread(v, true, true))
        }),
        "STDEVP" | "STDEV.P" => (0, MANY, |a| {
            list_last_first(a, Mode::Strict, |v| spread(v, false, true))
        }),
        "VAR" | "VAR.S" => (0, MANY, |a| {
            list_last_first(a, Mode::Strict, |v| spread(v, true, false))
        }),
        "VARP" | "VAR.P" => (0, MANY, |a| {
            list_last_first(a, Mode::Strict, |v| spread(v, false, false))
        }),
        "STDEVA" => (0, MANY, |a| {
            list_last_first(a, Mode::Text, |v| spread(v, true, true))
        }),
        "STDEVPA" => (0, MANY, |a| {
            list_last_first(a, Mode::Text, |v| spread(v, false, true))
        }),
        "VARA" => (0, MANY, |a| {
            list_last_first(a, Mode::Text, |v| spread(v, true, false))
        }),
        "VARPA" => (0, MANY, |a| {
            list_last_first(a, Mode::Text, |v| spread(v, false, false))
        }),
        "AVEDEV" => (1, MANY, |a| list_last_first(a, Mode::Params, avedev)),
        "DEVSQ" => (0, MANY, |a| list_last_first(a, Mode::Strict, devsq)),
        "GEOMEAN" => (0, MANY, |a| list_last_first(a, Mode::Params, geomean)),
        "HARMEAN" => (0, MANY, |a| list_last_first(a, Mode::Params, harmean)),
        "KURT" => (1, MANY, |a| list_last_first(a, Mode::Params, kurt)),
        "SKEW" => (1, MANY, |a| {
            list_last_first(a, Mode::Params, |v| skew(v, true))
        }),
        "SKEWP" => (1, MANY, |a| {
            list_last_first(a, Mode::Strict, |v| skew(v, false))
        }),
        "AVERAGEA" => (0, MANY, |a| list_last_first(a, Mode::Text, average)),
        "MAXA" => (1, MANY, |a| {
            list_last_first(a, Mode::Text, |v| Ok(extreme(v, true)))
        }),
        "MINA" => (1, MANY, |a| {
            list_last_first(a, Mode::Text, |v| Ok(extreme(v, false)))
        }),
        "COUNTA" => (0, MANY, counta),
        "LARGE" => (2, 2, |a| order_statistic(a, true)),
        "TRIMMEAN" => (2, 2, trimmean),
        "T.TEST" | "TTEST" => (4, 4, t_test),
        "F.TEST" | "FTEST" => (2, 2, f_test),
        "Z.TEST" | "ZTEST" => (2, 3, z_test),
        "CHISQ.TEST" | "CHITEST" => (2, 2, chi_squared_test),
        "PROB" => (3, 4, probability),
        "B" => (3, 4, binomial_range),
        "CONFIDENCE.T" => (3, 3, confidence_t),
        "MAXIFS" => (3, MANY, |a| {
            super::conditional(a, super::Conditional::Largest)
        }),
        "MINIFS" => (3, MANY, |a| {
            super::conditional(a, super::Conditional::Smallest)
        }),
        "AVERAGEIF" => (2, 3, super::averageif),
        "PERCENTILE" | "PERCENTILE.INC" => (2, 2, |a| percentile(a, Inclusion::Inclusive, false)),
        "PERCENTILE.EXC" => (2, 2, |a| percentile(a, Inclusion::Exclusive, false)),
        "QUARTILE" | "QUARTILE.INC" => (2, 2, |a| percentile(a, Inclusion::Inclusive, true)),
        "QUARTILE.EXC" => (2, 2, |a| percentile(a, Inclusion::Exclusive, true)),
        "PERCENTRANK" | "PERCENTRANK.INC" => (2, 3, |a| percentrank(a, Inclusion::Inclusive)),
        "PERCENTRANK.EXC" => (2, 3, |a| percentrank(a, Inclusion::Exclusive)),
        "RANK" | "RANK.EQ" => (2, 3, |a| rank(a, false)),
        "RANK.AVG" => (2, 3, |a| rank(a, true)),
        "PERMUT" => (2, 2, permut),
        "PERMUTATIONA" => (2, 2, permutationa),
        "FISHER" => (1, 1, fisher),
        "FISHERINV" => (1, 1, fisherinv),
        "STANDARDIZE" => (3, 3, standardize),
        "CORREL" | "PEARSON" => (2, 2, |a| paired(a, 0, 1, correl)),
        "COVAR" | "COVARIANCE.P" => (2, 2, |a| paired(a, 0, 1, |x, y| covariance(x, y, false))),
        "COVARIANCE.S" => (2, 2, |a| paired(a, 0, 1, |x, y| covariance(x, y, true))),
        "RSQ" => (2, 2, |a| paired(a, 0, 1, rsq)),
        "SLOPE" => (2, 2, |a| paired(a, 0, 1, slope)),
        "INTERCEPT" => (2, 2, |a| paired(a, 0, 1, intercept)),
        "STEYX" => (2, 2, |a| paired(a, 0, 1, steyx)),
        "FORECAST" | "FORECAST.LINEAR" => (3, 3, forecast),
        "SUMX2MY2" => (2, 2, |a| sum_of_squares(a, false, |x, y| x * x - y * y)),
        "SUMX2PY2" => (2, 2, |a| sum_of_squares(a, false, |x, y| x * x + y * y)),
        "SUMXMY2" => (2, 2, |a| sum_of_squares(a, true, |x, y| (x - y) * (x - y))),
        _ => return None,
    })
}

/// How the arguments of an aggregate are read: a text written in the call is an error and a text
/// in a range is left out (`Strict`), or a text counts as 0 and a boolean as its number (`Text`).
#[derive(Clone, Copy)]
pub(super) enum Mode {
    Strict,
    /// As `Strict`, and an error written in the call is `Err:504`.
    Params,
    Text,
}

/// The numbers that the arguments at `ats` stand for, or the first error.
pub(super) fn gather(
    args: &mut Args<'_, '_>,
    ats: &[usize],
    mode: Mode,
) -> Result<Vec<f64>, ErrorKind> {
    gather_in(args, ats, mode, false)
}

/// Like [`gather`]; with `last_first`, the arguments are taken from the last one and an error
/// written in the call, which `LibreOffice` finds before it reads any argument, wins: the first
/// of them in the order of the call.
fn gather_in(
    args: &mut Args<'_, '_>,
    ats: &[usize],
    mode: Mode,
    last_first: bool,
) -> Result<Vec<f64>, ErrorKind> {
    let mut numbers = Vec::new();
    let mut failure: Option<ErrorKind> = None;
    let mut written: Option<ErrorKind> = None;
    for at in ats.iter().copied() {
        let operand = if args.missing[at] {
            Operand::Scalar(Value::Number(0.0))
        } else {
            args.operand(at)
        };
        let mut take = |item: Item<'_>| {
            let is_written_error = matches!(item, Item::Direct(Value::Error(_)));
            let outcome: Result<Option<f64>, ErrorKind> = match (item, mode) {
                (Item::Direct(Value::Number(n)), _) => Ok(Some(*n)),
                (Item::Direct(Value::Bool(b)), _) => Ok(Some(f64::from(u8::from(*b)))),
                (Item::Direct(Value::Empty | Value::EmptyResult), _)
                | (Item::Direct(Value::Text(_)) | Item::Cell(ValueRef::Text(_)), Mode::Text) => {
                    Ok(Some(0.0))
                }
                (Item::Direct(Value::Error(ErrorKind::Other(code))), _) if &**code == "Err:539" => {
                    Err(ErrorKind::Other("Err:539".into()))
                }
                (Item::Direct(Value::Text(_)), Mode::Strict | Mode::Params)
                | (Item::Direct(Value::Error(_)), Mode::Params) => {
                    Err(ErrorKind::Other(TEXT_IN_PARAMETERS.into()))
                }
                (Item::Direct(Value::Error(kind)), _) => Err(kind.clone()),
                (Item::Cell(ValueRef::Number(n)), _) => Ok(Some(n)),
                (Item::Cell(ValueRef::Bool(b)), _) => Ok(Some(f64::from(u8::from(b)))),
                (Item::Cell(ValueRef::Text(_) | ValueRef::Empty), Mode::Strict | Mode::Params)
                | (Item::Cell(ValueRef::Empty), Mode::Text) => Ok(None),
                (Item::Cell(ValueRef::Error(kind)), _) => Err(kind),
            };
            match outcome {
                Ok(Some(n)) => numbers.push(n),
                Ok(None) => {}
                Err(kind) if last_first && is_written_error => written = Some(kind),
                Err(kind) => {
                    failure.get_or_insert(kind);
                }
            }
        };
        match operand {
            Operand::Scalar(value) => take(Item::Direct(&value)),
            Operand::Area(area) => each_cell(args.site, area, &mut take),
            Operand::Areas(areas) => {
                for area in areas {
                    each_cell(args.site, area, &mut take);
                }
            }
            Operand::Array(array) => {
                for value in &array.values {
                    take(Item::Cell(super::as_ref(value)));
                }
            }
        }
    }
    written.or(failure).map_or(Ok(numbers), Err)
}

/// A function of the list of numbers of all the arguments.
fn list(
    args: &mut Args<'_, '_>,
    mode: Mode,
    calculate: fn(&[f64]) -> Result<f64, ErrorKind>,
) -> Operand {
    let ats: Vec<usize> = (0..args.len()).collect();
    match gather(args, &ats, mode).and_then(|values| calculate(&values)) {
        Ok(value) => finite(value),
        Err(kind) => error(kind),
    }
}

/// A function of the list of numbers of all the arguments, taken from the last argument to the
/// first as `LibreOffice` takes them off its stack, which is the order that its sums follow.
fn list_last_first(
    args: &mut Args<'_, '_>,
    mode: Mode,
    calculate: fn(&[f64]) -> Result<f64, ErrorKind>,
) -> Operand {
    let ats: Vec<usize> = (0..args.len()).rev().collect();
    match gather_in(args, &ats, mode, true).and_then(|values| calculate(&values)) {
        Ok(value) => finite(value),
        Err(kind) => error(kind),
    }
}

fn mean(values: &[f64]) -> f64 {
    Sum::of(values) / count_float(values.len())
}

pub(super) fn count_float(count: usize) -> f64 {
    f64::from(u32::try_from(count).unwrap_or(u32::MAX))
}

fn median(values: &[f64]) -> Result<f64, ErrorKind> {
    if values.is_empty() {
        return Err(ErrorKind::Value);
    }
    let mut sorted = values.to_vec();
    sorted.sort_by(f64::total_cmp);
    let middle = sorted.len() / 2;
    Ok(if sorted.len() % 2 == 1 {
        sorted[middle]
    } else {
        f64::midpoint(sorted[middle - 1], sorted[middle])
    })
}

fn mode(values: &[f64]) -> Result<f64, ErrorKind> {
    let mut sorted: Vec<(f64, usize)> = values.iter().copied().zip(0..).collect();
    sorted.sort_by(|a, b| a.0.total_cmp(&b.0).then(a.1.cmp(&b.1)));
    // The value with most repeats, the one that appears first among those with as many.
    let mut best: Option<(f64, usize, usize)> = None;
    let mut start = 0;
    while start < sorted.len() {
        let mut end = start + 1;
        while end < sorted.len() && same(sorted[end].0, sorted[start].0) {
            end += 1;
        }
        let count = end - start;
        let first = sorted[start].1;
        if count > 1 && best.is_none_or(|(_, top, at)| count > top || (count == top && first < at))
        {
            // The last of the sorted zeros is `0` when there is one.
            best = Some((sorted[end - 1].0, count, first));
        }
        start = end;
    }
    best.map(|(value, ..)| value).ok_or(ErrorKind::Value)
}

fn spread(values: &[f64], sample: bool, root: bool) -> Result<f64, ErrorKind> {
    let count = values.len();
    if count < usize::from(sample) + 1 {
        return Err(ErrorKind::DivZero);
    }
    let divisor = count_float(if sample { count - 1 } else { count });
    let variance = squared_deviations(values) / divisor;
    Ok(if root { variance.sqrt() } else { variance })
}

/// The sum of the squares of the deviations from the mean, which `LibreOffice` adds one after the
/// other with no compensation, after it has compensated the sum that gives the mean.
fn squared_deviations(values: &[f64]) -> f64 {
    let center = mean(values);
    values
        .iter()
        .fold(0.0, |total, x| total + (x - center) * (x - center))
}

fn avedev(values: &[f64]) -> Result<f64, ErrorKind> {
    if values.is_empty() {
        return Err(ErrorKind::Num);
    }
    let center = mean(values);
    let deviations: Vec<f64> = values.iter().map(|x| (x - center).abs()).collect();
    Ok(Sum::of(&deviations) / count_float(values.len()))
}

fn devsq(values: &[f64]) -> Result<f64, ErrorKind> {
    if values.is_empty() {
        return Err(ErrorKind::DivZero);
    }
    Ok(squared_deviations(values))
}

fn geomean(values: &[f64]) -> Result<f64, ErrorKind> {
    if values.is_empty() {
        return Err(ErrorKind::Num);
    }
    // The first value that is not positive decides.
    match values.iter().find(|x| **x <= 0.0) {
        Some(x) if same(*x, 0.0) => return Ok(0.0),
        Some(_) => return Err(ErrorKind::Other(super::INVALID_ARGUMENT.into())),
        None => {}
    }
    let logs: Vec<f64> = values.iter().map(|x| fmath::ln(*x)).collect();
    Ok(fmath::exp(Sum::of(&logs) / count_float(values.len())))
}

fn harmean(values: &[f64]) -> Result<f64, ErrorKind> {
    if values.is_empty() {
        return Err(ErrorKind::Num);
    }
    if values.iter().any(|x| *x <= 0.0) {
        return Err(ErrorKind::Other(super::INVALID_ARGUMENT.into()));
    }
    let inverses: Vec<f64> = values.iter().map(|x| 1.0 / x).collect();
    Ok(count_float(values.len()) / Sum::of(&inverses))
}

fn kurt(values: &[f64]) -> Result<f64, ErrorKind> {
    let n = count_float(values.len());
    if values.len() < 4 {
        return Err(ErrorKind::DivZero);
    }
    let center = mean(values);
    let squares: Vec<f64> = values.iter().map(|x| (x - center) * (x - center)).collect();
    let deviation = (Sum::of(&squares) / (n - 1.0)).sqrt();
    if deviation == 0.0 {
        return Err(ErrorKind::DivZero);
    }
    let fourths: Vec<f64> = values
        .iter()
        .map(|x| {
            let unit = (x - center) / deviation;
            let twice = unit * unit;
            twice * twice
        })
        .collect();
    Ok(
        n * (n + 1.0) / ((n - 1.0) * (n - 2.0) * (n - 3.0)) * Sum::of(&fourths)
            - 3.0 * (n - 1.0) * (n - 1.0) / ((n - 2.0) * (n - 3.0)),
    )
}

fn skew(values: &[f64], sample: bool) -> Result<f64, ErrorKind> {
    let n = count_float(values.len());
    if values.len() < if sample { 3 } else { 1 } {
        return Err(ErrorKind::DivZero);
    }
    let center = mean(values);
    let squares: Vec<f64> = values.iter().map(|x| (x - center) * (x - center)).collect();
    let divisor = if sample { n - 1.0 } else { n };
    let deviation = (Sum::of(&squares) / divisor).sqrt();
    if deviation == 0.0 {
        return Err(ErrorKind::Other(super::INVALID_ARGUMENT.into()));
    }
    let cubes: Vec<f64> = values
        .iter()
        .map(|x| {
            let deviations = (x - center) / deviation;
            deviations * deviations * deviations
        })
        .collect();
    let total = Sum::of(&cubes);
    Ok(if sample {
        total * n / (n - 1.0) / (n - 2.0)
    } else {
        total / n
    })
}

fn average(values: &[f64]) -> Result<f64, ErrorKind> {
    if values.is_empty() {
        Err(ErrorKind::DivZero)
    } else {
        Ok(mean(values))
    }
}

fn extreme(values: &[f64], largest: bool) -> f64 {
    let mut found: Option<f64> = None;
    for value in values {
        found = Some(match found {
            Some(best) if largest && best >= *value || !largest && best <= *value => best,
            _ => *value,
        });
    }
    found.unwrap_or(0.0)
}

fn counta(args: &mut Args<'_, '_>) -> Operand {
    let mut counted = 0_usize;
    let mut inline_error = false;
    args.walk(|item| match item {
        Item::Direct(Value::Empty | Value::EmptyResult) | Item::Cell(ValueRef::Empty) => {}
        Item::Direct(Value::Error(ErrorKind::Other(code))) if &**code == "Err:539" => {
            inline_error = true;
        }
        Item::Direct(_) | Item::Cell(_) => counted += 1,
    });
    if inline_error {
        return error(ErrorKind::Other("Err:539".into()));
    }
    count_result(counted)
}

fn order_statistic(args: &mut Args<'_, '_>, largest: bool) -> Operand {
    let rank = match args.scalar(1) {
        Value::Number(n) => n,
        Value::Bool(flag) => f64::from(u8::from(flag)),
        Value::Empty | Value::EmptyResult => 0.0,
        Value::Error(kind) => return error(kind),
        Value::Text(_) => return error(ErrorKind::Other(TEXT_IN_PARAMETERS.into())),
    };
    let mut values = match gather(args, &[0], Mode::Strict) {
        Ok(values) => values,
        Err(kind) => return error(kind),
    };
    values.sort_by(f64::total_cmp);
    let count = count_float(values.len());
    let position = if largest { count + 1.0 - rank } else { rank };
    if position < 1.0 || whole(position) > values.len() {
        return error(ErrorKind::Value);
    }
    number(values[whole(position) - 1])
}

/// Whether a percentile counts the ends of the data as the first and last ranks, or leaves them
/// outside.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Inclusion {
    Inclusive,
    Exclusive,
}

fn sorted_numbers(args: &mut Args<'_, '_>) -> Result<Vec<f64>, ErrorKind> {
    let mut values = gather(args, &[0], Mode::Strict)?;
    values.sort_by(f64::total_cmp);
    Ok(values)
}

fn invalid_argument() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

fn trimmean(args: &mut Args<'_, '_>) -> Operand {
    let alpha = match args.number(1) {
        Ok(alpha) => alpha,
        Err(kind) => return error(kind),
    };
    let values = match sorted_numbers(args) {
        Ok(values) => values,
        Err(kind) => return error(kind),
    };
    if !(0.0..1.0).contains(&alpha) {
        return error(invalid_argument());
    }
    if values.is_empty() {
        return error(ErrorKind::Value);
    }
    let cut = whole(count_float(values.len()) * alpha / 2.0);
    finite(mean(&values[cut..values.len() - cut]))
}

/// The value at the position `position` of the sorted `values`, from 0, interpolated between the
/// two that surround it.
fn interpolated(values: &[f64], position: f64) -> f64 {
    let below = position.floor();
    let at = whole(below).min(values.len() - 1);
    let fraction = position - below;
    if fraction == 0.0 || at + 1 >= values.len() {
        values[at]
    } else {
        values[at] + fraction * (values[at + 1] - values[at])
    }
}

fn percentile(args: &mut Args<'_, '_>, inclusion: Inclusion, quartile: bool) -> Operand {
    let level = match args.number(1) {
        Ok(level) => level,
        Err(kind) => return error(kind),
    };
    let values = match sorted_numbers(args) {
        Ok(values) => values,
        Err(kind) => return error(kind),
    };
    let fraction = if quartile {
        let quarter = level.trunc();
        let allowed = if inclusion == Inclusion::Inclusive {
            0.0..=4.0
        } else {
            1.0..=3.0
        };
        if !allowed.contains(&quarter) {
            return error(invalid_argument());
        }
        quarter / 4.0
    } else {
        let allowed = if inclusion == Inclusion::Inclusive {
            0.0..=1.0
        } else {
            f64::MIN_POSITIVE..=1.0 - f64::EPSILON / 2.0
        };
        if !allowed.contains(&level) {
            return error(invalid_argument());
        }
        level
    };
    if values.is_empty() {
        return error(ErrorKind::Value);
    }
    let count = count_float(values.len());
    let position = match inclusion {
        Inclusion::Inclusive => fraction * (count - 1.0),
        Inclusion::Exclusive => {
            let rank = fraction * (count + 1.0);
            if rank < 1.0 || rank > count {
                return error(ErrorKind::Other(TEXT_IN_PARAMETERS.into()));
            }
            rank - 1.0
        }
    };
    finite(interpolated(&values, position))
}

fn percentrank(args: &mut Args<'_, '_>, inclusion: Inclusion) -> Operand {
    let x = match args.number(1) {
        Ok(x) => x,
        Err(kind) => return error(kind),
    };
    let digits = if args.len() > 2 {
        match args.number(2) {
            Ok(digits) => digits.trunc(),
            Err(kind) => return error(kind),
        }
    } else {
        3.0
    };
    let values = match sorted_numbers(args) {
        Ok(values) => values,
        Err(kind) => return error(kind),
    };
    if digits < 1.0 {
        return error(invalid_argument());
    }
    let count = count_float(values.len());
    let (Some(first), Some(last)) = (values.first(), values.last()) else {
        return error(ErrorKind::Na);
    };
    if x < *first || x > *last {
        return error(ErrorKind::Value);
    }
    if values.len() == 1 {
        return number(1.0);
    }
    let below = values.iter().rposition(|value| *value <= x).unwrap_or(0);
    let low = values[below];
    let position = if same(low, x) || below + 1 >= values.len() {
        count_float(below) + 1.0
    } else {
        count_float(below) + 1.0 + (x - low) / (values[below + 1] - low)
    };
    let ratio = match inclusion {
        Inclusion::Inclusive => (position - 1.0) / (count - 1.0),
        Inclusion::Exclusive => position / (count + 1.0),
    };
    let scale = fmath::powf(10_f64, digits);
    number((ratio * scale + 0.5).floor() / scale)
}

fn rank(args: &mut Args<'_, '_>, average: bool) -> Operand {
    let x = match args.number(0) {
        Ok(x) => x,
        Err(kind) => return error(kind),
    };
    let ascending = args.len() > 2
        && match args.number(2) {
            Ok(order) => !same(order, 0.0),
            Err(kind) => return error(kind),
        };
    let values = match gather(args, &[1], Mode::Strict) {
        Ok(values) => values,
        Err(kind) => return error(kind),
    };
    let ahead = |value: &f64| if ascending { *value < x } else { *value > x };
    let ties = values.iter().filter(|value| same(**value, x)).count();
    if ties == 0 {
        return error(ErrorKind::Na);
    }
    let better = count_float(values.iter().filter(|value| ahead(value)).count());
    number(if average {
        better + 1.0 + (count_float(ties) - 1.0) / 2.0
    } else {
        better + 1.0
    })
}

fn permut(args: &mut Args<'_, '_>) -> Operand {
    let (n, k) = match (args.number(0), args.number(1)) {
        (Ok(n), Ok(k)) => (n.trunc(), k.trunc()),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    if n < 0.0 || k < 0.0 || k > n {
        return error(invalid_argument());
    }
    // The product is infinite long before 400 factors, whatever the numbers are.
    let mut product = 1.0;
    let mut factor = n - k + 1.0;
    let mut count = 0_u32;
    while factor <= n && count < 400 {
        product *= factor;
        factor += 1.0;
        count += 1;
    }
    if factor <= n {
        return error(ErrorKind::Num);
    }
    finite(product)
}

fn permutationa(args: &mut Args<'_, '_>) -> Operand {
    let (n, k) = match (args.number(0), args.number(1)) {
        (Ok(n), Ok(k)) => (n.trunc(), k.trunc()),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    if n < 0.0 || k < 0.0 {
        return error(invalid_argument());
    }
    finite(fmath::powf(n, k))
}

fn fisher(args: &mut Args<'_, '_>) -> Operand {
    match args.number(0) {
        Ok(x) if x.abs() >= 1.0 => error(invalid_argument()),
        Ok(x) => finite(fmath::atanh(x)),
        Err(kind) => error(kind),
    }
}

fn fisherinv(args: &mut Args<'_, '_>) -> Operand {
    match args.number(0) {
        Ok(y) => {
            let e = fmath::exp(2.0 * y);
            number(if e.is_infinite() {
                1.0
            } else {
                (e - 1.0) / (e + 1.0)
            })
        }
        Err(kind) => error(kind),
    }
}

fn standardize(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), args.number(1), args.number(2)) {
        (Ok(x), Ok(mean), Ok(deviation)) => {
            if deviation < 0.0 {
                error(invalid_argument())
            } else if deviation == 0.0 {
                error(ErrorKind::DivZero)
            } else {
                finite((x - mean) / deviation)
            }
        }
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => error(kind),
    }
}

/// The cells that argument `at` stands for, in order, with an empty one where the range has none.
fn cells_of(args: &mut Args<'_, '_>, at: usize) -> Result<Vec<Value>, ErrorKind> {
    let values = match args.operand(at) {
        Operand::Scalar(Value::Error(kind)) => return Err(kind),
        Operand::Scalar(value) => vec![value],
        Operand::Area(area) => ordered_values(args.site, area, true),
        Operand::Areas(areas) => areas
            .into_iter()
            .flat_map(|area| ordered_values(args.site, area, true))
            .collect(),
        Operand::Array(array) => array.values,
    };
    Ok(values)
}

fn number_in(value: &Value) -> Result<Option<f64>, ErrorKind> {
    match value {
        Value::Number(n) => Ok(Some(*n)),
        Value::Bool(flag) => Ok(Some(f64::from(u8::from(*flag)))),
        Value::EmptyResult => Ok(Some(0.0)),
        Value::Empty | Value::Text(_) => Ok(None),
        Value::Error(kind) => Err(kind.clone()),
    }
}

/// The rows and columns of argument `at`, which a call of two vectors compares before it reads a cell.
fn shape_of(args: &mut Args<'_, '_>, at: usize) -> (usize, usize) {
    match args.operand(at) {
        Operand::Area(area) => (
            usize::try_from(area.rows.1 - area.rows.0 + 1).unwrap_or(1)
                * (area.sheets.1 - area.sheets.0 + 1),
            usize::try_from(area.columns.1 - area.columns.0 + 1).unwrap_or(1),
        ),
        Operand::Array(array) => (array.values.len() / array.columns.max(1), array.columns),
        Operand::Areas(areas) => {
            let count: u64 = areas
                .iter()
                .map(|area| {
                    u64::from(area.rows.1 - area.rows.0 + 1)
                        * u64::from(area.columns.1 - area.columns.0 + 1)
                })
                .sum();
            (usize::try_from(count).unwrap_or(usize::MAX), 1)
        }
        Operand::Scalar(_) => (1, 1),
    }
}

/// The cells of two arguments that a call of two vectors reads: the error of an argument of one cell
/// comes before the comparison of the shapes, and the two have to have the same rows and columns.
fn vectors(
    args: &mut Args<'_, '_>,
    first: usize,
    second: usize,
    unequal: ErrorKind,
) -> Result<(Vec<Value>, Vec<Value>), ErrorKind> {
    let (a, b) = (cells_of(args, first)?, cells_of(args, second)?);
    for cells in [&b, &a] {
        if let [Value::Error(kind)] = cells.as_slice() {
            return Err(kind.clone());
        }
    }
    if shape_of(args, first) != shape_of(args, second) {
        return Err(unequal);
    }
    Ok((a, b))
}

/// The pairs of numbers of the arguments `first` and `second`: a pair with a text or an empty cell
/// is left out, and the two have the same shape.
fn pairs(
    args: &mut Args<'_, '_>,
    first: usize,
    second: usize,
) -> Result<(Vec<f64>, Vec<f64>), ErrorKind> {
    let (a, b) = vectors(args, first, second, invalid_argument())?;
    let (mut xs, mut ys) = (Vec::new(), Vec::new());
    for (left, right) in a.iter().zip(&b) {
        if matches!(left, Value::Empty | Value::Text(_))
            || matches!(right, Value::Empty | Value::Text(_))
        {
            continue;
        }
        let right = number_in(right)?;
        if let (Some(left), Some(right)) = (number_in(left)?, right) {
            xs.push(left);
            ys.push(right);
        }
    }
    Ok((xs, ys))
}

/// The pairs of the call of a regression: none is `#VALUE!`.
fn regression_pairs(
    args: &mut Args<'_, '_>,
    first: usize,
    second: usize,
) -> Result<(Vec<f64>, Vec<f64>), ErrorKind> {
    let (x, y) = pairs(args, first, second)?;
    if x.is_empty() {
        return Err(ErrorKind::Value);
    }
    Ok((x, y))
}

fn paired(
    args: &mut Args<'_, '_>,
    first: usize,
    second: usize,
    calculate: fn(&[f64], &[f64]) -> Result<f64, ErrorKind>,
) -> Operand {
    match regression_pairs(args, first, second).and_then(|(x, y)| calculate(&x, &y)) {
        Ok(value) => finite(value),
        Err(kind) => error(kind),
    }
}

/// The sums of the products of the deviations of two lists: of the first, of the second and of
/// both together.
fn deviations(x: &[f64], y: &[f64]) -> (f64, f64, f64) {
    let (mx, my) = (mean(x), mean(y));
    let xx: Vec<f64> = x.iter().map(|v| (v - mx) * (v - mx)).collect();
    let yy: Vec<f64> = y.iter().map(|v| (v - my) * (v - my)).collect();
    let xy: Vec<f64> = x.iter().zip(y).map(|(a, b)| (a - mx) * (b - my)).collect();
    (Sum::of(&xx), Sum::of(&yy), Sum::of(&xy))
}

fn correl(x: &[f64], y: &[f64]) -> Result<f64, ErrorKind> {
    if x.len() < 2 {
        return Err(ErrorKind::DivZero);
    }
    let (xx, yy, xy) = deviations(x, y);
    if xx == 0.0 || yy == 0.0 {
        return Err(ErrorKind::DivZero);
    }
    Ok(xy / (xx * yy).sqrt())
}

fn rsq(x: &[f64], y: &[f64]) -> Result<f64, ErrorKind> {
    let r = correl(x, y)?;
    Ok(r * r)
}

fn covariance(x: &[f64], y: &[f64], sample: bool) -> Result<f64, ErrorKind> {
    if sample && x.len() < 2 {
        return Err(ErrorKind::Value);
    }
    if x.is_empty() {
        return Err(ErrorKind::DivZero);
    }
    let (_, _, xy) = deviations(x, y);
    Ok(xy / count_float(if sample { x.len() - 1 } else { x.len() }))
}

/// The line through the points `(x, y)`: the slope and the intercept.
fn line(y: &[f64], x: &[f64]) -> Result<(f64, f64), ErrorKind> {
    if x.len() < 2 {
        return Err(ErrorKind::DivZero);
    }
    let (xx, _, xy) = deviations(x, y);
    if xx == 0.0 {
        return Err(ErrorKind::DivZero);
    }
    let slope = xy / xx;
    Ok((slope, mean(y) - slope * mean(x)))
}

fn slope(y: &[f64], x: &[f64]) -> Result<f64, ErrorKind> {
    line(y, x).map(|(slope, _)| slope)
}

fn intercept(y: &[f64], x: &[f64]) -> Result<f64, ErrorKind> {
    line(y, x).map(|(_, intercept)| intercept)
}

fn steyx(y: &[f64], x: &[f64]) -> Result<f64, ErrorKind> {
    if x.len() < 3 {
        return Err(ErrorKind::Value);
    }
    let (xx, yy, xy) = deviations(x, y);
    if xx == 0.0 {
        return Err(ErrorKind::DivZero);
    }
    let remainder = yy - xy * xy / xx;
    Ok((remainder / (count_float(x.len()) - 2.0)).sqrt())
}

fn forecast(args: &mut Args<'_, '_>) -> Operand {
    let at = match args.number(0) {
        Ok(at) => at,
        Err(kind) => return error(kind),
    };
    match regression_pairs(args, 1, 2).and_then(|(y, x)| line(&y, &x)) {
        Ok((slope, intercept)) => finite(intercept + slope * at),
        Err(kind) => error(kind),
    }
}

/// `SUMX2MY2`, `SUMX2PY2` and `SUMXMY2`: a sum over the pairs of two lists of the same size; a pair
/// with a text is left out, or is `#VALUE!` when `strict`.
fn sum_of_squares(args: &mut Args<'_, '_>, strict: bool, term: fn(f64, f64) -> f64) -> Operand {
    let terms = vectors(args, 0, 1, ErrorKind::Value).and_then(|(a, b)| {
        if strict {
            squared_differences(&a, &b, term)
        } else {
            let mut terms = Vec::new();
            for (left, right) in a.iter().zip(&b) {
                if matches!(left, Value::Empty | Value::Text(_))
                    || matches!(right, Value::Empty | Value::Text(_))
                {
                    continue;
                }
                if let (Some(x), Some(y)) = (number_in(left)?, number_in(right)?) {
                    terms.push(term(x, y));
                }
            }
            Ok(terms)
        }
    });
    match terms {
        Ok(terms) => finite(Sum::of(&terms)),
        Err(kind) => error(kind),
    }
}

/// The terms of `SUMXMY2`: an error cell decides before a text does, the one of the second vector
/// before the one of the first, and an empty cell is 0.
fn squared_differences(
    a: &[Value],
    b: &[Value],
    term: fn(f64, f64) -> f64,
) -> Result<Vec<f64>, ErrorKind> {
    for (left, right) in a.iter().zip(b) {
        for value in [right, left] {
            if let Value::Error(kind) = value {
                return Err(kind.clone());
            }
        }
    }
    let read = |value: &Value| match value {
        Value::Text(_) => Err(ErrorKind::Value),
        Value::Empty => Ok(0.0),
        other => number_in(other).map(Option::unwrap_or_default),
    };
    a.iter()
        .zip(b)
        .map(|(left, right)| Ok(term(read(left)?, read(right)?)))
        .collect()
}

fn sample_variance(values: &[f64]) -> f64 {
    let center = mean(values);
    let squares: Vec<f64> = values.iter().map(|x| (x - center) * (x - center)).collect();
    Sum::of(&squares) / (count_float(values.len()) - 1.0)
}

fn t_test(args: &mut Args<'_, '_>) -> Operand {
    let tails = args.number(2);
    let kind = args.number(3);
    let (tails, kind) = match (tails, kind) {
        (Ok(tails), Ok(kind)) => (tails.trunc(), kind.trunc()),
        (Err(failure), _) | (_, Err(failure)) => return error(failure),
    };
    if !(1.0..=2.0).contains(&tails) || !(1.0..=3.0).contains(&kind) {
        return error(ErrorKind::Other(super::INVALID_ARGUMENT.into()));
    }
    let (first, second) = if kind < 1.5 {
        match pairs(args, 0, 1) {
            Ok(pairs) => pairs,
            Err(failure) => return error(failure),
        }
    } else {
        match (
            gather(args, &[0], Mode::Strict),
            gather(args, &[1], Mode::Strict),
        ) {
            (Ok(first), Ok(second)) => (first, second),
            (Err(failure), _) | (_, Err(failure)) => return error(failure),
        }
    };
    let (n1, n2) = (count_float(first.len()), count_float(second.len()));
    if first.len() < 2 || second.len() < 2 {
        return error(if kind < 1.5 {
            ErrorKind::DivZero
        } else {
            ErrorKind::Value
        });
    }
    let (statistic, df) = if kind < 1.5 {
        let differences: Vec<f64> = first.iter().zip(&second).map(|(a, b)| a - b).collect();
        let n = count_float(differences.len());
        (
            mean(&differences) / (sample_variance(&differences) / n).sqrt(),
            n - 1.0,
        )
    } else if kind < 2.5 {
        let pooled = ((n1 - 1.0) * sample_variance(&first) + (n2 - 1.0) * sample_variance(&second))
            / (n1 + n2 - 2.0);
        (
            (mean(&first) - mean(&second)) / (pooled * (1.0 / n1 + 1.0 / n2)).sqrt(),
            n1 + n2 - 2.0,
        )
    } else {
        let (v1, v2) = (sample_variance(&first) / n1, sample_variance(&second) / n2);
        (
            (mean(&first) - mean(&second)) / (v1 + v2).sqrt(),
            fmath::powi(v1 + v2, 2) / (v1 * v1 / (n1 - 1.0) + v2 * v2 / (n2 - 1.0)),
        )
    };
    if !statistic.is_finite() {
        return error(ErrorKind::DivZero);
    }
    finite(tails * (1.0 - t_cdf(statistic.abs(), df)))
}

fn f_test(args: &mut Args<'_, '_>) -> Operand {
    let (first, second) = match (
        gather(args, &[0], Mode::Strict),
        gather(args, &[1], Mode::Strict),
    ) {
        (Ok(first), Ok(second)) => (first, second),
        (Err(failure), _) | (_, Err(failure)) => return error(failure),
    };
    if first.len() < 2 || second.len() < 2 {
        return error(ErrorKind::Value);
    }
    let (v1, v2) = (sample_variance(&first), sample_variance(&second));
    if v1 == 0.0 || v2 == 0.0 {
        return error(ErrorKind::Value);
    }
    let cdf = f_cdf(
        v1 / v2,
        count_float(first.len()) - 1.0,
        count_float(second.len()) - 1.0,
    );
    finite(2.0 * cdf.min(1.0 - cdf))
}

fn z_test(args: &mut Args<'_, '_>) -> Operand {
    let x = match args.number(1) {
        Ok(x) => x,
        Err(failure) => return error(failure),
    };
    let sigma = if args.len() > 2 {
        match args.number(2) {
            Ok(sigma) => Some(sigma),
            Err(failure) => return error(failure),
        }
    } else {
        None
    };
    let values = match gather(args, &[0], Mode::Strict) {
        Ok(values) => values,
        Err(failure) => return error(failure),
    };
    if values.is_empty() {
        return error(ErrorKind::Na);
    }
    let n = count_float(values.len());
    // A given deviation that is not positive is told before a sample of one value.
    if sigma.is_some_and(|sigma| sigma <= 0.0) {
        return error(ErrorKind::Other(super::INVALID_ARGUMENT.into()));
    }
    if values.len() < 2 {
        return error(ErrorKind::DivZero);
    }
    let deviation = match sigma {
        Some(sigma) => sigma,
        None if values.len() > 1 => sample_variance(&values).sqrt(),
        None => return error(ErrorKind::DivZero),
    };
    if deviation <= 0.0 {
        return error(ErrorKind::Other(super::INVALID_ARGUMENT.into()));
    }
    finite(1.0 - normal_cdf((mean(&values) - x) / (deviation / n.sqrt())))
}

fn chi_squared_test(args: &mut Args<'_, '_>) -> Operand {
    let (actual, expected) = match (cells_of(args, 0), cells_of(args, 1)) {
        (Ok(actual), Ok(expected)) => (actual, expected),
        (Err(failure), _) | (_, Err(failure)) => return error(failure),
    };
    let columns = match args.operand(0) {
        Operand::Area(area) => usize::try_from(area.columns.1 - area.columns.0 + 1).unwrap_or(1),
        Operand::Array(array) => array.columns,
        _ => 1,
    };
    if actual.len() != expected.len() {
        return error(ErrorKind::Other(super::INVALID_ARGUMENT.into()));
    }
    let mut statistic = 0.0;
    for (a, e) in actual.iter().zip(&expected) {
        match (number_in(a), number_in(e)) {
            (Ok(Some(a)), Ok(Some(e))) => {
                if e == 0.0 {
                    return error(ErrorKind::DivZero);
                }
                statistic += (a - e) * (a - e) / e;
            }
            (Err(failure), _) | (_, Err(failure)) => return error(failure),
            _ => {}
        }
    }
    let rows = actual.len() / columns.max(1);
    let df = if rows > 1 && columns > 1 {
        count_float((rows - 1) * (columns - 1))
    } else {
        count_float(actual.len()) - 1.0
    };
    if df < 1.0 {
        return error(ErrorKind::Value);
    }
    finite(gamma_q(df / 2.0, statistic / 2.0))
}

fn probability(args: &mut Args<'_, '_>) -> Operand {
    let (values, weights) = match (cells_of(args, 0), cells_of(args, 1)) {
        (Ok(values), Ok(weights)) => (values, weights),
        (Err(failure), _) | (_, Err(failure)) => return error(failure),
    };
    let lower = args.number(2);
    let upper = if args.len() > 3 {
        args.number(3)
    } else {
        lower.clone()
    };
    let (lower, upper) = match (lower, upper) {
        (Ok(lower), Ok(upper)) => (lower.min(upper), lower.max(upper)),
        (Err(failure), _) | (_, Err(failure)) => return error(failure),
    };
    if values.len() != weights.len() {
        return error(ErrorKind::Na);
    }
    let mut total = 0.0;
    let mut picked = 0.0;
    for (value, weight) in values.iter().zip(&weights) {
        let (Ok(Some(value)), Ok(Some(weight))) = (number_in(value), number_in(weight)) else {
            return error(ErrorKind::Value);
        };
        if !(0.0..=1.0).contains(&weight) {
            return error(ErrorKind::Value);
        }
        total += weight;
        if value >= lower && value <= upper {
            picked += weight;
        }
    }
    if (total - 1.0).abs() > 1e-9 {
        return error(ErrorKind::Value);
    }
    finite(picked)
}

fn binomial_range(args: &mut Args<'_, '_>) -> Operand {
    let values: Result<[f64; 3], ErrorKind> =
        (|| Ok([args.number(0)?, args.number(1)?, args.number(2)?]))();
    let upper = if args.len() > 3 {
        args.number(3).map(Some)
    } else {
        Ok(None)
    };
    match (values, upper) {
        (Ok([trials, p, low]), Ok(upper)) => {
            let (trials, low) = (trials.trunc(), low.trunc());
            let high = upper.map_or(low, f64::trunc);
            if trials < 0.0 || !(0.0..=1.0).contains(&p) || low < 0.0 || high > trials || low > high
            {
                return error(ErrorKind::Other(super::INVALID_ARGUMENT.into()));
            }
            let below = if low > 0.0 {
                binomial_cdf(low - 1.0, trials, p)
            } else {
                0.0
            };
            finite(binomial_cdf(high, trials, p) - below)
        }
        (Err(failure), _) | (_, Err(failure)) => error(failure),
    }
}

fn confidence_t(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), args.number(1), args.number(2)) {
        (Ok(alpha), Ok(deviation), Ok(size)) => {
            let size = size.trunc();
            if alpha <= 0.0 || alpha >= 1.0 || deviation <= 0.0 || size < 1.0 {
                return error(ErrorKind::Other(super::INVALID_ARGUMENT.into()));
            }
            if size < 2.0 {
                return error(ErrorKind::DivZero);
            }
            let quantile =
                super::special::invert(|x| t_cdf(x, size - 1.0), 1.0 - alpha / 2.0, 0.0, 1.0);
            finite(quantile * deviation / size.sqrt())
        }
        (Err(failure), ..) | (_, Err(failure), _) | (.., Err(failure)) => error(failure),
    }
}
