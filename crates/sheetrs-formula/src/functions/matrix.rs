//! The functions of the catalog that work on rectangles of numbers and give a rectangle.

use crate::fmath;
use sheetrs_core::{ErrorKind, Value};

use super::stats::{Mode, count_float, gather};
use super::{Args, MANY, Operand, Run, error, number_of};
use crate::eval::{Array, ordered_values, same};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "TRANSPOSE" => (1, 1, transpose),
        "MMULT" => (2, 2, multiply),
        "MDETERM" => (1, 1, determinant),
        "MINVERSE" => (1, 1, inverse),
        "MUNIT" => (1, 1, identity),
        "SEQUENCE" => (1, 4, sequence),
        "FREQUENCY" => (2, 2, frequency),
        "MODE.MULT" => (1, MANY, modes),
        "TREND" => (1, 4, |a| forecast(a, false)),
        "GROWTH" => (1, 4, |a| forecast(a, true)),
        "LINEST" => (1, 4, |a| regression(a, false)),
        "LOGEST" => (1, 4, |a| regression(a, true)),
        _ => return None,
    })
}

pub(super) fn analysis(name: &str) -> bool {
    matches!(name, "MUNIT" | "SEQUENCE")
}

/// The error of an argument out of its range.
fn invalid() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

/// The error of a regression that has too few points.
fn too_few() -> ErrorKind {
    ErrorKind::Other(super::EXTRA_ARGUMENT_IN_PAIR.into())
}

/// A rectangle of values, row by row.
pub(super) struct Matrix {
    pub(super) rows: usize,
    pub(super) columns: usize,
    pub(super) values: Vec<Value>,
}

impl Matrix {
    pub(super) fn new(rows: usize, columns: usize, values: Vec<Value>) -> Self {
        Self {
            rows,
            columns,
            values,
        }
    }

    pub(super) fn at(&self, row: usize, column: usize) -> &Value {
        &self.values[row * self.columns + column]
    }

    /// The numbers of the rectangle; a text or an empty cell is `#VALUE!`.
    fn numbers(&self) -> Result<Vec<f64>, ErrorKind> {
        self.values.iter().map(strict).collect()
    }

    pub(super) fn into_operand(self) -> Operand {
        Operand::Array(Array {
            columns: self.columns,
            values: self.values,
        })
    }
}

pub(super) fn strict(value: &Value) -> Result<f64, ErrorKind> {
    match value {
        Value::Number(n) => Ok(*n),
        Value::Bool(flag) => Ok(f64::from(u8::from(*flag))),
        Value::Error(kind) => Err(kind.clone()),
        Value::Empty | Value::EmptyResult | Value::Text(_) => Err(ErrorKind::Value),
    }
}

/// The rectangle that argument `at` stands for.
pub(super) fn matrix_at(args: &mut Args<'_, '_>, at: usize) -> Result<Matrix, ErrorKind> {
    match args.operand(at) {
        Operand::Scalar(Value::Error(kind)) => Err(kind),
        Operand::Scalar(value) => Ok(Matrix::new(1, 1, vec![value])),
        Operand::Area(area) if area.sheets.0 == area.sheets.1 => {
            let size =
                |range: (_, _)| usize::try_from(range.1 - range.0 + 1).map_err(|_| invalid());
            let (rows, columns) = (size(area.rows)?, size(area.columns)?);
            Ok(Matrix::new(
                rows,
                columns,
                ordered_values(args.site, area, true),
            ))
        }
        Operand::Area(_) | Operand::Areas(_) => Err(ErrorKind::Value),
        Operand::Array(array) => {
            let columns = array.columns.max(1);
            Ok(Matrix::new(
                array.values.len() / columns,
                columns,
                array.values,
            ))
        }
    }
}

pub(super) fn numbers_matrix(rows: usize, columns: usize, numbers: Vec<f64>) -> Operand {
    let values = numbers.into_iter().map(Value::Number).collect();
    Matrix::new(rows, columns, values).into_operand()
}

fn finished(result: Result<Operand, ErrorKind>) -> Operand {
    result.unwrap_or_else(error)
}

fn transpose(args: &mut Args<'_, '_>) -> Operand {
    finished(matrix_at(args, 0).map(|m| {
        let mut values = Vec::with_capacity(m.values.len());
        for column in 0..m.columns {
            for row in 0..m.rows {
                values.push(match m.at(row, column) {
                    Value::Empty => Value::Text(String::new().into()),
                    other => other.clone(),
                });
            }
        }
        Matrix::new(m.columns, m.rows, values).into_operand()
    }))
}

fn multiply(args: &mut Args<'_, '_>) -> Operand {
    let product = |args: &mut Args<'_, '_>| {
        let (a, b) = (matrix_at(args, 0)?, matrix_at(args, 1)?);
        let (left, right) = (a.numbers()?, b.numbers()?);
        if a.columns != b.rows {
            return Err(invalid());
        }
        if a.rows
            .checked_mul(b.columns)
            .is_none_or(|cells| cells > super::MAX_FORMULA_ARRAY_CELLS)
        {
            return Err(invalid());
        }
        let mut out = Vec::with_capacity(a.rows * b.columns);
        for row in 0..a.rows {
            for column in 0..b.columns {
                let sum = (0..a.columns)
                    .map(|k| left[row * a.columns + k] * right[k * b.columns + column])
                    .fold(0.0, |total, term: f64| total + term);
                out.push(sum);
            }
        }
        Ok(numbers_matrix(a.rows, b.columns, out))
    };
    finished(product(args))
}

/// The LU decomposition with partial pivoting of a square matrix held row by row: the
/// permutation of the rows, the sign of the permutation and the decomposition in place; `None`
/// when the matrix is singular.
fn decompose(n: usize, a: &mut [f64]) -> Option<(Vec<usize>, f64)> {
    let mut rows: Vec<usize> = (0..n).collect();
    let mut sign = 1.0;
    for k in 0..n {
        let pivot = (k..n).fold(k, |best, r| {
            if a[r * n + k].abs() > a[best * n + k].abs() {
                r
            } else {
                best
            }
        });
        if a[pivot * n + k] == 0.0 {
            return None;
        }
        if pivot != k {
            for c in 0..n {
                a.swap(pivot * n + c, k * n + c);
            }
            rows.swap(pivot, k);
            sign = -sign;
        }
        for r in k + 1..n {
            let (below, pivot_value) = (a[r * n + k], a[k * n + k]);
            for c in k + 1..n {
                a[r * n + c] = (pivot_value * a[r * n + c] - below * a[k * n + c]) / pivot_value;
            }
            a[r * n + k] = below / pivot_value;
        }
    }
    Some((rows, sign))
}

/// A square matrix as numbers.
fn square(args: &mut Args<'_, '_>) -> Result<(usize, Vec<f64>), ErrorKind> {
    let m = matrix_at(args, 0)?;
    let numbers = m.numbers()?;
    if m.rows == m.columns {
        Ok((m.rows, numbers))
    } else {
        Err(invalid())
    }
}

fn determinant(args: &mut Args<'_, '_>) -> Operand {
    let det = |args: &mut Args<'_, '_>| {
        let (n, mut a) = square(args)?;
        let value = match decompose(n, &mut a) {
            Some((_, sign)) => (0..n).fold(sign, |d, k| d * a[k * n + k]),
            None => 0.0,
        };
        Ok(Operand::Scalar(Value::Number(value)))
    };
    finished(det(args))
}

fn inverse(args: &mut Args<'_, '_>) -> Operand {
    let invert = |args: &mut Args<'_, '_>| {
        let (n, mut a) = square(args)?;
        let (rows, _) = decompose(n, &mut a).ok_or_else(invalid)?;
        let mut out = vec![0.0; n * n];
        for column in 0..n {
            let mut x: Vec<f64> = rows
                .iter()
                .map(|&r| f64::from(u8::from(r == column)))
                .collect();
            for r in 0..n {
                x[r] =
                    compensated(std::iter::once(x[r]).chain((0..r).map(|c| -a[r * n + c] * x[c])));
            }
            for r in (0..n).rev() {
                let sum = compensated(
                    std::iter::once(x[r]).chain((r + 1..n).map(|c| -a[r * n + c] * x[c])),
                );
                x[r] = sum / a[r * n + r];
            }
            for (r, v) in x.into_iter().enumerate() {
                out[r * n + column] = v;
            }
        }
        Ok(numbers_matrix(n, n, out))
    };
    finished(invert(args))
}

/// A count a function takes, cut to a whole number.
fn count_at(args: &mut Args<'_, '_>, at: usize, default: f64) -> Result<usize, ErrorKind> {
    let value = if at < args.len() && !args.missing[at] {
        args.number(at)?
    } else {
        default
    };
    let cut = value.trunc();
    let most = super::count_as_float(super::MAX_FORMULA_ARRAY_CELLS);
    if !(1.0..=most).contains(&cut) {
        return Err(invalid());
    }
    Ok(crate::numbers::whole(cut)
        .and_then(|n| usize::try_from(n).ok())
        .unwrap_or(usize::MAX))
}

fn identity(args: &mut Args<'_, '_>) -> Operand {
    finished(
        count_at(args, 0, 1.0)
            .and_then(|n| {
                if n.checked_mul(n)
                    .is_none_or(|cells| cells > super::MAX_FORMULA_ARRAY_CELLS)
                {
                    return Err(invalid());
                }
                Ok(n)
            })
            .map(|n| {
                let numbers = (0..n * n)
                    .map(|i| f64::from(u8::from(i / n == i % n)))
                    .collect();
                numbers_matrix(n, n, numbers)
            }),
    )
}

fn sequence(args: &mut Args<'_, '_>) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let rows = count_at(args, 0, 1.0)?;
        let columns = count_at(args, 1, 1.0)?;
        if rows
            .checked_mul(columns)
            .is_none_or(|cells| cells > super::MAX_FORMULA_ARRAY_CELLS)
        {
            return Err(invalid());
        }
        let optional = |args: &mut Args<'_, '_>, at: usize, default: f64| {
            if at < args.len() && !args.missing[at] {
                args.number(at)
            } else {
                Ok(default)
            }
        };
        let start = optional(args, 2, 1.0)?;
        let step = optional(args, 3, 1.0)?;
        let numbers = (0..rows * columns)
            .map(|i| start + step * count_float(i))
            .collect();
        Ok(numbers_matrix(rows, columns, numbers))
    };
    finished(build(args))
}

/// The number that a value of a data range is, or the error that it is.
fn data_number(value: &Value) -> Result<f64, ErrorKind> {
    match value {
        Value::Number(n) => Ok(*n),
        Value::Bool(flag) => Ok(f64::from(u8::from(*flag))),
        Value::Error(kind) => Err(kind.clone()),
        Value::Empty | Value::EmptyResult | Value::Text(_) => Err(invalid()),
    }
}

/// The numbers of a range of counts, where a text is left out and an empty cell is beyond every
/// number.
fn counted(matrix: &Matrix) -> Result<Vec<f64>, ErrorKind> {
    let mut numbers = Vec::new();
    for value in &matrix.values {
        match value {
            Value::Number(n) => numbers.push(*n),
            Value::Bool(flag) => numbers.push(f64::from(u8::from(*flag))),
            Value::Empty | Value::EmptyResult => numbers.push(f64::INFINITY),
            Value::Text(_) => {}
            Value::Error(kind) => return Err(kind.clone()),
        }
    }
    Ok(numbers)
}

fn frequency(args: &mut Args<'_, '_>) -> Operand {
    let count = |args: &mut Args<'_, '_>| {
        let data = counted(&matrix_at(args, 0)?)?;
        let bins = counted(&matrix_at(args, 1)?)?;
        let mut order: Vec<usize> = (0..bins.len()).collect();
        order.sort_by(|&a, &b| bins[a].total_cmp(&bins[b]));
        let mut found = vec![0.0; bins.len() + 1];
        let mut counted_before = 0;
        for &bin in &order {
            let up_to = data.iter().filter(|&&d| d <= bins[bin]).count();
            found[bin] = count_float(up_to - counted_before);
            counted_before = up_to;
        }
        found[bins.len()] = count_float(data.len() - counted_before);
        Ok(numbers_matrix(found.len(), 1, found))
    };
    finished(count(args))
}

fn modes(args: &mut Args<'_, '_>) -> Operand {
    let ats: Vec<usize> = (0..args.len()).collect();
    let found = gather(args, &ats, Mode::Strict).and_then(|numbers| {
        let mut distinct: Vec<(f64, usize)> = Vec::new();
        for n in numbers {
            match distinct.iter_mut().find(|(seen, _)| same(*seen, n)) {
                Some((_, times)) => *times += 1,
                None => distinct.push((n, 1)),
            }
        }
        let top = distinct.iter().map(|&(_, times)| times).max().unwrap_or(0);
        if top < 2 {
            return Err(ErrorKind::Value);
        }
        let values: Vec<f64> = distinct
            .into_iter()
            .filter(|&(_, times)| times == top)
            .map(|(n, _)| n)
            .collect();
        Ok(numbers_matrix(values.len(), 1, values))
    });
    finished(found)
}

/// The known data of a regression: the dependent values and one list of values for each
/// independent variable.
struct Data {
    y: Vec<f64>,
    x: Vec<Vec<f64>>,
    /// Whether the observations run along the columns, which makes the variables rows.
    by_rows: bool,
}

fn numbers_of(matrix: &Matrix) -> Result<Vec<f64>, ErrorKind> {
    matrix.values.iter().map(data_number).collect()
}

/// The known values of a regression, from the arguments `0` and `1`.
fn known(args: &mut Args<'_, '_>) -> Result<Data, ErrorKind> {
    let y = matrix_at(args, 0)?;
    let n = y.values.len();
    if y.rows != 1 && y.columns != 1 {
        return Err(invalid());
    }
    let by_rows = y.rows == 1 && n > 1;
    let y = numbers_of(&y)?;
    if args.len() < 2 || args.missing[1] {
        let x = (1..=n).map(count_float).collect();
        return Ok(Data {
            y,
            x: vec![x],
            by_rows,
        });
    }
    let x = matrix_at(args, 1)?;
    let variables = if by_rows && x.columns == n {
        (0..x.rows)
            .map(|r| (0..n).map(|c| data_number(x.at(r, c))).collect())
            .collect::<Result<_, _>>()?
    } else if !by_rows && x.rows == n {
        (0..x.columns)
            .map(|c| (0..n).map(|r| data_number(x.at(r, c))).collect())
            .collect::<Result<_, _>>()?
    } else {
        return Err(invalid());
    };
    Ok(Data {
        y,
        x: variables,
        by_rows,
    })
}

/// A sum that carries the error of each addition to the next, as `LibreOffice` adds the sums of a
/// regression of one variable with an intercept.
fn compensated(values: impl Iterator<Item = f64>) -> f64 {
    let (mut total, mut carried) = (0.0_f64, 0.0_f64);
    for value in values {
        let next = total + value;
        carried += if total.abs() >= value.abs() {
            (total - next) + value
        } else {
            (value - next) + total
        };
        total = next;
    }
    total + carried
}

/// What `LibreOffice` calculates apart for a regression of one variable with an intercept, with
/// the sums of the deviations from the means added with compensation.
struct Line {
    /// The sum of the squares of the deviations of the variable.
    sxx: f64,
    /// The sum of squares that the line explains.
    explained: f64,
    /// The sum of the squares of the residuals, which is zero for the line through two points.
    residual: f64,
}

/// The least squares solution of a regression.
struct Solution {
    /// The sums of a regression of one variable with an intercept.
    line: Option<Line>,
    /// The coefficient of each variable.
    slopes: Vec<f64>,
    intercept: f64,
    /// The diagonal of the inverse of the matrix of products of the variables, which is centered
    /// when the regression has an intercept.
    inverse: Vec<Vec<f64>>,
    /// The mean of each variable and of the dependent values, with an intercept.
    means: Vec<f64>,
}

fn mean_of(values: &[f64]) -> f64 {
    values.iter().sum::<f64>() / count_float(values.len())
}

/// The regression of `y` on one variable with an intercept, from the sums of the deviations from
/// the means, all of them added with compensation.
fn line_through(x: &[f64], y: &[f64]) -> Result<Solution, ErrorKind> {
    let n = count_float(y.len());
    let (mean_x, mean_y) = (
        compensated(x.iter().copied()) / n,
        compensated(y.iter().copied()) / n,
    );
    let deviations_x: Vec<f64> = x.iter().map(|v| v - mean_x).collect();
    let deviations_y: Vec<f64> = y.iter().map(|v| v - mean_y).collect();
    let sxx = compensated(deviations_x.iter().map(|v| v * v));
    if sxx == 0.0 {
        return Err(ErrorKind::Value);
    }
    let sxy = compensated(deviations_x.iter().zip(&deviations_y).map(|(a, b)| a * b));
    let slope = sxy / sxx;
    let residual = if y.len() > 2 {
        compensated(deviations_x.iter().zip(&deviations_y).map(|(a, b)| {
            let left = b - slope * a;
            left * left
        }))
    } else {
        0.0
    };
    Ok(Solution {
        line: Some(Line {
            sxx,
            explained: slope * slope * sxx,
            residual,
        }),
        intercept: mean_y - slope * mean_x,
        slopes: vec![slope],
        inverse: vec![vec![1.0 / sxx]],
        means: vec![mean_x],
    })
}

/// Solves the regression of `y` on `x`, with an intercept when `constant`.
fn solve(x: &[Vec<f64>], y: &[f64], constant: bool) -> Result<Solution, ErrorKind> {
    let n = y.len();
    if let (true, [column]) = (constant, x) {
        return line_through(column, y);
    }
    let means: Vec<f64> = if constant {
        x.iter().map(|column| mean_of(column)).collect()
    } else {
        vec![0.0; x.len()]
    };
    let my = if constant { mean_of(y) } else { 0.0 };
    let columns: Vec<Vec<f64>> = x
        .iter()
        .zip(&means)
        .map(|(column, m)| column.iter().map(|v| v - m).collect())
        .collect();
    let target: Vec<f64> = y.iter().map(|v| v - my).collect();
    let (slopes, inverse) = if columns.len() == 1 {
        let column = &columns[0];
        let sxx = column.iter().fold(0.0, |sum, v| v.mul_add(*v, sum));
        if sxx == 0.0 {
            return Err(ErrorKind::Value);
        }
        let sxy = column
            .iter()
            .zip(&target)
            .fold(0.0, |sum, (a, b)| a.mul_add(*b, sum));
        (vec![sxy / sxx], vec![vec![1.0 / sxx]])
    } else {
        householder(&columns, &target, n)?
    };
    let shift: f64 = slopes.iter().zip(&means).map(|(b, m)| b * m).sum();
    Ok(Solution {
        line: None,
        intercept: if constant { my - shift } else { 0.0 },
        slopes,
        inverse,
        means,
    })
}

/// The upper triangle of the QR decomposition of some columns.
struct Triangle {
    diagonal: Vec<f64>,
    /// The columns that the reflections left, whose entries above the diagonal are the triangle.
    columns: Vec<Vec<f64>>,
}

impl Triangle {
    fn at(&self, row: usize, column: usize) -> f64 {
        if row == column {
            self.diagonal[row]
        } else {
            self.columns[column][row]
        }
    }
}

/// Reflects the columns, and `target` with them, so that the columns are an upper triangle.
fn reflect(columns: &[Vec<f64>], target: &mut [f64]) -> Result<Triangle, ErrorKind> {
    let mut work: Vec<Vec<f64>> = columns.to_vec();
    let mut diagonal = vec![0.0; columns.len()];
    for step in 0..columns.len() {
        let norm = work[step][step..]
            .iter()
            .map(|value| value * value)
            .sum::<f64>()
            .sqrt();
        if norm == 0.0 {
            return Err(ErrorKind::Value);
        }
        let alpha = if work[step][step] > 0.0 { -norm } else { norm };
        let mut direction: Vec<f64> = work[step][step..].to_vec();
        direction[0] -= alpha;
        let scale: f64 = direction.iter().map(|value| value * value).sum();
        diagonal[step] = alpha;
        if scale != 0.0 {
            let apply = |entries: &mut [f64]| {
                let dot: f64 = direction.iter().zip(&*entries).map(|(d, e)| d * e).sum();
                for (entry, d) in entries.iter_mut().zip(&direction) {
                    *entry -= 2.0 * dot / scale * d;
                }
            };
            for column in work.iter_mut().skip(step + 1) {
                apply(&mut column[step..]);
            }
            apply(&mut target[step..]);
        }
    }
    Ok(Triangle {
        diagonal,
        columns: work,
    })
}

/// The slopes and the inverse of the matrix of products of the columns, by the QR decomposition of
/// the columns with Householder reflections.
fn householder(
    columns: &[Vec<f64>],
    target: &[f64],
    observations: usize,
) -> Result<(Vec<f64>, Vec<Vec<f64>>), ErrorKind> {
    let count = columns.len();
    if observations < count {
        return Err(invalid());
    }
    let mut rotated = target.to_vec();
    let triangle = reflect(columns, &mut rotated)?;
    let mut slopes = vec![0.0; count];
    for row in (0..count).rev() {
        let tail =
            compensated((row + 1..count).map(|later| triangle.at(row, later) * slopes[later]));
        slopes[row] = (rotated[row] - tail) / triangle.at(row, row);
    }
    // The inverse of the triangle by columns, then its product with its transpose.
    let inverted: Vec<Vec<f64>> = (0..count)
        .map(|column| {
            let mut entries = vec![0.0; count];
            for row in (0..=column).rev() {
                let unit = f64::from(u8::from(row == column));
                let tail: f64 = (row + 1..=column)
                    .map(|later| triangle.at(row, later) * entries[later])
                    .sum();
                entries[row] = (unit - tail) / triangle.at(row, row);
            }
            entries
        })
        .collect();
    let inverse = (0..count)
        .map(|first| {
            (0..count)
                .map(|second| {
                    compensated(
                        (first.max(second)..count)
                            .map(|at| inverted[at][first] * inverted[at][second]),
                    )
                })
                .collect()
        })
        .collect();
    Ok((slopes, inverse))
}

/// The fitted value of a solution at the point `point`.
fn fitted(solution: &Solution, point: &[f64]) -> f64 {
    solution
        .slopes
        .iter()
        .zip(point)
        .fold(solution.intercept, |sum, (b, v)| b.mul_add(*v, sum))
}

/// What a regression calculates from its arguments: the data, whether the dependent values are
/// logarithms, and whether the intercept is fitted.
struct Fit {
    data: Data,
    solution: Solution,
    constant: bool,
}

/// Fits the known data of the arguments `0` and `1`, with the option at `constant_at`.
fn fit(args: &mut Args<'_, '_>, exponential: bool, constant_at: usize) -> Result<Fit, ErrorKind> {
    let mut data = known(args)?;
    let constant = flag_at(args, constant_at, true)?;
    if exponential {
        if data.y.iter().any(|&v| v <= 0.0) {
            return Err(invalid());
        }
        data.y = data.y.iter().map(|v| fmath::ln(*v)).collect();
    }
    if data.y.len() < 2 {
        return Err(too_few());
    }
    if data.y.len() < data.x.len() + usize::from(constant) {
        return Err(invalid());
    }
    let solution = solve(&data.x, &data.y, constant)?;
    Ok(Fit {
        data,
        solution,
        constant,
    })
}

/// A flag argument; a text is false.
fn flag_at(args: &mut Args<'_, '_>, at: usize, default: bool) -> Result<bool, ErrorKind> {
    if at >= args.len() || args.missing[at] {
        return Ok(default);
    }
    match args.scalar(at) {
        Value::Text(_) => Ok(false),
        other => number_of(&other).map(|n| n != 0.0),
    }
}

fn forecast(args: &mut Args<'_, '_>, exponential: bool) -> Operand {
    let predict = |args: &mut Args<'_, '_>| {
        let fit = fit(args, exponential, 3)?;
        let single = fit.data.x.len() == 1;
        let points = if args.len() > 2 && !args.missing[2] {
            matrix_at(args, 2)?
        } else {
            let shape = if fit.data.by_rows {
                (1, fit.data.y.len())
            } else {
                (fit.data.y.len(), 1)
            };
            let values = fit.data.x[0].iter().map(|&v| Value::Number(v)).collect();
            if single {
                Matrix::new(shape.0, shape.1, values)
            } else {
                return Ok(predictions(
                    &fit,
                    &fit.data.x.clone(),
                    fit.data.by_rows,
                    exponential,
                ));
            }
        };
        if single {
            let out = points
                .values
                .iter()
                .map(|v| data_number(v).map(|p| estimate(&fit.solution, &[p], exponential)))
                .collect::<Result<Vec<f64>, _>>()?;
            return Ok(numbers_matrix(points.rows, points.columns, out));
        }
        let k = fit.data.x.len();
        let by_rows = fit.data.by_rows;
        let (variables, count) = if by_rows {
            (points.rows, points.columns)
        } else {
            (points.columns, points.rows)
        };
        if variables != k {
            return Err(invalid());
        }
        let columns: Vec<Vec<f64>> = (0..k)
            .map(|v| {
                (0..count)
                    .map(|i| {
                        data_number(if by_rows {
                            points.at(v, i)
                        } else {
                            points.at(i, v)
                        })
                    })
                    .collect()
            })
            .collect::<Result<_, _>>()?;
        Ok(predictions(&fit, &columns, by_rows, exponential))
    };
    finished(predict(args))
}

/// The value a regression gives at `point`; an exponential one is the exponential of the line,
/// added without fusing the products.
fn estimate(solution: &Solution, point: &[f64], exponential: bool) -> f64 {
    if exponential {
        let line = solution
            .slopes
            .iter()
            .zip(point)
            .fold(solution.intercept, |sum, (b, v)| sum + b * v);
        fmath::exp(line)
    } else {
        fitted(solution, point)
    }
}

/// The fitted values at the points `columns`, one list for each variable.
fn predictions(fit: &Fit, columns: &[Vec<f64>], by_rows: bool, exponential: bool) -> Operand {
    let count = columns.first().map_or(0, Vec::len);
    let out: Vec<f64> = (0..count)
        .map(|i| {
            let point: Vec<f64> = columns.iter().map(|c| c[i]).collect();
            estimate(&fit.solution, &point, exponential)
        })
        .collect();
    if by_rows {
        numbers_matrix(1, count, out)
    } else {
        numbers_matrix(count, 1, out)
    }
}

fn regression(args: &mut Args<'_, '_>, exponential: bool) -> Operand {
    let line = |args: &mut Args<'_, '_>| {
        let fit = fit(args, exponential, 2)?;
        let statistics = flag_at(args, 3, false)?;
        Ok(layout(&fit, statistics, exponential))
    };
    finished(line(args))
}

/// The sum of squares that a regression explains and the one it leaves, with `df` degrees of
/// freedom.
fn sums_of_squares(fit: &Fit, df: usize) -> (f64, f64) {
    if let Some(line) = &fit.solution.line {
        return (line.explained, if df == 0 { 0.0 } else { line.residual });
    }
    let y = &fit.data.y;
    let estimate: Vec<f64> = (0..y.len())
        .map(|i| {
            fitted(
                &fit.solution,
                &fit.data.x.iter().map(|c| c[i]).collect::<Vec<_>>(),
            )
        })
        .collect();
    let centre = if fit.constant { mean_of(y) } else { 0.0 };
    let ssreg = estimate
        .iter()
        .fold(0.0, |sum, e| (e - centre).mul_add(e - centre, sum));
    let ssresid = if df == 0 {
        0.0
    } else {
        y.iter()
            .zip(&estimate)
            .fold(0.0, |sum, (a, b)| (a - b).mul_add(a - b, sum))
    };
    (ssreg, ssresid)
}

/// The rows a regression gives: the coefficients and, when asked for, their statistics.
fn layout(fit: &Fit, statistics: bool, exponential: bool) -> Operand {
    let k = fit.data.x.len();
    let width = k + 1;
    let Solution {
        slopes, intercept, ..
    } = &fit.solution;
    let mut coefficients: Vec<f64> = slopes.iter().rev().copied().collect();
    coefficients.push(*intercept);
    let given: Vec<Value> = coefficients
        .iter()
        .enumerate()
        .map(|(i, &b)| {
            let unfitted = !fit.constant && i == k;
            Value::Number(if exponential {
                if unfitted { 1.0 } else { fmath::exp(b) }
            } else {
                b
            })
        })
        .collect();
    if !statistics {
        return Matrix::new(1, width, given).into_operand();
    }
    let n = fit.data.y.len();
    let df = n - k - usize::from(fit.constant);
    let (ssreg, ssresid) = sums_of_squares(fit, df);
    let sey = if df > 0 {
        (ssresid / count_float(df)).sqrt()
    } else {
        0.0
    };
    let missing = || Value::Error(ErrorKind::Na);
    let mut errors: Vec<Value> = (0..k)
        .rev()
        .map(|j| {
            Value::Number(match &fit.solution.line {
                Some(line) => sey / line.sxx.sqrt(),
                None => sey * fit.solution.inverse[j][j].sqrt(),
            })
        })
        .collect();
    errors.push(
        if let (true, Some(line)) = (fit.constant, &fit.solution.line) {
            let mean = fit.solution.means[0];
            Value::Number(sey * (1.0 / count_float(n) + mean * mean / line.sxx).sqrt())
        } else if fit.constant {
            let n_float = count_float(n);
            let cross: f64 = (0..k)
                .flat_map(|i| (0..k).map(move |j| (i, j)))
                .map(|(i, j)| {
                    fit.solution.means[i] * fit.solution.means[j] * fit.solution.inverse[i][j]
                })
                .sum();
            Value::Number(sey * (1.0 / n_float + cross).sqrt())
        } else {
            missing()
        },
    );
    let f = if ssresid > 0.0 && df > 0 {
        Value::Number(ssreg / count_float(k) / (ssresid / count_float(df)))
    } else {
        missing()
    };
    let mut values = given;
    values.extend(errors);
    let mut tail = |first: Value, second: Value| {
        values.push(first);
        values.push(second);
        values.extend((2..width).map(|_| missing()));
    };
    let determination = if ssreg + ssresid == 0.0 {
        1.0
    } else {
        ssreg / (ssreg + ssresid)
    };
    tail(Value::Number(determination), Value::Number(sey));
    tail(f, Value::Number(count_float(df)));
    tail(Value::Number(ssreg), Value::Number(ssresid));
    Matrix::new(5, width, values).into_operand()
}
