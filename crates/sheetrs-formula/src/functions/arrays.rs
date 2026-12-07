//! The functions of the catalog that cut, join, sort and reshape rectangles.

use std::cmp::Ordering;

use sheetrs_core::{ErrorKind, Value};

use super::matrix::{Matrix, matrix_at, strict};
use super::{Args, MANY, Operand, Run, error, text};
use crate::eval::{same, text_of};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "CHOOSECOLS" => (2, MANY, |a| pick(a, true)),
        "CHOOSEROWS" => (2, MANY, |a| pick(a, false)),
        "DROP" => (2, 3, drop),
        "TAKE" => (2, 3, take),
        "EXPAND" => (2, 4, expand),
        "HSTACK" => (1, MANY, |a| stack(a, true)),
        "VSTACK" => (1, MANY, |a| stack(a, false)),
        "TOCOL" => (1, 3, |a| flatten(a, true)),
        "TOROW" => (1, 3, |a| flatten(a, false)),
        "WRAPCOLS" => (2, 3, |a| wrap(a, true)),
        "WRAPROWS" => (2, 3, |a| wrap(a, false)),
        "SORT" => (1, 4, sort),
        "SORTBY" => (2, MANY, sort_by),
        "FILTER" => (2, 3, filter),
        "TEXTSPLIT" => (1, 6, split),
        _ => return None,
    })
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    find(name).is_some()
}

/// The error of an argument that these functions do not take.
fn bad() -> ErrorKind {
    ErrorKind::Other(super::EXTRA_ARGUMENT_IN_PAIR.into())
}

fn invalid() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

fn missing() -> Value {
    Value::Error(ErrorKind::Na)
}

/// Calculates `build` with the arguments read as the arrays they stand for, and its error as the
/// result of the call.
fn run(
    args: &mut Args<'_, '_>,
    build: impl Fn(&mut Args<'_, '_>) -> Result<Operand, ErrorKind>,
) -> Operand {
    let before = std::mem::replace(&mut args.frame.array, true);
    let result = build(args);
    args.frame.array = before;
    result.unwrap_or_else(error)
}

/// A rectangle, which a single value is not.
fn rectangle(args: &mut Args<'_, '_>, at: usize) -> Result<Matrix, ErrorKind> {
    match args.operand(at) {
        Operand::Scalar(Value::Error(kind)) => return Err(kind),
        Operand::Scalar(_) => return Err(bad()),
        _ => {}
    }
    matrix_at(args, at)
}

/// A whole number argument, cut towards zero; `default` when it is left out.
fn whole_at(args: &mut Args<'_, '_>, at: usize, default: f64) -> Result<f64, ErrorKind> {
    if at < args.len() && !args.missing[at] {
        Ok(args.number(at)?.trunc())
    } else {
        Ok(default)
    }
}

fn flag_at(args: &mut Args<'_, '_>, at: usize) -> Result<bool, ErrorKind> {
    Ok(whole_at(args, at, 0.0)? != 0.0)
}

fn rows_of(matrix: &Matrix) -> Vec<Vec<Value>> {
    (0..matrix.rows)
        .map(|row| {
            (0..matrix.columns)
                .map(|c| matrix.at(row, c).clone())
                .collect()
        })
        .collect()
}

fn from_rows(rows: &[Vec<Value>]) -> Operand {
    let columns = rows.first().map_or(0, Vec::len);
    Matrix::new(
        rows.len(),
        columns,
        rows.iter().flatten().cloned().collect(),
    )
    .into_operand()
}

fn pick(args: &mut Args<'_, '_>, columns: bool) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let source = matrix_at(args, 0)?;
        let size = if columns { source.columns } else { source.rows };
        let mut picks = Vec::new();
        for at in 1..args.len() {
            for value in matrix_at(args, at)?.values {
                let n = strict(&value)?.trunc();
                let limit = f64::from(u32::try_from(size).unwrap_or(u32::MAX));
                let position = if (1.0..=limit).contains(&n) {
                    n - 1.0
                } else if (-limit..=-1.0).contains(&n) {
                    limit + n
                } else {
                    return Err(bad());
                };
                picks.push(super::whole(position));
            }
        }
        let rows = rows_of(&source);
        Ok(if columns {
            from_rows(
                &rows
                    .iter()
                    .map(|row| picks.iter().map(|c| row[*c].clone()).collect())
                    .collect::<Vec<_>>(),
            )
        } else {
            from_rows(&picks.iter().map(|r| rows[*r].clone()).collect::<Vec<_>>())
        })
    };
    run(args, build)
}

/// The range of `size` items that `count` keeps (`take`) or leaves (`!take`); a negative count
/// counts from the end.
fn span(size: usize, count: f64, take: bool) -> Option<std::ops::Range<usize>> {
    let amount = super::whole(count.abs());
    if take {
        if amount == 0 {
            return None;
        }
        let amount = amount.min(size);
        Some(if count > 0.0 {
            0..amount
        } else {
            size - amount..size
        })
    } else {
        if amount >= size {
            return None;
        }
        Some(if count >= 0.0 {
            amount..size
        } else {
            0..size - amount
        })
    }
}

fn cut(args: &mut Args<'_, '_>, take: bool) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let source = matrix_at(args, 0)?;
        let given = |args: &mut Args<'_, '_>, at: usize| {
            if at < args.len() && !args.missing[at] {
                Ok::<_, ErrorKind>(Some(args.number(at)?.trunc()))
            } else {
                Ok(None)
            }
        };
        let (rows, columns) = (given(args, 1)?, given(args, 2)?);
        let choose =
            |count: Option<f64>, size: usize| -> Result<std::ops::Range<usize>, ErrorKind> {
                match count {
                    None => Ok(0..size),
                    Some(count) => span(size, count, take)
                        .ok_or_else(|| if take { ErrorKind::Na } else { invalid() }),
                }
            };
        let (rows, columns) = (choose(rows, source.rows)?, choose(columns, source.columns)?);
        let kept: Vec<Vec<Value>> = rows_of(&source)[rows]
            .iter()
            .map(|row| row[columns.clone()].to_vec())
            .collect();
        Ok(from_rows(&kept))
    };
    run(args, build)
}

fn drop(args: &mut Args<'_, '_>) -> Operand {
    cut(args, false)
}

fn take(args: &mut Args<'_, '_>) -> Operand {
    cut(args, true)
}

fn expand(args: &mut Args<'_, '_>) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let source = matrix_at(args, 0)?;
        let rows = whole_at(args, 1, f64::from(u32::try_from(source.rows).unwrap_or(0)))?;
        let columns = whole_at(
            args,
            2,
            f64::from(u32::try_from(source.columns).unwrap_or(0)),
        )?;
        let (rows, columns) = (super::whole(rows), super::whole(columns));
        if rows < source.rows
            || columns < source.columns
            || rows
                .checked_mul(columns)
                .is_none_or(|cells| cells > super::MAX_FORMULA_ARRAY_CELLS)
        {
            return Err(invalid());
        }
        let pad = if args.len() > 3 && !args.missing[3] {
            args.site.scalar(args.operand(3))
        } else {
            missing()
        };
        let mut values = Vec::with_capacity(rows * columns);
        for row in 0..rows {
            for column in 0..columns {
                values.push(if row < source.rows && column < source.columns {
                    source.at(row, column).clone()
                } else {
                    pad.clone()
                });
            }
        }
        Ok(Matrix::new(rows, columns, values).into_operand())
    };
    run(args, build)
}

fn stack(args: &mut Args<'_, '_>, horizontally: bool) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let mut parts = Vec::new();
        for at in 0..args.len() {
            parts.push(matrix_at(args, at)?);
        }
        let (rows, columns) = if horizontally {
            (
                parts.iter().map(|m| m.rows).max().unwrap_or(0),
                parts.iter().map(|m| m.columns).sum(),
            )
        } else {
            (
                parts.iter().map(|m| m.rows).sum(),
                parts.iter().map(|m| m.columns).max().unwrap_or(0),
            )
        };
        if rows
            .checked_mul(columns)
            .is_none_or(|cells| cells > super::MAX_FORMULA_ARRAY_CELLS)
        {
            return Err(invalid());
        }
        let mut grid = vec![vec![missing(); columns]; rows];
        let mut offset = 0;
        for part in &parts {
            for row in 0..part.rows {
                for column in 0..part.columns {
                    let (r, c) = if horizontally {
                        (row, offset + column)
                    } else {
                        (offset + row, column)
                    };
                    grid[r][c] = part.at(row, column).clone();
                }
            }
            offset += if horizontally {
                part.columns
            } else {
                part.rows
            };
        }
        Ok(from_rows(&grid))
    };
    run(args, build)
}

fn flatten(args: &mut Args<'_, '_>, to_column: bool) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let source = rectangle(args, 0)?;
        let ignore = whole_at(args, 1, 0.0)?;
        if !(0.0..=3.0).contains(&ignore) {
            return Err(bad());
        }
        let ignore = super::whole(ignore);
        let by_column = flag_at(args, 2)?;
        let mut values = Vec::new();
        let order: Vec<(usize, usize)> = if by_column {
            (0..source.columns)
                .flat_map(|c| (0..source.rows).map(move |r| (r, c)))
                .collect()
        } else {
            (0..source.rows)
                .flat_map(|r| (0..source.columns).map(move |c| (r, c)))
                .collect()
        };
        for (row, column) in order {
            let value = source.at(row, column);
            let skip_blank = matches!(ignore, 1 | 3) && matches!(value, Value::Empty);
            let skip_error = ignore >= 2 && matches!(value, Value::Error(_));
            if !skip_blank && !skip_error {
                values.push(value.clone());
            }
        }
        let count = values.len();
        Ok(if to_column {
            Matrix::new(count, 1, values)
        } else {
            Matrix::new(1, count, values)
        }
        .into_operand())
    };
    run(args, build)
}

fn wrap(args: &mut Args<'_, '_>, by_columns: bool) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let source = rectangle(args, 0)?;
        let size = whole_at(args, 1, 1.0)?;
        if size < 1.0 {
            return Err(bad());
        }
        if source.rows != 1 && source.columns != 1 {
            return Err(invalid());
        }
        let pad = if args.len() > 2 && !args.missing[2] {
            args.site.scalar(args.operand(2))
        } else {
            missing()
        };
        let size = super::whole(size).min(source.values.len());
        let lines = source.values.len().div_ceil(size);
        let cell = |line: usize, offset: usize| {
            source
                .values
                .get(line * size + offset)
                .cloned()
                .unwrap_or_else(|| pad.clone())
        };
        let mut grid = Vec::new();
        if by_columns {
            for offset in 0..size {
                grid.push(
                    (0..lines)
                        .map(|line| cell(line, offset))
                        .collect::<Vec<_>>(),
                );
            }
        } else {
            for line in 0..lines {
                grid.push((0..size).map(|offset| cell(line, offset)).collect());
            }
        }
        Ok(from_rows(&grid))
    };
    run(args, build)
}

/// How the values of a sort compare: numbers, then texts without regard to case, then errors, and
/// the empty cells last.
fn compare(first: &Value, second: &Value) -> Ordering {
    let rank = |value: &Value| match value {
        Value::Number(_) | Value::Bool(_) | Value::EmptyResult => 0,
        Value::Text(_) => 1,
        Value::Error(_) => 2,
        Value::Empty => 3,
    };
    let number = |value: &Value| match value {
        Value::Number(n) => *n,
        Value::Bool(flag) => f64::from(u8::from(*flag)),
        _ => 0.0,
    };
    rank(first)
        .cmp(&rank(second))
        .then_with(|| match (first, second) {
            (Value::Text(a), Value::Text(b)) => crate::collation::compare(a, b, false),
            _ => number(first).total_cmp(&number(second)),
        })
}

/// The order, `1` or `-1`.
fn direction(args: &mut Args<'_, '_>, at: usize) -> Result<Ordering, ErrorKind> {
    let way = whole_at(args, at, 1.0)?;
    if same(way, 1.0) {
        Ok(Ordering::Less)
    } else if same(way, -1.0) {
        Ok(Ordering::Greater)
    } else {
        Err(bad())
    }
}

/// The lines of `rows` sorted by the keys, each a list of values for the lines with an order.
fn sorted_lines(lines: &[Vec<Value>], keys: &[(Vec<Value>, Ordering)]) -> Vec<Vec<Value>> {
    let mut order: Vec<usize> = (0..lines.len()).collect();
    order.sort_by(|&a, &b| {
        keys.iter()
            .map(|(values, way)| {
                let ordering = compare(&values[a], &values[b]);
                if *way == Ordering::Greater {
                    ordering.reverse()
                } else {
                    ordering
                }
            })
            .find(|ordering| *ordering != Ordering::Equal)
            .unwrap_or(Ordering::Equal)
    });
    order.into_iter().map(|at| lines[at].clone()).collect()
}

fn transposed(rows: &[Vec<Value>]) -> Vec<Vec<Value>> {
    let columns = rows.first().map_or(0, Vec::len);
    (0..columns)
        .map(|c| rows.iter().map(|row| row[c].clone()).collect())
        .collect()
}

fn sort(args: &mut Args<'_, '_>) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let source = rectangle(args, 0)?;
        let index = whole_at(args, 1, 1.0)?;
        let way = direction(args, 2)?;
        let by_column = flag_at(args, 3)?;
        let lines = if by_column {
            transposed(&rows_of(&source))
        } else {
            rows_of(&source)
        };
        let width = if by_column {
            source.rows
        } else {
            source.columns
        };
        if index < 1.0 || super::whole(index) > width {
            return Err(bad());
        }
        let key: Vec<Value> = lines
            .iter()
            .map(|line| line[super::whole(index) - 1].clone())
            .collect();
        let done = sorted_lines(&lines, &[(key, way)]);
        Ok(from_rows(&if by_column { transposed(&done) } else { done }))
    };
    run(args, build)
}

fn sort_by(args: &mut Args<'_, '_>) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let source = matrix_at(args, 0)?;
        let mut specs: Vec<(Matrix, Ordering)> = Vec::new();
        let mut at = 1;
        while at < args.len() {
            let by = matrix_at(args, at)?;
            let (way, used) =
                if at + 1 < args.len() && matches!(args.operand(at + 1), Operand::Scalar(_)) {
                    (direction(args, at + 1)?, 2)
                } else {
                    (Ordering::Less, 1)
                };
            specs.push((by, way));
            at += used;
        }
        let by_column = specs.first().is_some_and(|(by, _)| {
            by.rows == 1 && by.columns == source.columns && source.rows == 1
        }) || specs.first().is_some_and(|(by, _)| {
            by.rows == 1
                && by.columns == source.columns
                && by.columns != 1
                && source.rows != by.values.len()
        });
        let lines = if by_column {
            transposed(&rows_of(&source))
        } else {
            rows_of(&source)
        };
        let mut keys = Vec::new();
        for (by, way) in specs {
            let fits = if by_column {
                by.rows == 1
            } else {
                by.columns == 1
            };
            if !fits || by.values.len() != lines.len() {
                return Err(bad());
            }
            keys.push((by.values, way));
        }
        let done = sorted_lines(&lines, &keys);
        Ok(from_rows(&if by_column { transposed(&done) } else { done }))
    };
    run(args, build)
}

fn filter(args: &mut Args<'_, '_>) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let source = matrix_at(args, 0)?;
        let include = matrix_at(args, 1)?;
        let by_rows = include.columns == 1 && include.rows == source.rows;
        let by_columns = include.rows == 1 && include.columns == source.columns;
        if !by_rows && !by_columns {
            return Err(bad());
        }
        let mut keep = Vec::with_capacity(include.values.len());
        for value in &include.values {
            keep.push(match value {
                Value::Number(n) => *n != 0.0,
                Value::Bool(flag) => *flag,
                Value::Empty | Value::EmptyResult => false,
                Value::Text(_) => return Err(ErrorKind::Other("Err:536".into())),
                Value::Error(kind) => return Err(kind.clone()),
            });
        }
        let lines = if by_rows {
            rows_of(&source)
        } else {
            transposed(&rows_of(&source))
        };
        let kept: Vec<Vec<Value>> = lines
            .into_iter()
            .zip(&keep)
            .filter(|(_, keep)| **keep)
            .map(|(line, _)| line)
            .collect();
        if kept.is_empty() {
            return Ok(if args.len() > 2 {
                args.operand(2)
            } else {
                error(ErrorKind::Other("Err:533".into()))
            });
        }
        Ok(from_rows(&if by_rows { kept } else { transposed(&kept) }))
    };
    run(args, build)
}

/// The delimiters of the argument `at`, as characters; the empty ones are left out.
fn delimiter_list(args: &mut Args<'_, '_>, at: usize) -> Result<Vec<Vec<char>>, ErrorKind> {
    if at >= args.len() || args.missing[at] {
        return Ok(Vec::new());
    }
    let list = matrix_at(args, at)?;
    let mut found = Vec::new();
    for value in &list.values {
        if let Value::Error(kind) = value {
            return Err(kind.clone());
        }
        let delimiter: Vec<char> = text_of(value).chars().collect();
        if !delimiter.is_empty() {
            found.push(delimiter);
        }
    }
    Ok(found)
}

fn split(args: &mut Args<'_, '_>) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let source = text(args, 0)?;
        let columns = delimiter_list(args, 1)?;
        let rows = delimiter_list(args, 2)?;
        let ignore_empty = flag_at(args, 3)?;
        let insensitive = flag_at(args, 4)?;
        let pad = if args.len() > 5 && !args.missing[5] {
            args.site.scalar(args.operand(5))
        } else {
            missing()
        };
        if source.is_empty() {
            return Err(bad());
        }
        let chars: Vec<char> = source.chars().collect();
        let fold = |c: char| {
            if insensitive {
                c.to_lowercase().next().unwrap_or(c)
            } else {
                c
            }
        };
        let hit = |at: usize, list: &[Vec<char>]| {
            list.iter()
                .find(|d| {
                    at + d.len() <= chars.len()
                        && d.iter()
                            .zip(&chars[at..])
                            .all(|(a, b)| fold(*a) == fold(*b))
                })
                .map(Vec::len)
        };
        let (mut table, mut line, mut piece) = (Vec::new(), Vec::new(), String::new());
        let mut at = 0;
        while at < chars.len() {
            if let Some(length) = hit(at, &rows) {
                line.push(std::mem::take(&mut piece));
                table.push(std::mem::take(&mut line));
                at += length;
            } else if let Some(length) = hit(at, &columns) {
                line.push(std::mem::take(&mut piece));
                at += length;
            } else {
                piece.push(chars[at]);
                at += 1;
            }
        }
        // The text after the last delimiter is a piece only when it is not empty.
        if !piece.is_empty() {
            line.push(piece);
        }
        if !line.is_empty() || table.is_empty() {
            table.push(line);
        }
        if ignore_empty {
            for line in &mut table {
                line.retain(|piece| !piece.is_empty());
            }
            table.retain(|line| !line.is_empty());
        }
        let width = table.iter().map(Vec::len).max().unwrap_or(0).max(1);
        if table
            .len()
            .checked_mul(width)
            .is_none_or(|cells| cells > super::MAX_FORMULA_ARRAY_CELLS)
        {
            return Err(bad());
        }
        let grid: Vec<Vec<Value>> = table
            .into_iter()
            .map(|line| {
                let mut cells: Vec<Value> =
                    line.into_iter().map(|p| Value::Text(p.into())).collect();
                cells.resize(width, pad.clone());
                cells
            })
            .collect();
        Ok(from_rows(&grid))
    };
    run(args, build)
}
