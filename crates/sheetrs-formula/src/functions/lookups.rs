//! The functions of the catalog that look a value up in a list.

use std::cmp::Ordering;

use sheetrs_core::{ErrorKind, Value};

use super::matrix::{Matrix, matrix_at};
use super::{Args, MANY, Operand, Run, error, wildcard_matches};
use crate::eval::{Array, grid_of, stretch};
use crate::resolve::Resolved;

/// What a function of `broadcast` calculates for the items of its arguments.
type Each<'a> = dyn Fn(&mut Args<'_, '_>, &[Value]) -> Result<Value, ErrorKind> + 'a;

/// The grids of the arguments that are rectangles, one for each argument.
type Grids = Vec<Option<crate::eval::Grid>>;

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "XLOOKUP" => (3, 6, x_lookup),
        "XMATCH" => (2, 4, x_match),
        "LOOKUP" => (2, 3, lookup),
        "CHOOSE" => (1, MANY, choose),
        _ => return None,
    })
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    matches!(name, "XLOOKUP" | "XMATCH")
}

fn bad() -> ErrorKind {
    ErrorKind::Other(super::EXTRA_ARGUMENT_IN_PAIR.into())
}

/// The order of two values: numbers and booleans, then texts without regard to case, then errors
/// and the empty cells.
fn order(first: &Value, second: &Value) -> Ordering {
    let class = |value: &Value| match value {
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
    class(first)
        .cmp(&class(second))
        .then_with(|| match (first, second) {
            (Value::Text(a), Value::Text(b)) => crate::collation::compare(a, b, false),
            // Both zeros are one number.
            _ => (number(first) + 0.0).total_cmp(&(number(second) + 0.0)),
        })
}

fn equal(first: &Value, second: &Value) -> bool {
    order(first, second) == Ordering::Equal
}

/// Where `needle` is among `list`, from the start or the end, with the match mode `0` (exactly),
/// `-1` (or the next smaller), `1` (or the next larger) or `2` (with wildcards).
fn linear(needle: &Value, list: &[Value], mode: i32, backwards: bool) -> Option<usize> {
    let positions: Vec<usize> = if backwards {
        (0..list.len()).rev().collect()
    } else {
        (0..list.len()).collect()
    };
    let hit = |value: &Value| match (mode, needle, value) {
        (2, Value::Text(pattern), Value::Text(text)) => wildcard_matches(pattern, text),
        _ => equal(needle, value),
    };
    if let Some(at) = positions.iter().copied().find(|at| hit(&list[*at])) {
        return Some(at);
    }
    let wanted = match mode {
        -1 => Ordering::Less,
        1 => Ordering::Greater,
        _ => return None,
    };
    let mut best: Option<usize> = None;
    for at in positions {
        if std::mem::discriminant(&list[at]) != std::mem::discriminant(needle)
            && !(matches!(list[at], Value::Number(_) | Value::Bool(_))
                && matches!(needle, Value::Number(_) | Value::Bool(_)))
        {
            continue;
        }
        if order(&list[at], needle) != wanted {
            continue;
        }
        let better = best.is_none_or(|current| {
            let ordering = order(&list[at], &list[current]);
            if wanted == Ordering::Less {
                ordering == Ordering::Greater
            } else {
                ordering == Ordering::Less
            }
        });
        if better {
            best = Some(at);
        }
    }
    best
}

/// The same by binary search, which the oracle does as `MATCH` does whatever the list and the
/// direction of the search are (see [`super::halve_list`]): the match modes `0` and `1` go past the
/// items over the needle, as `MATCH` of type -1 does, and `-1` the items under it, as type 1 does;
/// the mode `0` gives the position that is found even when the item there is not the needle.
fn binary(needle: &Value, list: &[Value], mode: i32) -> Option<usize> {
    if mode == 2 {
        return exact_halving(needle, list);
    }
    let ascending = mode == -1;
    super::halve_list(list.len(), |at| {
        let ordering = order(&list[at], needle);
        if ascending {
            ordering
        } else {
            ordering.reverse()
        }
    })
}

/// The position of an item equal to `needle` that a halving of the list reaches, in a list in
/// ascending order, which is how the match mode `2` searches.
fn exact_halving(needle: &Value, list: &[Value]) -> Option<usize> {
    let (mut low, mut high) = (0_usize, list.len());
    while low < high {
        let middle = low + (high - low) / 2;
        match order(&list[middle], needle) {
            Ordering::Equal => return Some(middle),
            Ordering::Less => low = middle + 1,
            Ordering::Greater => high = middle,
        }
    }
    None
}

/// The mode of an option argument, or `default` when it is left out or is not a number.
fn mode_at(args: &mut Args<'_, '_>, at: usize, default: i32) -> Result<i32, ErrorKind> {
    if at >= args.len() || args.missing[at] {
        return Ok(default);
    }
    Ok(match args.scalar(at) {
        Value::Number(n) => crate::numbers::whole(n.trunc())
            .and_then(|n| i32::try_from(n).ok())
            .unwrap_or(i32::MAX),
        Value::Bool(flag) => i32::from(flag),
        Value::Error(kind) => return Err(kind),
        _ => default,
    })
}

/// A list of values: a row or a column.
fn vector_at(args: &mut Args<'_, '_>, at: usize) -> Result<Matrix, ErrorKind> {
    let list = matrix_at(args, at)?;
    if list.rows == 1 || list.columns == 1 {
        Ok(list)
    } else {
        Err(bad())
    }
}

/// Calculates `each` for the items of the arguments at `at`, as an array where any of them is a
/// rectangle.
fn broadcast(args: &mut Args<'_, '_>, at: &[usize], each: &Each) -> Operand {
    let operands: Vec<Option<Operand>> = at
        .iter()
        .map(|&position| {
            (position < args.len() && !args.missing[position]).then(|| args.operand(position))
        })
        .collect();
    let grids: Grids = operands
        .iter()
        .map(|operand| operand.as_ref().and_then(|o| grid_of(args.site, o)))
        .collect();
    let (mut rows, mut columns) = (1, 1);
    for grid in grids.iter().flatten() {
        match (stretch(rows, grid.rows), stretch(columns, grid.columns)) {
            (Some(r), Some(c)) => (rows, columns) = (r, c),
            _ => return error(ErrorKind::Value),
        }
    }
    let singles: Vec<Value> = operands
        .iter()
        .map(|operand| {
            operand
                .as_ref()
                .map_or(Value::Empty, |o| args.site.scalar(o.clone()))
        })
        .collect();
    let mut values = Vec::with_capacity(rows * columns);
    for row in 0..rows {
        for column in 0..columns {
            let items: Vec<Value> = grids
                .iter()
                .zip(&singles)
                .map(|(grid, single)| {
                    grid.as_ref()
                        .map_or_else(|| single.clone(), |g| g.item(row, column).clone())
                })
                .collect();
            values.push(each(args, &items).unwrap_or_else(Value::Error));
        }
    }
    if values.len() == 1 {
        Operand::Scalar(values.remove(0))
    } else {
        Operand::Array(Array { columns, values })
    }
}

/// What `XLOOKUP` gives for `needle`: the row or the column of the returned values at its place,
/// as the cells of the range when they are.
fn x_lookup_item(
    args: &mut Args<'_, '_>,
    needle: &Value,
    not_found: Option<&Value>,
) -> Result<Operand, ErrorKind> {
    // An error calculated as the searched value (not the one of a cell), as the list or as the result is a
    // wrong parameter.
    if (matches!(needle, Value::Error(_)) && !matches!(args.operand(0), Operand::Area(_)))
        || [1, 2]
            .iter()
            .any(|at| matches!(args.operand(*at), Operand::Scalar(Value::Error(_))))
    {
        return Err(bad());
    }
    let look = vector_at(args, 1)?;
    let returned = matrix_at(args, 2)?;
    let match_mode = mode_at(args, 4, 0)?;
    let search_mode = mode_at(args, 5, 1)?;
    if !matches!(match_mode, -1..=2) || !matches!(search_mode, -2..=2) || search_mode == 0 {
        return Err(bad());
    }
    let by_rows = look.columns == 1;
    let fits = if by_rows {
        returned.rows == look.values.len()
    } else {
        returned.columns == look.values.len()
    };
    if !fits {
        return Err(bad());
    }
    let found = match search_mode {
        2 | -2 => binary(needle, &look.values, match_mode),
        _ => linear(needle, &look.values, match_mode, search_mode == -1),
    };
    let Some(at) = found else {
        args.frame.taken = not_found.map(|_| 3);
        return not_found
            .map(|value| Operand::Scalar(value.clone()))
            .ok_or(ErrorKind::Na);
    };
    if let Operand::Area(area) = args.operand(2)
        && area.sheets.0 == area.sheets.1
    {
        let offset = u32::try_from(at).unwrap_or(0);
        let part = if by_rows {
            Resolved {
                rows: (area.rows.0 + offset, area.rows.0 + offset),
                ..area
            }
        } else {
            Resolved {
                columns: (area.columns.0 + offset, area.columns.0 + offset),
                ..area
            }
        };
        return Ok(Operand::Area(part));
    }
    let values: Vec<Value> = if by_rows {
        (0..returned.columns)
            .map(|c| returned.at(at, c).clone())
            .collect()
    } else {
        (0..returned.rows)
            .map(|r| returned.at(r, at).clone())
            .collect()
    };
    Ok(if values.len() == 1 {
        Operand::Scalar(values.into_iter().next().unwrap_or(Value::Empty))
    } else if by_rows {
        Operand::Array(Array {
            columns: values.len(),
            values,
        })
    } else {
        Operand::Array(Array { columns: 1, values })
    })
}

fn x_lookup(args: &mut Args<'_, '_>) -> Operand {
    let before = std::mem::replace(&mut args.frame.array, true);
    let given = args.len() > 3 && !args.missing[3];
    let first = args.operand(0);
    let fallback = if given { Some(args.operand(3)) } else { None };
    let several = grid_of(args.site, &first).is_some()
        || fallback
            .as_ref()
            .is_some_and(|o| grid_of(args.site, o).is_some());
    let result = if several {
        broadcast(args, &[0, 3], &|args, items| {
            let operand = x_lookup_item(args, &items[0], given.then_some(&items[1]))?;
            Ok(args.site.scalar(operand))
        })
    } else {
        let needle = args.site.scalar(first);
        let not_found = fallback.map(|o| args.site.scalar(o));
        x_lookup_item(args, &needle, not_found.as_ref()).unwrap_or_else(error)
    };
    args.frame.array = before;
    result
}

fn x_match(args: &mut Args<'_, '_>) -> Operand {
    let before = std::mem::replace(&mut args.frame.array, true);
    let result = if let Operand::Scalar(value) = args.operand(1) {
        match value {
            Value::Error(kind) => error(kind),
            _ => error(bad()),
        }
    } else {
        broadcast(args, &[0], &|args, items| {
            // The error of a calculation as the searched value is the error of the call.
            if let Value::Error(kind) = &items[0] {
                return Err(kind.clone());
            }
            let list = vector_at(args, 1)?;
            let match_mode = mode_at(args, 2, 0)?;
            let search_mode = mode_at(args, 3, 1)?;
            if !matches!(match_mode, -1..=2) || !matches!(search_mode, -2..=2) || search_mode == 0 {
                return Err(bad());
            }
            let found = match search_mode {
                2 | -2 => binary(&items[0], &list.values, match_mode),
                _ => linear(&items[0], &list.values, match_mode, search_mode == -1),
            };
            found
                .map(|at| Value::Number(f64::from(u32::try_from(at + 1).unwrap_or(u32::MAX))))
                .ok_or(ErrorKind::Na)
        })
    };
    args.frame.array = before;
    result
}

/// `LOOKUP` of one searched value, `items[0]`.
fn lookup_item(args: &mut Args<'_, '_>, items: &[Value]) -> Result<Value, ErrorKind> {
    let table = matrix_at(args, 1)?;
    // The oracle reads the vector before the searched value, and a cell that is an error in
    // either is the error of the call.
    match table.values.as_slice() {
        [Value::Error(kind)] => return Err(kind.clone()),
        [Value::Empty] => return Err(ErrorKind::Na),
        _ => {}
    }
    if let Value::Error(kind) = &items[0] {
        // The error of a cell or of a calculation is the error of the call; one written in the call is a
        // wrong parameter, which the compilation of the formula gives.
        return Err(kind.clone());
    }
    let (searched, returned): (Vec<Value>, Option<Vec<Value>>) = if args.len() > 2 {
        let results = matrix_at(args, 2)?;
        let searched = if table.rows >= table.columns && table.columns > 1 {
            (0..table.rows).map(|r| table.at(r, 0).clone()).collect()
        } else if table.rows == 1 || table.columns == 1 {
            table.values.clone()
        } else {
            (0..table.columns).map(|c| table.at(0, c).clone()).collect()
        };
        (searched, Some(results.values))
    } else if table.rows == 1 || table.columns == 1 {
        (table.values.clone(), None)
    } else if table.rows > table.columns {
        (
            (0..table.rows).map(|r| table.at(r, 0).clone()).collect(),
            Some(
                (0..table.rows)
                    .map(|r| table.at(r, table.columns - 1).clone())
                    .collect(),
            ),
        )
    } else {
        (
            (0..table.columns).map(|c| table.at(0, c).clone()).collect(),
            Some(
                (0..table.columns)
                    .map(|c| table.at(table.rows - 1, c).clone())
                    .collect(),
            ),
        )
    };
    // The position is the one of the binary search that `MATCH` makes with its type 1, which a list that is
    // not in order or that mixes numbers and texts gives as the oracle does.
    // A row of cells is read from its start and stops at an equal cell, as `MATCH` does; any other list
    // goes past the cells equal to the searched value.
    let row_of_cells = matches!(args.operand(1), Operand::Area(area)
        if area.rows.0 == area.rows.1 && area.columns.0 != area.columns.1);
    let line = match super::lookup_line(args, 1) {
        Some(line) if row_of_cells => line,
        _ => super::Line::Values(searched.clone()),
    };
    let at = super::sorted_match(args.site, &line, &items[0], true, !row_of_cells)
        .ok_or(ErrorKind::Na)?;
    let list = returned.as_ref().unwrap_or(&searched);
    // A result vector that is a range and is shorter than the one searched gives an empty cell where the position
    // goes past its end; a value or an array written in the call gives `#N/A`.
    match list.get(at) {
        Some(value) => Ok(value.clone()),
        None if args.len() > 2 && matches!(args.operand(2), Operand::Area(_)) => {
            Ok(Value::EmptyResult)
        }
        None => Err(ErrorKind::Na),
    }
}

fn lookup(args: &mut Args<'_, '_>) -> Operand {
    let before = std::mem::replace(&mut args.frame.array, true);
    // A range written as the searched value is read where it meets the cell of the formula, unless the formula
    // is an array formula.
    let first = args.operand(0);
    let result = if !before && matches!(first, Operand::Area(_)) {
        let item = args.site.scalar(first);
        Operand::Scalar(lookup_item(args, &[item]).unwrap_or_else(Value::Error))
    } else {
        broadcast(args, &[0], &lookup_item)
    };
    args.frame.array = before;
    result
}

/// The place of the option that a value as the index of `CHOOSE` picks among `count`.
fn chosen(value: &Value, count: usize) -> Result<usize, ErrorKind> {
    let n = match value {
        Value::Error(kind) => return Err(kind.clone()),
        other => crate::eval::number_of(other)?.trunc(),
    };
    if n < 1.0 || n > f64::from(u32::try_from(count).unwrap_or(u32::MAX)) {
        return Err(ErrorKind::Other(super::INVALID_ARGUMENT.into()));
    }
    Ok(super::whole(n))
}

fn choose(args: &mut Args<'_, '_>) -> Operand {
    let index = args.operand(0);
    let count = args.len() - 1;
    // A range written as the index is read where it meets the cell of the formula, unless the formula is an array
    // formula.
    let by_items = args.frame.array || !matches!(index, Operand::Area(_));
    let Some(grid) = grid_of(args.site, &index).filter(|_| by_items) else {
        // One index picks one option, which is the argument itself, a reference included.
        let at = match chosen(&args.site.scalar(index), count) {
            Ok(at) => at,
            Err(kind) => return error(kind),
        };
        return if args.missing[at] {
            Operand::Scalar(Value::Number(0.0))
        } else {
            args.take(at)
        };
    };
    // The options as they are read once: an operand and, when it is a rectangle, its items.
    let options: Vec<Option<(Operand, Option<crate::eval::Grid>)>> = (1..=count)
        .map(|at| {
            (!args.missing[at]).then(|| {
                let operand = args.operand(at);
                let grid = grid_of(args.site, &operand);
                (operand, grid)
            })
        })
        .collect();
    // The result is as large as the index and the options that are rectangles meet: a single row or column
    // stretches to the other, and two that differ are cut to the smaller.
    let meet = |a: usize, b: usize| {
        if a == 1 {
            b
        } else if b == 1 {
            a
        } else {
            a.min(b)
        }
    };
    let (mut rows, mut columns) = (grid.rows, grid.columns);
    for (_, options) in options.iter().flatten() {
        if let Some(options) = options {
            rows = meet(rows, options.rows);
            columns = meet(columns, options.columns);
        }
    }
    let mut values = Vec::with_capacity(rows * columns);
    for row in 0..rows {
        for column in 0..columns {
            values.push(
                match chosen(&grid.item_or_unavailable(row, column), count) {
                    Err(kind) => Value::Error(kind),
                    Ok(at) => match &options[at - 1] {
                        None => Value::Number(0.0),
                        // An option of several values gives the item at the place of the index.
                        Some((_, Some(options))) => options.item_or_unavailable(row, column),
                        Some((operand, None)) => args.site.scalar(operand.clone()),
                    },
                },
            );
        }
    }
    Operand::Array(Array { columns, values })
}
