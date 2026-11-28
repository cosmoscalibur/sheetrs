//! The database functions of the catalog: `DSUM`, `DCOUNT`, and the others, which read the records
//! of a range that satisfy the criteria of another.

use sheetrs_core::{ErrorKind, Value};

use super::{Args, Criterion, Operand, Run, Sum, count_result, error, finite, number};
use crate::eval::{ordered_values, text_of};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these database functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "DSUM" => (3, 3, |a| database(a, Kind::Sum)),
        "DAVERAGE" => (3, 3, |a| database(a, Kind::Average)),
        "DCOUNT" => (3, 3, |a| database(a, Kind::Count)),
        "DCOUNTA" => (3, 3, |a| database(a, Kind::CountA)),
        "DGET" => (3, 3, |a| database(a, Kind::Get)),
        "DMAX" => (3, 3, |a| database(a, Kind::Max)),
        "DMIN" => (3, 3, |a| database(a, Kind::Min)),
        "DPRODUCT" => (3, 3, |a| database(a, Kind::Product)),
        "DSTDEV" => (3, 3, |a| database(a, Kind::StandardDeviation(true))),
        "DSTDEVP" => (3, 3, |a| database(a, Kind::StandardDeviation(false))),
        "DVAR" => (3, 3, |a| database(a, Kind::Variance(true))),
        "DVARP" => (3, 3, |a| database(a, Kind::Variance(false))),
        _ => return None,
    })
}

#[derive(Clone, Copy)]
enum Kind {
    Sum,
    Average,
    Count,
    CountA,
    Get,
    Max,
    Min,
    Product,
    StandardDeviation(bool),
    Variance(bool),
}

/// The cells of a range, row by row, and how many columns it has.
struct Table {
    columns: usize,
    cells: Vec<Value>,
}

impl Table {
    fn rows(&self) -> usize {
        self.cells.len().checked_div(self.columns).unwrap_or(0)
    }

    fn cell(&self, row: usize, column: usize) -> &Value {
        &self.cells[row * self.columns + column]
    }

    /// The column whose header is `name`, without regard to case.
    fn column_of(&self, name: &str) -> Option<usize> {
        (0..self.columns).find(|column| {
            text_of(self.cell(0, *column))
                .trim()
                .eq_ignore_ascii_case(name.trim())
                && !matches!(self.cell(0, *column), Value::Empty)
        })
    }
}

fn table_at(args: &mut Args<'_, '_>, at: usize) -> Result<Table, ErrorKind> {
    match args.operand(at) {
        Operand::Area(area) => {
            let columns = usize::try_from(area.columns.1 - area.columns.0 + 1)
                .map_err(|_| ErrorKind::Value)?;
            Ok(Table {
                columns,
                cells: ordered_values(args.site, area, true),
            })
        }
        Operand::Array(array) => Ok(Table {
            columns: array.columns,
            cells: array.values,
        }),
        Operand::Scalar(Value::Error(kind)) => Err(kind),
        _ => Err(invalid_parameters()),
    }
}

fn invalid_parameters() -> ErrorKind {
    ErrorKind::Other(super::TEXT_IN_PARAMETERS.into())
}

fn database(args: &mut Args<'_, '_>, kind: Kind) -> Operand {
    match calculate(args, kind) {
        Ok(operand) => operand,
        Err(failure) => error(failure),
    }
}

/// The records that satisfy the criteria, as their rows in the table. The criteria are read column
/// by column against the headers of the records: a row of them is satisfied when each of its
/// cells is, and a record needs one row to be.
fn picked_records(
    records: &Table,
    criteria: &Table,
    settings: &sheetrs_core::Settings,
) -> Result<Vec<usize>, ErrorKind> {
    let mut conditions: Vec<(usize, usize, Criterion)> = Vec::new();
    for criteria_column in 0..criteria.columns {
        let Some(record_column) = records.column_of(&text_of(criteria.cell(0, criteria_column)))
        else {
            return Err(invalid_parameters());
        };
        for row in 1..criteria.rows() {
            let cell = criteria.cell(row, criteria_column);
            if matches!(cell, Value::Empty) {
                continue;
            }
            conditions.push((row, record_column, Criterion::of(cell, settings)?));
        }
    }
    let rows: Vec<usize> = (1..criteria.rows()).collect();
    Ok((1..records.rows())
        .filter(|record| {
            rows.is_empty()
                || rows.iter().any(|row| {
                    conditions
                        .iter()
                        .filter(|(condition_row, _, _)| condition_row == row)
                        .all(|(_, record_column, criterion)| {
                            let value = records.cell(*record, *record_column);
                            if matches!(value, Value::Empty) {
                                criterion.picks_empty()
                            } else {
                                criterion.picks(value)
                            }
                        })
                })
        })
        .collect())
}

/// The column of the records that the field names, which is `None` for a count with no field: it
/// counts the records.
fn field_column(records: &Table, field: &Value, counts: bool) -> Result<Option<usize>, ErrorKind> {
    match field {
        Value::Number(_) | Value::Bool(_) => {
            let index = match field {
                Value::Number(n) => n.trunc(),
                Value::Bool(flag) => f64::from(u8::from(*flag)),
                _ => 0.0,
            };
            if index >= 1.0 && super::whole(index) > records.columns {
                return Err(ErrorKind::Value);
            }
            if index < 1.0 {
                return if counts {
                    Ok(None)
                } else {
                    Err(invalid_parameters())
                };
            }
            Ok(Some(super::whole(index) - 1))
        }
        Value::Text(name) => records
            .column_of(name)
            .map(Some)
            .ok_or_else(invalid_parameters),
        Value::Error(kind) => Err(kind.clone()),
        _ => Err(invalid_parameters()),
    }
}

fn calculate(args: &mut Args<'_, '_>, kind: Kind) -> Result<Operand, ErrorKind> {
    let records = table_at(args, 0)?;
    let field = args.scalar(1);
    let criteria = table_at(args, 2)?;
    let picked = picked_records(&records, &criteria, args.site.workbook.config())?;
    let column = field_column(&records, &field, matches!(kind, Kind::Count | Kind::CountA))?;
    let Some(column) = column else {
        return Ok(count_result(picked.len()));
    };
    let values: Vec<&Value> = picked
        .iter()
        .map(|row| records.cell(*row, column))
        .collect();
    let numbers: Vec<f64> = values
        .iter()
        .filter_map(|value| match value {
            Value::Number(n) => Some(*n),
            _ => None,
        })
        .collect();
    Ok(summarize(kind, &values, &numbers))
}

fn summarize(kind: Kind, values: &[&Value], numbers: &[f64]) -> Operand {
    match kind {
        Kind::Count => count_result(numbers.len()),
        Kind::CountA => count_result(
            values
                .iter()
                .filter(|value| !matches!(value, Value::Empty))
                .count(),
        ),
        Kind::Sum => finite(Sum::of(numbers)),
        Kind::Product => finite(if numbers.is_empty() {
            0.0
        } else {
            numbers.iter().product::<f64>()
        }),
        Kind::Average => {
            if numbers.is_empty() {
                error(ErrorKind::DivZero)
            } else {
                finite(Sum::of(numbers) / super::count_as_float(numbers.len()))
            }
        }
        Kind::Max => number(if numbers.is_empty() {
            0.0
        } else {
            numbers.iter().copied().fold(f64::NEG_INFINITY, f64::max)
        }),
        Kind::Min => number(if numbers.is_empty() {
            0.0
        } else {
            numbers.iter().copied().fold(f64::INFINITY, f64::min)
        }),
        Kind::Get => match values {
            [single] => Operand::Scalar((*single).clone()),
            [] => error(ErrorKind::Value),
            _ => error(ErrorKind::Other(super::INVALID_ARGUMENT.into())),
        },
        Kind::StandardDeviation(sample) | Kind::Variance(sample) => {
            spread(numbers, sample, matches!(kind, Kind::StandardDeviation(_)))
        }
    }
}

fn spread(numbers: &[f64], sample: bool, root: bool) -> Operand {
    let count = numbers.len();
    if count == 0 && sample {
        return number(-0.0);
    }
    if count < usize::from(sample) + 1 {
        return error(ErrorKind::Num);
    }
    let mean = Sum::of(numbers) / super::count_as_float(count);
    let squares: Vec<f64> = numbers.iter().map(|x| (x - mean) * (x - mean)).collect();
    let divisor = super::count_as_float(if sample { count - 1 } else { count });
    let variance = Sum::of(&squares) / divisor;
    finite(if root { variance.sqrt() } else { variance })
}
