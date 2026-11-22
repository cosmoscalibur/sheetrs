//! `FOURIER`: the discrete Fourier transform of a list of real or complex numbers.

use crate::fmath;
use sheetrs_core::ErrorKind;

use super::matrix::{Matrix, matrix_at, numbers_matrix, strict};
use super::{Args, Operand, Run, error};

/// The number of arguments and the calculation of the function called `name`, when it is
/// `FOURIER`.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    (name == "FOURIER").then_some((2, 5, fourier as Run))
}

fn invalid() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

/// `cos` and `sin` of the angle `-2 pi m / n`, exact at the quarter turns.
fn twiddle(m: usize, n: usize) -> (f64, f64) {
    let m = m % n;
    if m == 0 {
        return (1.0, 0.0);
    }
    if (4 * m).is_multiple_of(n) {
        return match 4 * m / n {
            1 => (0.0, -1.0),
            2 => (-1.0, 0.0),
            _ => (0.0, 1.0),
        };
    }
    let angle = -2.0 * std::f64::consts::PI * crate::numbers::float(i64::try_from(m).unwrap_or(0))
        / crate::numbers::float(i64::try_from(n).unwrap_or(1));
    (fmath::cos(angle), fmath::sin(angle))
}

/// The numbers of the argument as the real and imaginary parts of the items to transform.
fn items(matrix: &Matrix, by_column: bool) -> Result<(Vec<f64>, Vec<f64>), ErrorKind> {
    let values = matrix.numbers_strict()?;
    let (lines, length) = if by_column {
        (matrix.columns, matrix.rows)
    } else {
        (matrix.rows, matrix.columns)
    };
    if lines > 2 {
        return Err(invalid());
    }
    let at = |line: usize, item: usize| {
        if by_column {
            values[item * matrix.columns + line]
        } else {
            values[line * matrix.columns + item]
        }
    };
    let real = (0..length).map(|item| at(0, item)).collect();
    let imaginary = (0..length)
        .map(|item| if lines == 2 { at(1, item) } else { 0.0 })
        .collect();
    Ok((real, imaginary))
}

fn fourier(args: &mut Args<'_, '_>) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let data = matrix_at(args, 0)?;
        let optional = |args: &mut Args<'_, '_>, at: usize| {
            if at < args.len() && !args.missing[at] {
                match args.scalar(at) {
                    sheetrs_core::Value::Text(_) => Ok(0.0),
                    other => crate::eval::number_of(&other),
                }
            } else {
                Ok(0.0)
            }
        };
        let by_column = args.number(1)? != 0.0;
        let inverse = optional(args, 2)? != 0.0;
        let polar = optional(args, 3)? != 0.0;
        let minimum = optional(args, 4)?;
        let (real, imaginary) = items(&data, by_column)?;
        let n = real.len();
        if n == 0 {
            return Err(invalid());
        }
        let scale = if inverse {
            1.0 / crate::numbers::float(i64::try_from(n).unwrap_or(1))
        } else {
            1.0
        };
        let mut out = Vec::with_capacity(2 * n);
        for k in 0..n {
            let (mut re, mut im) = (0.0, 0.0);
            for j in 0..n {
                let (c, s) = twiddle(j * k, n);
                let s = if inverse { -s } else { s };
                re += real[j] * c - imaginary[j] * s;
                im += real[j] * s + imaginary[j] * c;
            }
            let (re, im) = (re * scale, im * scale);
            let (first, second) = if polar {
                (fmath::hypot(re, im), fmath::atan2(im, re))
            } else {
                (re, im)
            };
            let magnitude = fmath::hypot(re, im);
            if magnitude < minimum {
                out.extend([0.0, 0.0]);
            } else {
                out.extend([first, second]);
            }
        }
        Ok(numbers_matrix(n, 2, out))
    };
    build(args).unwrap_or_else(error)
}

impl Matrix {
    fn numbers_strict(&self) -> Result<Vec<f64>, ErrorKind> {
        self.values.iter().map(strict).collect()
    }
}
