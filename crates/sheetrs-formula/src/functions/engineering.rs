//! The engineering functions of the catalog: conversions between bases, steps and double
//! factorials.

use sheetrs_core::{ErrorKind, Value};

use super::{Args, Operand, Run, error, finite, number, string, text};
use crate::eval::number_of;

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these engineering functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "BIN2DEC" => (1, 1, |a| to_decimal(a, Base::Binary)),
        "OCT2DEC" => (1, 1, |a| to_decimal(a, Base::Octal)),
        "HEX2DEC" => (1, 1, |a| to_decimal(a, Base::Hexadecimal)),
        "BIN2OCT" => (1, 2, |a| convert(a, Base::Binary, Base::Octal)),
        "BIN2HEX" => (1, 2, |a| convert(a, Base::Binary, Base::Hexadecimal)),
        "OCT2BIN" => (1, 2, |a| convert(a, Base::Octal, Base::Binary)),
        "OCT2HEX" => (1, 2, |a| convert(a, Base::Octal, Base::Hexadecimal)),
        "HEX2BIN" => (1, 2, |a| convert(a, Base::Hexadecimal, Base::Binary)),
        "HEX2OCT" => (1, 2, |a| convert(a, Base::Hexadecimal, Base::Octal)),
        "DEC2BIN" => (1, 2, |a| from_decimal(a, Base::Binary)),
        "DEC2OCT" => (1, 2, |a| from_decimal(a, Base::Octal)),
        "DEC2HEX" => (1, 2, |a| from_decimal(a, Base::Hexadecimal)),
        "DELTA" => (1, 2, |a| step(a, false)),
        "GESTEP" => (1, 2, |a| step(a, true)),
        "FACTDOUBLE" => (1, 1, factdouble),
        _ => return None,
    })
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    find(name).is_some()
}

#[derive(Clone, Copy)]
enum Base {
    Binary,
    Octal,
    Hexadecimal,
}

impl Base {
    fn radix(self) -> u32 {
        match self {
            Self::Binary => 2,
            Self::Octal => 8,
            Self::Hexadecimal => 16,
        }
    }

    /// How many bits the ten digits of a number in this base hold.
    fn bits(self) -> u32 {
        match self {
            Self::Binary => 10,
            Self::Octal => 30,
            Self::Hexadecimal => 40,
        }
    }
}

fn invalid_argument() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

/// The digits that argument `at` stands for: a number is the digits it is written with.
fn digits(args: &mut Args<'_, '_>, at: usize) -> Result<String, ErrorKind> {
    match args.scalar(at) {
        Value::Bool(flag) => Ok(u8::from(flag).to_string()),
        Value::Error(kind) => Err(kind),
        _ => text(args, at),
    }
}

/// The number a text of at most ten digits in `base` is, with the two's complement for a negative.
fn parse(digits: &str, base: Base) -> Result<i64, ErrorKind> {
    if digits.chars().count() > 10 {
        return Err(invalid_argument());
    }
    let mut value: i64 = 0;
    for c in digits.chars() {
        let digit = c.to_digit(base.radix()).ok_or_else(invalid_argument)?;
        value = value * i64::from(base.radix()) + i64::from(digit);
    }
    let modulus = 1_i64 << base.bits();
    Ok(if digits.chars().count() == 10 && value >= modulus / 2 {
        value - modulus
    } else {
        value
    })
}

/// The digits of `value` in `base`, as a negative number is written with its two's complement.
fn write(value: i64, base: Base) -> String {
    let unsigned = if value < 0 {
        value + (1_i64 << base.bits())
    } else {
        value
    };
    match base {
        Base::Binary => format!("{unsigned:b}"),
        Base::Octal => format!("{unsigned:o}"),
        Base::Hexadecimal => format!("{unsigned:X}"),
    }
}

fn to_decimal(args: &mut Args<'_, '_>, base: Base) -> Operand {
    match digits(args, 0).and_then(|digits| parse(&digits, base)) {
        Ok(value) => number(count(value)),
        Err(kind) => error(kind),
    }
}

/// A number below 2^62 as a double.
fn count(value: i64) -> f64 {
    let (high, low) = (value.div_euclid(1 << 31), value.rem_euclid(1 << 31));
    f64::from(i32::try_from(high).unwrap_or(0)) * 2_147_483_648.0
        + f64::from(i32::try_from(low).unwrap_or(0))
}

/// The places that argument 1 asks for, when there is one.
fn places(args: &mut Args<'_, '_>) -> Result<Option<usize>, ErrorKind> {
    if args.len() < 2 {
        return Ok(None);
    }
    let value = args.number(1).map_err(|kind| match kind {
        ErrorKind::Value => invalid_argument(),
        other => other,
    })?;
    let places = value.trunc();
    if !(1.0..=10.0).contains(&places) {
        return Err(invalid_argument());
    }
    Ok(Some(super::whole(places)))
}

/// The digits of a result, padded to `places` with zeros; a negative number has all ten.
fn padded(written: String, value: i64, places: Option<usize>) -> Result<String, ErrorKind> {
    match places {
        Some(places) if value >= 0 => {
            if written.len() > places {
                Err(invalid_argument())
            } else {
                Ok(format!("{written:0>places$}"))
            }
        }
        _ => Ok(written),
    }
}

fn convert(args: &mut Args<'_, '_>, from: Base, to: Base) -> Operand {
    let result = digits(args, 0)
        .and_then(|digits| parse(&digits, from))
        .and_then(|value| {
            let places = places(args)?;
            let (low, high) = limits(to);
            if value < low || value > high {
                return Err(invalid_argument());
            }
            padded(write(value, to), value, places)
        });
    result.map_or_else(error, string)
}

/// The least and the greatest number that ten digits in `base` hold.
fn limits(base: Base) -> (i64, i64) {
    let half = 1_i64 << (base.bits() - 1);
    (-half, half - 1)
}

fn from_decimal(args: &mut Args<'_, '_>, base: Base) -> Operand {
    let value = match args.scalar(0) {
        Value::Bool(flag) => Ok(f64::from(u8::from(flag))),
        other => number_of(&other),
    };
    let result = value.and_then(|value| {
        // Only the hexadecimal conversion rounds a negative number toward minus infinity.
        let value = if matches!(base, Base::Hexadecimal) {
            value.floor()
        } else {
            value.trunc()
        };
        let (low, high) = limits(base);
        let (low_f, high_f) = (count(low), count(high));
        if value < low_f || value > high_f {
            return Err(invalid_argument());
        }
        let integer = super::whole(value.abs());
        let signed = i64::try_from(integer).map_err(|_| invalid_argument())?;
        let value = if value < 0.0 { -signed } else { signed };
        let places = places(args)?;
        padded(write(value, base), value, places)
    });
    result.map_or_else(error, string)
}

fn step(args: &mut Args<'_, '_>, at_least: bool) -> Operand {
    let first = match args.number(0) {
        Ok(first) => first,
        Err(kind) => return error(kind),
    };
    let second = if args.len() > 1 {
        match args.number(1) {
            Ok(second) => second,
            Err(ErrorKind::Value) => return error(invalid_argument()),
            Err(kind) => return error(kind),
        }
    } else {
        0.0
    };
    let reached = if at_least {
        first >= second
    } else {
        super::same(first, second)
    };
    number(if reached { 1.0 } else { 0.0 })
}

fn factdouble(args: &mut Args<'_, '_>) -> Operand {
    let n = match args.number(0) {
        Ok(n) => n.trunc(),
        Err(kind) => return error(kind),
    };
    if !(0.0..=300.0).contains(&n) {
        return error(invalid_argument());
    }
    let mut product = 1.0;
    let mut factor = if super::same(n % 2.0, 0.0) { 2.0 } else { 1.0 };
    while factor <= n {
        product *= factor;
        factor += 2.0;
    }
    finite(product)
}
