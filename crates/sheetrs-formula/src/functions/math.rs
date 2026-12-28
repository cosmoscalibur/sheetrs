//! The mathematical functions of the catalog.

use crate::fmath;
use sheetrs_core::{ErrorKind, Value, ValueRef};

use super::{Args, Item, MANY, Operand, Run, error, finite, invalid, number, snap};
use crate::eval::{number_of, same};

/// The functions of one number that give a number or an error; a result that is not finite is
/// `#NUM!`.
type Unary = fn(f64) -> Result<f64, ErrorKind>;

/// Past this size a number is out of the range of the trigonometric functions: `#VALUE!`.
const TRIGONOMETRIC_LIMIT: f64 = 18_446_744_073_709_551_616.0;

/// The number of arguments and the calculation of the function called `name`, when it is a
/// mathematical one.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    if let Some(found) = find_multiple(name).or_else(|| find_trigonometric(name)) {
        return Some(found);
    }
    Some(match name {
        "DEGREES" => (1, 1, |a| unary(a, |x| Ok(x / std::f64::consts::PI * 180.0))),
        "RADIANS" => (1, 1, |a| unary(a, |x| Ok(x / 180.0 * std::f64::consts::PI))),
        "EXP" => (1, 1, |a| unary(a, |x| Ok(fmath::exp(x)))),
        "LOG10" => (1, 1, |a| unary(a, |x| positive(x).map(fmath::log10))),
        "SIGN" => (1, 1, |a| {
            unary(a, |x| Ok(if same(x, 0.0) { 0.0 } else { x.signum() }))
        }),
        "EVEN" => (1, 1, |a| unary(a, |x| Ok(to_parity(x, false)))),
        "ODD" => (1, 1, |a| unary(a, |x| Ok(to_parity(x, true)))),
        "FACT" => (1, 1, |a| unary(a, factorial)),
        "SQRTPI" => (1, 1, |a| {
            unary(a, |x| {
                if x < 0.0 {
                    Err(invalid_argument())
                } else {
                    Ok((x * std::f64::consts::PI).sqrt())
                }
            })
        }),
        "PI" => (0, 0, |_| number(std::f64::consts::PI)),
        "LOG" => (1, 2, logarithm),
        "ATAN2" => (2, 2, |a| binary(a, |x, y| Ok(fmath::atan2(y, x)))),
        "COMBIN" => (2, 2, |a| binary(a, combinations)),
        "COMBINA" => (2, 2, |a| binary(a, with_repetition)),
        "QUOTIENT" => (2, 2, |a| {
            binary(a, |x, y| {
                if same(y, 0.0) {
                    Err(invalid_argument())
                } else {
                    Ok((x / y).trunc())
                }
            })
        }),
        "MROUND" => (2, 2, |a| {
            binary(a, |x, y| {
                if same(y, 0.0) {
                    Ok(0.0)
                } else if (x / y).is_finite() {
                    Ok((x / y).round() * y)
                } else {
                    Err(invalid_argument())
                }
            })
        }),
        "BITAND" => (2, 2, |a| binary(a, |x, y| bits(x, y, |p, q| p & q))),
        "BITOR" => (2, 2, |a| binary(a, |x, y| bits(x, y, |p, q| p | q))),
        "BITXOR" => (2, 2, |a| binary(a, |x, y| bits(x, y, |p, q| p ^ q))),
        "BITLSHIFT" => (2, 2, |a| binary(a, shift)),
        "BITRSHIFT" => (2, 2, |a| binary(a, |x, y| shift(x, -y))),
        "SUMSQ" => (0, MANY, sum_of_squares),
        "PRODUCT" => (0, MANY, product),
        "MULTINOMIAL" => (1, MANY, multinomial),
        "GCD" => (1, MANY, |a| whole_numbers(a, gcd)),
        "LCM" => (1, MANY, |a| whole_numbers(a, lcm)),
        "CEILING.XCL" => (2, 2, |a| rounding_to_multiple(a, Multiple::Ceiling)),
        "FLOOR.XCL" => (2, 2, |a| rounding_to_multiple(a, Multiple::Floor)),
        "CEILING.PRECISE" | "ISO.CEILING" => (1, 2, |a| precise_multiple(a, true)),
        "FLOOR.PRECISE" => (1, 2, |a| precise_multiple(a, false)),
        _ => return None,
    })
}

/// [`find`] for the circular and hyperbolic functions and their inverses.
fn find_trigonometric(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "ACOS" => (1, 1, |a| unary(a, |x| inside(x, 1.0).map(fmath::acos))),
        "ASIN" => (1, 1, |a| unary(a, |x| inside(x, 1.0).map(fmath::asin))),
        "ACOSH" => (1, 1, |a| unary(a, |x| above(x, 1.0).map(acosh))),
        "ASINH" => (1, 1, |a| unary(a, |x| Ok(asinh(x)))),
        "ATAN" => (1, 1, |a| unary(a, |x| Ok(fmath::atan(x)))),
        "ATANH" => (1, 1, |a| unary(a, |x| strictly_inside(x).map(atanh))),
        "ACOT" => (1, 1, |a| {
            unary(a, |x| Ok(std::f64::consts::FRAC_PI_2 - fmath::atan(x)))
        }),
        "ACOTH" => (1, 1, |a| {
            unary(a, |x| {
                if x.abs() <= 1.0 {
                    Err(invalid_argument())
                } else {
                    Ok(0.5 * fmath::ln((x + 1.0) / (x - 1.0)))
                }
            })
        }),
        "COS" => (1, 1, |a| unary(a, |x| trigonometric(x).map(fmath::cos))),
        "SIN" => (1, 1, |a| unary(a, |x| trigonometric(x).map(fmath::sin))),
        "TAN" => (1, 1, |a| unary(a, |x| trigonometric(x).map(fmath::tan))),
        "COT" => (1, 1, |a| {
            unary(a, |x| {
                nonzero(fmath::tan(trigonometric(x)?)).map(f64::recip)
            })
        }),
        "CSC" => (1, 1, |a| {
            unary(a, |x| {
                nonzero(fmath::sin(trigonometric(x)?)).map(f64::recip)
            })
        }),
        "SEC" => (1, 1, |a| {
            unary(a, |x| trigonometric(x).map(|y| fmath::cos(y).recip()))
        }),
        "COSH" => (1, 1, |a| unary(a, |x| Ok(fmath::cosh(x)))),
        "SINH" => (1, 1, |a| unary(a, |x| Ok(fmath::sinh(x)))),
        "TANH" => (1, 1, |a| unary(a, |x| Ok(fmath::tanh(x)))),
        "COTH" => (1, 1, |a| {
            unary(a, |x| nonzero(fmath::tanh(x)).map(f64::recip))
        }),
        "CSCH" => (1, 1, |a| {
            unary(a, |x| nonzero(fmath::sinh(x)).map(f64::recip))
        }),
        "SECH" => (1, 1, |a| unary(a, |x| Ok(fmath::cosh(x).recip()))),
        _ => return None,
    })
}

/// Whether the function called `name` is one of the add-in functions of the oracle, which report
/// a call with the wrong number of arguments as `Err:504` whatever the count is.
pub(super) fn analysis(name: &str) -> bool {
    matches!(name, "SQRTPI" | "QUOTIENT" | "MROUND" | "MULTINOMIAL")
}

/// Whether the function of the catalog called `name` is calculated for each item of an array.
pub(super) fn maps(name: &str) -> bool {
    find(name).is_some() && !matches!(name, "SUMSQ" | "PRODUCT" | "MULTINOMIAL" | "GCD" | "LCM")
}

fn invalid_argument() -> ErrorKind {
    ErrorKind::Other("Err:502".into())
}

fn inside(x: f64, limit: f64) -> Result<f64, ErrorKind> {
    if x.abs() > limit {
        Err(ErrorKind::Num)
    } else {
        Ok(x)
    }
}

fn above(x: f64, limit: f64) -> Result<f64, ErrorKind> {
    if x < limit {
        Err(invalid_argument())
    } else {
        Ok(x)
    }
}

fn strictly_inside(x: f64) -> Result<f64, ErrorKind> {
    if x.abs() >= 1.0 {
        Err(invalid_argument())
    } else {
        Ok(x)
    }
}

fn positive(x: f64) -> Result<f64, ErrorKind> {
    if x <= 0.0 {
        Err(invalid_argument())
    } else {
        Ok(x)
    }
}

fn trigonometric(x: f64) -> Result<f64, ErrorKind> {
    if x.abs() > TRIGONOMETRIC_LIMIT {
        Err(ErrorKind::Value)
    } else {
        Ok(x)
    }
}

fn nonzero(x: f64) -> Result<f64, ErrorKind> {
    if same(x, 0.0) {
        Err(ErrorKind::Num)
    } else {
        Ok(x)
    }
}

fn unary(args: &mut Args<'_, '_>, apply: Unary) -> Operand {
    match args.number(0).and_then(apply) {
        Ok(value) => finite(value),
        Err(kind) => error(kind),
    }
}

fn binary(args: &mut Args<'_, '_>, apply: fn(f64, f64) -> Result<f64, ErrorKind>) -> Operand {
    let (first, second) = (args.number(0), args.number(1));
    match (first, second) {
        (Err(kind), _) | (_, Err(kind)) => error(kind),
        (Ok(first), Ok(second)) => match apply(first, second) {
            Ok(value) => finite(value),
            Err(kind) => error(kind),
        },
    }
}

/// `x` rounded away from zero to the next whole number that is odd when `odd` is set and even
/// otherwise; zero is 1 for the odd ones.
fn to_parity(x: f64, odd: bool) -> f64 {
    if same(x, 0.0) {
        return if odd { 1.0 } else { 0.0_f64.copysign(x) };
    }
    let whole = snap(x.abs()).ceil();
    let is_odd = whole % 2.0 != 0.0;
    let fitted = if is_odd == odd { whole } else { whole + 1.0 };
    fitted.copysign(x)
}

fn factorial(x: f64) -> Result<f64, ErrorKind> {
    let whole = x.floor();
    if whole < 0.0 {
        return Err(invalid_argument());
    }
    if whole >= 171.0 {
        return Err(ErrorKind::Value);
    }
    let mut product = 1.0;
    let mut factor = whole;
    while factor > 1.0 {
        product *= factor;
        factor -= 1.0;
    }
    Ok(product)
}

fn logarithm(args: &mut Args<'_, '_>) -> Operand {
    let value = args.number(0);
    let base = if args.len() > 1 {
        args.number(1)
    } else {
        Ok(10.0)
    };
    match (value, base) {
        (Err(kind), _) | (_, Err(kind)) => error(kind),
        (Ok(value), Ok(base)) => {
            if value <= 0.0 || base <= 0.0 || same(base, 1.0) {
                invalid()
            } else {
                finite(fmath::ln(value) / fmath::ln(base))
            }
        }
    }
}

/// The number of subsets of `k` items of `n`, as a running product.
fn combinations(n: f64, k: f64) -> Result<f64, ErrorKind> {
    if n < 0.0 || k < 0.0 {
        return Err(invalid_argument());
    }
    let (n, k) = (n.trunc(), k.trunc());
    if k > n {
        return Err(invalid_argument());
    }
    let k = k.min(n - k);
    if same(k, 0.0) {
        return Ok(1.0);
    }
    let mut result = n / k;
    let mut i = 1.0;
    while i < k && result.is_finite() {
        result *= (n - i) / (k - i);
        i += 1.0;
    }
    Ok(result)
}

fn with_repetition(n: f64, k: f64) -> Result<f64, ErrorKind> {
    if n < 0.0 || k < 0.0 {
        return Err(invalid_argument());
    }
    let (n, k) = (n.trunc(), k.trunc());
    if n < k {
        return Err(invalid_argument());
    }
    if same(n, 0.0) {
        return Ok(0.0);
    }
    combinations(n + k - 1.0, k)
}

/// The bit operations take whole numbers below `2^48`.
const BIT_LIMIT: f64 = 281_474_976_710_656.0;

fn bits(x: f64, y: f64, apply: fn(u64, u64) -> u64) -> Result<f64, ErrorKind> {
    if x < 0.0 || y < 0.0 {
        return Err(invalid_argument());
    }
    let (x, y) = (x.trunc() + 0.0, y.trunc() + 0.0);
    if !(0.0..BIT_LIMIT).contains(&x) || !(0.0..BIT_LIMIT).contains(&y) {
        return Err(invalid_argument());
    }
    // Both are whole numbers below 2^48, which a `u64` holds exactly.
    let whole = |value: f64| {
        format!("{value:.0}")
            .parse::<u64>()
            .map_err(|_| invalid_argument())
    };
    let result = apply(whole(x)?, whole(y)?);
    let half = |part: u64| {
        u32::try_from(part)
            .map(f64::from)
            .map_err(|_| invalid_argument())
    };
    Ok(half(result >> 24)? * 16_777_216.0 + half(result & 0x00FF_FFFF)?)
}

fn shift(x: f64, by: f64) -> Result<f64, ErrorKind> {
    if x < 0.0 {
        return Err(invalid_argument());
    }
    let x = x.trunc();
    if !(0.0..BIT_LIMIT).contains(&x) {
        return Err(invalid_argument());
    }
    Ok((x * fmath::powf(2_f64, by.trunc())).floor())
}

/// The numbers that the arguments stand for, where a text written in the call is a number when
/// it reads as one.
fn numbers_reading(args: &mut Args<'_, '_>, text_as_number: bool) -> Result<Vec<f64>, ErrorKind> {
    let ats: Vec<usize> = (0..args.len()).collect();
    numbers_in(args, &ats, text_as_number, false)
}

/// The numbers that the arguments stand for, taken from the last argument to the first as
/// `LibreOffice` takes them off its stack, which is the order of its products and of its sums of
/// squares.
fn numbers_last_first(args: &mut Args<'_, '_>) -> Result<Vec<f64>, ErrorKind> {
    let ats: Vec<usize> = (0..args.len()).rev().collect();
    numbers_in(args, &ats, false, true)
}

/// The numbers of the arguments at `ats`, in that order. An error written in the call is found
/// before any argument is read, so when the arguments are taken from the last one the first of
/// those, in the order of the call, wins over the errors of cells.
fn numbers_in(
    args: &mut Args<'_, '_>,
    ats: &[usize],
    text_as_number: bool,
    last_first: bool,
) -> Result<Vec<f64>, ErrorKind> {
    let mut found = Vec::new();
    let mut failure = None;
    let mut written: Option<ErrorKind> = None;
    args.walk_units_of(ats, |item| {
        let Some(item) = item else { return };
        let outcome = match item {
            Item::Direct(Value::Error(kind)) if last_first => {
                written = Some(kind.clone());
                return;
            }
            Item::Direct(Value::Number(n)) => Ok(Some(*n)),
            Item::Direct(Value::Bool(b)) => Ok(Some(f64::from(u8::from(*b)))),
            Item::Direct(Value::Empty | Value::EmptyResult) => Ok(Some(0.0)),
            Item::Direct(text @ Value::Text(_)) if text_as_number => number_of(text).map(Some),
            Item::Direct(Value::Text(_)) => Err(ErrorKind::Value),
            Item::Direct(Value::Error(kind)) => Err(kind.clone()),
            Item::Cell(ValueRef::Number(n)) => Ok(Some(n)),
            Item::Cell(ValueRef::Bool(b)) => Ok(Some(f64::from(u8::from(b)))),
            Item::Cell(ValueRef::Empty | ValueRef::Text(_)) => Ok(None),
            Item::Cell(ValueRef::Error(kind)) => Err(kind),
        };
        match outcome {
            Ok(Some(n)) => found.push(n),
            Ok(None) => {}
            Err(kind) => {
                failure.get_or_insert(kind);
            }
        }
    });
    written.or(failure).map_or(Ok(found), Err)
}

fn sum_of_squares(args: &mut Args<'_, '_>) -> Operand {
    match numbers_last_first(args) {
        Ok(found) => {
            let squares: Vec<f64> = found.iter().map(|x| x * x).collect();
            finite(super::Sum::of(&squares))
        }
        Err(kind) => error(kind),
    }
}

fn product(args: &mut Args<'_, '_>) -> Operand {
    match numbers_last_first(args) {
        Ok(found) if found.is_empty() => number(0.0),
        // A product of zero is never negative.
        Ok(found) => finite(found.into_iter().product::<f64>() + 0.0),
        Err(kind) => error(kind),
    }
}

fn multinomial(args: &mut Args<'_, '_>) -> Operand {
    match numbers_reading(args, true) {
        Err(kind) => error(kind),
        Ok(found) => {
            let found: Vec<f64> = found.into_iter().map(f64::trunc).collect();
            if found.iter().any(|x| *x < 0.0) {
                return invalid();
            }
            let mut total = 0.0;
            let mut result = 1.0;
            for part in found {
                total += part;
                match combinations(total, part) {
                    Ok(ways) => result *= ways,
                    Err(kind) => return error(kind),
                }
            }
            finite(result)
        }
    }
}

fn whole_numbers(args: &mut Args<'_, '_>, combine: fn(f64, f64) -> f64) -> Operand {
    match numbers_reading(args, true) {
        Err(ErrorKind::Value) => error(ErrorKind::Value),
        Err(_) => error(ErrorKind::Other("Err:504".into())),
        Ok(mut found) => {
            if found.iter().any(|x| *x < 0.0) {
                return invalid();
            }
            // An empty cell written as an argument by itself is a zero, where one in a range is left out.
            for at in 0..args.len() {
                if !args.missing[at]
                    && let Operand::Area(area) = args.operand(at)
                    && area.sheets.0 == area.sheets.1
                    && area.rows.0 == area.rows.1
                    && area.columns.0 == area.columns.1
                    && matches!(
                        args.site
                            .cell_value(area.sheets.0, area.rows.0, area.columns.0),
                        Value::Empty
                    )
                {
                    found.push(0.0);
                }
            }
            let found: Vec<f64> = found.into_iter().map(f64::trunc).collect();
            finite(match found[..] {
                // A multiple of zero has no sign, where a divisor keeps the one of its only number.
                [only] if same(only, 0.0) => combine(only, only),
                _ => found.into_iter().reduce(combine).unwrap_or(0.0),
            })
        }
    }
}

fn gcd(a: f64, b: f64) -> f64 {
    let (mut a, mut b) = (a, b);
    while !same(b, 0.0) {
        (a, b) = (b, a % b);
    }
    a
}

fn lcm(a: f64, b: f64) -> f64 {
    if same(a, 0.0) || same(b, 0.0) {
        0.0
    } else {
        a * b / gcd(a, b)
    }
}

#[derive(Clone, Copy)]
enum Multiple {
    Ceiling,
    Floor,
}

/// `CEILING.XCL` and `FLOOR.XCL`: a number rounded to a multiple of the second argument, away
/// from or toward zero when both are negative.
fn rounding_to_multiple(args: &mut Args<'_, '_>, direction: Multiple) -> Operand {
    let (x, step) = match (args.number(0), args.number(1)) {
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
        (Ok(x), Ok(step)) => (x, step),
    };
    let up = matches!(direction, Multiple::Ceiling);
    if same(step, 0.0) {
        return if up || same(x, 0.0) {
            number(0.0)
        } else {
            invalid()
        };
    }
    if x > 0.0 && step < 0.0 {
        return invalid();
    }
    if same(x, 0.0) {
        return number(0.0);
    }
    // A negative step, which only a negative number takes, turns the direction.
    let up = up != (step < 0.0);
    let scaled = snap(x / step.abs());
    finite(if up { scaled.ceil() } else { scaled.floor() } * step.abs())
}

/// The number of arguments and the calculation of `CEILING`, `FLOOR` and their `MATH` forms.
fn find_multiple(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "CEILING.MATH" => (1, 3, |a| math_multiple(a, true)),
        "FLOOR.MATH" => (1, 3, |a| math_multiple(a, false)),
        "CEILING" => (1, 3, |a| native_multiple(a, true)),
        "FLOOR" => (1, 3, |a| native_multiple(a, false)),
        _ => return None,
    })
}

/// `CEILING.MATH` and `FLOOR.MATH`.
fn math_multiple(args: &mut Args<'_, '_>, up: bool) -> Operand {
    let x = args.number(0);
    let step = if args.len() > 1 {
        args.number(1)
    } else {
        Ok(1.0)
    };
    let mode = if args.len() > 2 {
        args.number(2)
    } else {
        Ok(0.0)
    };
    let (x, step, mode) = match (x, step, mode) {
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
        (Ok(x), Ok(step), Ok(mode)) => (x, step, mode),
    };
    if same(x, 0.0) || same(step, 0.0) {
        return number(0.0);
    }
    let magnitude = step.abs();
    let toward_infinity = if x < 0.0 && !same(mode, 0.0) { !up } else { up };
    let scaled = snap(x / magnitude);
    finite(
        if toward_infinity {
            scaled.ceil()
        } else {
            scaled.floor()
        } * magnitude,
    )
}

/// `CEILING` and `FLOOR` of `LibreOffice` itself, which ODS names without a prefix: a number and a
/// step of different signs is an error, the step is 1 or -1 by the sign of the number when it is
/// omitted, and a nonzero mode rounds a negative number away from zero where zero rounds it
/// toward zero for `CEILING` and the other way for `FLOOR`.
fn native_multiple(args: &mut Args<'_, '_>, up: bool) -> Operand {
    let x = args.number(0);
    let step = if args.len() > 1 {
        args.number(1)
    } else {
        Ok(f64::NAN)
    };
    let mode = if args.len() > 2 {
        args.number(2)
    } else {
        Ok(0.0)
    };
    let (x, step, mode) = match (x, step, mode) {
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
        (Ok(x), Ok(step), Ok(mode)) => (x, step, mode),
    };
    let step = if step.is_nan() {
        if x < 0.0 { -1.0 } else { 1.0 }
    } else {
        step
    };
    if same(x, 0.0) || same(step, 0.0) {
        return number(0.0);
    }
    if (x < 0.0) != (step < 0.0) {
        return invalid();
    }
    let scaled = snap(x / step);
    let toward_infinity = if x < 0.0 && !same(mode, 0.0) { !up } else { up };
    // Both are negative or both are positive, so `scaled` is positive.
    let rounded = if x < 0.0 {
        if up == same(mode, 0.0) {
            scaled.floor()
        } else {
            scaled.ceil()
        }
    } else if toward_infinity {
        scaled.ceil()
    } else {
        scaled.floor()
    };
    finite(rounded * step)
}

/// `CEILING.PRECISE`, `ISO.CEILING` and `FLOOR.PRECISE`: always toward the direction of the name.
fn precise_multiple(args: &mut Args<'_, '_>, up: bool) -> Operand {
    let x = args.number(0);
    let step = if args.len() > 1 {
        args.number(1)
    } else {
        Ok(1.0)
    };
    let (x, step) = match (x, step) {
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
        (Ok(x), Ok(step)) => (x, step),
    };
    if same(x, 0.0) || same(step, 0.0) {
        return number(0.0);
    }
    let magnitude = step.abs();
    let scaled = snap(x / magnitude);
    finite(if up { scaled.ceil() } else { scaled.floor() } * magnitude)
}

/// The inverse hyperbolic sine as the library of the oracle calculates it.
fn asinh(x: f64) -> f64 {
    if same(x, 0.0) {
        return 0.0;
    }
    let magnitude = x.abs();
    let result = if magnitude < 0.125 {
        fmath::ln_1p(
            magnitude + magnitude * magnitude / (1.0 + (1.0 + magnitude * magnitude).sqrt()),
        )
    } else if magnitude < 1.25e8 {
        fmath::ln(magnitude + (1.0 + magnitude * magnitude).sqrt())
    } else {
        fmath::ln(2.0 * magnitude)
    };
    result.copysign(x)
}

/// The inverse hyperbolic cosine as the library of the oracle calculates it, for `x` of 1 or
/// more.
fn acosh(x: f64) -> f64 {
    if x < 2.0 {
        let t = x - 1.0;
        fmath::ln_1p(t + (2.0 * t + t * t).sqrt())
    } else if x < 1.25e8 {
        fmath::ln(x + (x * x - 1.0).sqrt())
    } else {
        fmath::ln(2.0 * x)
    }
}

/// The inverse hyperbolic tangent as the library of the oracle calculates it, for `x` inside
/// (-1, 1).
fn atanh(x: f64) -> f64 {
    let magnitude = x.abs();
    let result = if magnitude >= 0.5 {
        0.5 * fmath::ln((1.0 + magnitude) / (1.0 - magnitude))
    } else {
        0.5 * fmath::ln_1p(2.0 * magnitude / (1.0 - magnitude))
    };
    result.copysign(x)
}
