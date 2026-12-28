//! The complex-number functions of the catalog: numbers written as text, such as `3+4i`.

use crate::fmath;
use sheetrs_core::{ErrorKind, Value, ValueRef};

use super::{Args, Item, Operand, Run, error, number, string};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these complex-number functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "COMPLEX" => (2, 3, construct),
        "IMREAL" => (1, 1, |a| part(a, false)),
        "IMAGINARY" => (1, 1, |a| part(a, true)),
        "IMABS" => (1, 1, |a| measure(a, |z| Ok(fmath::hypot(z.re, z.im)))),
        "IMARGUMENT" => (1, 1, |a| measure(a, argument)),
        "IMCONJUGATE" => (1, 1, |a| unary(a, |z| Ok(Complex { im: -z.im, ..z }))),
        "IMSQRT" => (1, 1, |a| unary(a, |z| Ok(root(z)))),
        "IMEXP" => (1, 1, |a| unary(a, |z| Ok(exponential(z)))),
        "IMLN" => (1, 1, |a| unary(a, logarithm)),
        "IMLOG10" => (1, 1, |a| {
            unary(a, |z| Ok(scaled(logarithm(z)?, std::f64::consts::LN_10)))
        }),
        "IMLOG2" => (1, 1, |a| {
            unary(a, |z| Ok(scaled(logarithm(z)?, std::f64::consts::LN_2)))
        }),
        "IMSIN" => (1, 1, |a| unary(a, |z| Ok(sine(z)))),
        "IMCOS" => (1, 1, |a| unary(a, |z| Ok(cosine(z)))),
        "IMTAN" => (1, 1, |a| unary(a, tangent)),
        "IMCOT" => (1, 1, |a| unary(a, cotangent)),
        "IMSEC" => (1, 1, |a| unary(a, |z| divide(ONE, cosine(z)))),
        "IMCSC" => (1, 1, |a| unary(a, |z| divide(ONE, sine(z)))),
        "IMSINH" => (1, 1, |a| unary(a, |z| Ok(hyperbolic_sine(z)))),
        "IMCOSH" => (1, 1, |a| unary(a, |z| Ok(hyperbolic_cosine(z)))),
        "IMSECH" => (1, 1, |a| unary(a, |z| divide(ONE, hyperbolic_cosine(z)))),
        "IMCSCH" => (1, 1, |a| unary(a, |z| divide(ONE, hyperbolic_sine(z)))),
        "IMDIV" => (2, 2, |a| binary(a, divide)),
        "IMSUB" => (2, 2, |a| {
            binary(a, |x, y| {
                Ok(Complex {
                    re: x.re - y.re,
                    im: x.im - y.im,
                    ..x
                })
            })
        }),
        "IMSUM" => (1, super::MANY, |a| fold(a, false)),
        "IMPRODUCT" => (1, super::MANY, |a| fold(a, true)),
        "IMPOWER" => (2, 2, power),
        _ => return None,
    })
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    find(name).is_some()
}

#[derive(Clone, Copy)]
struct Complex {
    re: f64,
    im: f64,
    /// `j` where the number was written with it.
    suffix: char,
}

const ONE: Complex = Complex {
    re: 1.0,
    im: 0.0,
    suffix: 'i',
};

fn invalid_argument() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

/// A real number that starts `text`: its length in bytes and its value.
fn leading_number(text: &str) -> Option<(usize, f64)> {
    let bytes = text.as_bytes();
    let mut end = 0;
    if matches!(bytes.first(), Some(b'+' | b'-')) {
        end += 1;
    }
    let digits_from = end;
    while bytes.get(end).is_some_and(u8::is_ascii_digit) {
        end += 1;
    }
    if bytes.get(end) == Some(&b'.') {
        end += 1;
        while bytes.get(end).is_some_and(u8::is_ascii_digit) {
            end += 1;
        }
    }
    if end == digits_from || (end == digits_from + 1 && bytes[digits_from] == b'.') {
        return None;
    }
    if matches!(bytes.get(end), Some(b'e' | b'E')) {
        let mut at = end + 1;
        if matches!(bytes.get(at), Some(b'+' | b'-')) {
            at += 1;
        }
        let from = at;
        while bytes.get(at).is_some_and(u8::is_ascii_digit) {
            at += 1;
        }
        if at > from {
            end = at;
        }
    }
    read_decimal(&text[..end]).map(|value| (end, value))
}

/// The digits of the whole part and the decimals of a part of a complex number that the office
/// reads.
const WHOLE_DIGITS_READ: usize = 18;
const DECIMALS_READ: usize = 17;

/// The largest power of ten of a part of a complex number, and the value from which it is refused.
const LARGEST_POWER: u64 = 307;
const REFUSED_FROM: f64 = 1e308;

/// The value of a written number as the office reads a part of a complex number: the first digits
/// of the whole part one after the other, then each decimal by a tenth multiplied once more than
/// the one before it, which does not give the nearest number (`0.875` is `0.8750000000000001`).
/// The count of the whole digits left out is the power of ten, after whose figures those of a
/// written exponent are read (22 digits and `e-5` are a power of -45).
fn read_decimal(written: &str) -> Option<f64> {
    let digit = |byte: u8| f64::from(byte - b'0');
    let (mantissa, exponent) = written.split_once(['e', 'E']).unwrap_or((written, ""));
    let unsigned = mantissa.trim_start_matches(['+', '-']);
    let (whole, decimals) = unsigned.split_once('.').unwrap_or((unsigned, ""));
    let left_out = whole.len().saturating_sub(WHOLE_DIGITS_READ);
    let whole = whole
        .bytes()
        .take(WHOLE_DIGITS_READ)
        .fold(0.0, |value, byte| value * 10.0 + digit(byte));
    let (fraction, _) = decimals
        .bytes()
        .take(DECIMALS_READ)
        .fold((0.0, 0.1), |(sum, place), byte| {
            (sum + digit(byte) * place, place * 0.1)
        });
    let power = exponent.bytes().filter(u8::is_ascii_digit).fold(
        u64::try_from(left_out).ok()?,
        |power, byte| {
            power
                .saturating_mul(10)
                .saturating_add(u64::from(byte - b'0'))
        },
    );
    if power > LARGEST_POWER {
        return None;
    }
    let sign = if exponent.starts_with('-') { "-" } else { "" };
    // The nearest number to the power of ten, which `powf` does not always give.
    let scale: f64 = format!("1e{sign}{power}").parse().ok()?;
    let value = (whole + fraction) * scale;
    (value < REFUSED_FROM).then(|| {
        if mantissa.starts_with('-') {
            -value
        } else {
            value
        }
    })
}

/// The number a text writes: `a`, `bi`, `a+bi`, or `i` for a unit, with `i` or `j` as the suffix.
fn parse(text: &str) -> Result<Complex, ErrorKind> {
    let suffix_of = |rest: &str| match rest {
        "i" => Some('i'),
        "j" => Some('j'),
        _ => None,
    };
    let imaginary = |text: &str| -> Option<(f64, char)> {
        if let Some(suffix) = suffix_of(text) {
            return Some((1.0, suffix));
        }
        if let Some(suffix) = text.strip_prefix(['+', '-']).and_then(suffix_of) {
            return Some((if text.starts_with('-') { -1.0 } else { 1.0 }, suffix));
        }
        let (length, value) = leading_number(text)?;
        suffix_of(&text[length..]).map(|suffix| (value, suffix))
    };
    let (length, first) = leading_number(text).unwrap_or((0, 0.0));
    let rest = &text[length..];
    let parsed = if length > 0 && rest.is_empty() {
        Some(Complex {
            re: first,
            im: 0.0,
            suffix: 'i',
        })
    } else if length > 0 && rest.starts_with(['+', '-']) {
        imaginary(rest).map(|(im, suffix)| Complex {
            re: first,
            im,
            suffix,
        })
    } else {
        imaginary(text).map(|(im, suffix)| Complex {
            re: 0.0,
            im,
            suffix,
        })
    };
    parsed.ok_or_else(invalid_argument)
}

/// The number that argument `at` writes.
fn argument_at(args: &mut Args<'_, '_>, at: usize) -> Result<Complex, ErrorKind> {
    match args.scalar(at) {
        Value::Number(n) => Ok(Complex {
            re: n + 0.0,
            im: 0.0,
            suffix: 'i',
        }),
        Value::Bool(flag) => Ok(Complex {
            re: f64::from(u8::from(flag)),
            im: 0.0,
            suffix: 'i',
        }),
        Value::Text(text) => parse(&text),
        Value::Empty | Value::EmptyResult => Err(invalid_argument()),
        Value::Error(kind) => Err(kind),
    }
}

/// A number with 15 significant digits, in scientific form beyond 1e15 and below 1e-5.
fn general(value: f64) -> String {
    if value == 0.0 {
        return "0".to_owned();
    }
    let scientific = format!("{value:.14e}");
    let (mantissa, exponent) = scientific.split_once('e').unwrap_or((&scientific, "0"));
    let exponent: i32 = exponent.parse().unwrap_or(0);
    let trim = |text: &str| -> String {
        if text.contains('.') {
            text.trim_end_matches('0').trim_end_matches('.').to_owned()
        } else {
            text.to_owned()
        }
    };
    if (-4..15).contains(&exponent) {
        let decimals = usize::try_from(14 - exponent).unwrap_or(0);
        trim(&format!("{value:.decimals$}"))
    } else {
        let sign = if exponent < 0 { '-' } else { '+' };
        format!("{}e{sign}{:02}", trim(mantissa), exponent.abs())
    }
}

/// The text of a number: the real part, and the imaginary one with the suffix.
fn write(z: Complex) -> Result<String, ErrorKind> {
    if !z.re.is_finite() || !z.im.is_finite() {
        return Err(ErrorKind::Num);
    }
    let (re, im) = (general(z.re), general(z.im));
    let imaginary = match im.as_str() {
        "1" => z.suffix.to_string(),
        "-1" => format!("-{}", z.suffix),
        _ => format!("{im}{}", z.suffix),
    };
    Ok(if im == "0" {
        re
    } else if re == "0" {
        imaginary
    } else if im.starts_with('-') {
        format!("{re}{imaginary}")
    } else {
        format!("{re}+{imaginary}")
    })
}

fn unary(args: &mut Args<'_, '_>, calculate: fn(Complex) -> Result<Complex, ErrorKind>) -> Operand {
    let result = argument_at(args, 0).and_then(|z| {
        calculate(z).map(|result| Complex {
            suffix: z.suffix,
            ..result
        })
    });
    match result.and_then(write) {
        Ok(text) => string(text),
        Err(kind) => error(kind),
    }
}

fn measure(args: &mut Args<'_, '_>, calculate: fn(Complex) -> Result<f64, ErrorKind>) -> Operand {
    match argument_at(args, 0).and_then(calculate) {
        Ok(value) => number(value),
        Err(kind) => error(kind),
    }
}

fn part(args: &mut Args<'_, '_>, imaginary: bool) -> Operand {
    match argument_at(args, 0) {
        Ok(z) => number(if imaginary { z.im } else { z.re }),
        Err(kind) => error(kind),
    }
}

fn binary(
    args: &mut Args<'_, '_>,
    calculate: fn(Complex, Complex) -> Result<Complex, ErrorKind>,
) -> Operand {
    match (argument_at(args, 0), argument_at(args, 1)) {
        (Ok(x), Ok(y)) => {
            let suffix = if x.suffix == 'j' || y.suffix == 'j' && x.im == 0.0 {
                'j'
            } else {
                'i'
            };
            match calculate(x, y)
                .map(|z| Complex { suffix, ..z })
                .and_then(write)
            {
                Ok(text) => string(text),
                Err(kind) => error(kind),
            }
        }
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

fn argument(z: Complex) -> Result<f64, ErrorKind> {
    if z.re == 0.0 && z.im == 0.0 {
        Err(invalid_argument())
    } else {
        Ok(fmath::atan2(z.im, z.re))
    }
}

fn root(z: Complex) -> Complex {
    let modulus = fmath::hypot(z.re, z.im);
    // The root of an imaginary number has two parts of the same size.
    if z.re == 0.0 {
        let re = (z.im.abs() / 2.0).sqrt();
        let im = if z.im < 0.0 { -re } else { re };
        Complex { re, im, ..z }
    } else if z.re > 0.0 {
        let re = f64::midpoint(modulus, z.re).sqrt();
        let im = if re == 0.0 { 0.0 } else { z.im / (2.0 * re) };
        Complex { re, im, ..z }
    } else {
        let magnitude = ((modulus - z.re) / 2.0).sqrt();
        let im = if z.im < 0.0 { -magnitude } else { magnitude };
        Complex {
            re: z.im.abs() / (2.0 * magnitude),
            im,
            ..z
        }
    }
}

fn exponential(z: Complex) -> Complex {
    let scale = fmath::exp(z.re);
    Complex {
        re: scale * fmath::cos(z.im),
        im: scale * fmath::sin(z.im),
        ..z
    }
}

fn logarithm(z: Complex) -> Result<Complex, ErrorKind> {
    if z.re == 0.0 && z.im == 0.0 {
        return Err(invalid_argument());
    }
    Ok(Complex {
        re: fmath::ln(fmath::hypot(z.re, z.im)),
        im: fmath::atan2(z.im, z.re),
        ..z
    })
}

fn scaled(z: Complex, divisor: f64) -> Complex {
    Complex {
        re: z.re / divisor,
        im: z.im / divisor,
        ..z
    }
}

fn sine(z: Complex) -> Complex {
    Complex {
        re: fmath::sin(z.re) * fmath::cosh(z.im),
        im: fmath::cos(z.re) * fmath::sinh(z.im),
        ..z
    }
}

fn cosine(z: Complex) -> Complex {
    Complex {
        re: fmath::cos(z.re) * fmath::cosh(z.im),
        im: -(fmath::sin(z.re) * fmath::sinh(z.im)),
        ..z
    }
}

fn tangent(z: Complex) -> Result<Complex, ErrorKind> {
    if z.im == 0.0 {
        return Ok(Complex {
            re: fmath::tan(z.re),
            ..z
        });
    }
    if z.im.abs() > TANGENT_AT_ITS_LIMIT {
        let (re, im) = tangent_at_its_limit(z);
        return Ok(Complex { re, im, ..z });
    }
    let (a, b) = (2.0 * z.re, 2.0 * z.im);
    let denominator = 2.0 * (fmath::powi(fmath::cos(z.re), 2) + fmath::powi(fmath::sinh(z.im), 2));
    if denominator == 0.0 {
        return Err(invalid_argument());
    }
    Ok(Complex {
        re: fmath::sin(a) / denominator,
        im: fmath::sinh(b) / denominator,
        ..z
    })
}

fn cotangent(z: Complex) -> Result<Complex, ErrorKind> {
    if z.im == 0.0 {
        return if fmath::sin(z.re) == 0.0 {
            Err(invalid_argument())
        } else {
            Ok(Complex {
                re: fmath::cos(z.re) / fmath::sin(z.re),
                ..z
            })
        };
    }
    // The inverse of the tangent, divided by the larger of its parts first.
    let (re, im) = if z.im.abs() > TANGENT_AT_ITS_LIMIT {
        tangent_at_its_limit(z)
    } else {
        let (sine, cosine) = (fmath::sin(z.re), fmath::cos(z.re));
        let height = fmath::sinh(z.im);
        let denominator = cosine * cosine + height * height;
        (
            sine * cosine / denominator,
            height * fmath::cosh(z.im) / denominator,
        )
    };
    let (re, im) = if re.abs() >= im.abs() {
        let ratio = im / re;
        let denominator = re + im * ratio;
        (1.0 / denominator, -ratio / denominator)
    } else {
        let ratio = re / im;
        let denominator = re * ratio + im;
        (ratio / denominator, -1.0 / denominator)
    };
    Ok(Complex { re, im, ..z })
}

/// The parts of the tangent of a number whose imaginary part is past [`TANGENT_AT_ITS_LIMIT`].
fn tangent_at_its_limit(z: Complex) -> (f64, f64) {
    let near = 4.0 * fmath::sin(z.re) * fmath::cos(z.re) * fmath::exp(-2.0 * z.im.abs());
    (near, 1.0_f64.copysign(z.im))
}

/// The imaginary part from which the tangent of a complex number is that of the unit, to the
/// precision of a number.
const TANGENT_AT_ITS_LIMIT: f64 = 350.0;

fn hyperbolic_sine(z: Complex) -> Complex {
    Complex {
        re: fmath::sinh(z.re) * fmath::cos(z.im),
        im: fmath::cosh(z.re) * fmath::sin(z.im),
        ..z
    }
}

fn hyperbolic_cosine(z: Complex) -> Complex {
    Complex {
        re: fmath::cosh(z.re) * fmath::cos(z.im),
        im: fmath::sinh(z.re) * fmath::sin(z.im),
        ..z
    }
}

fn divide(x: Complex, y: Complex) -> Result<Complex, ErrorKind> {
    let denominator = y.re * y.re + y.im * y.im;
    if denominator == 0.0 {
        return Err(invalid_argument());
    }
    Ok(Complex {
        re: (x.re * y.re + x.im * y.im) / denominator,
        im: (x.im * y.re - x.re * y.im) / denominator,
        ..x
    })
}

fn multiply(x: Complex, y: Complex) -> Complex {
    Complex {
        re: x.re * y.re - x.im * y.im,
        im: x.re * y.im + x.im * y.re,
        ..x
    }
}

/// `IMSUM` and `IMPRODUCT` over every value of the arguments; an empty text is left out.
fn fold(args: &mut Args<'_, '_>, product: bool) -> Operand {
    let mut total = if product {
        ONE
    } else {
        Complex {
            re: 0.0,
            im: 0.0,
            suffix: 'i',
        }
    };
    let mut suffix: Option<char> = None;
    let mut failure: Option<ErrorKind> = None;
    args.walk(|item| {
        let value: Result<Option<Complex>, ErrorKind> = match item {
            Item::Direct(Value::Number(n)) => Ok(Some(Complex {
                re: *n,
                im: 0.0,
                suffix: 'i',
            })),
            Item::Cell(ValueRef::Number(n)) => Ok(Some(Complex {
                re: n,
                im: 0.0,
                suffix: 'i',
            })),
            Item::Direct(Value::Bool(flag)) => Ok(Some(Complex {
                re: f64::from(u8::from(*flag)),
                im: 0.0,
                suffix: 'i',
            })),
            Item::Cell(ValueRef::Bool(flag)) => Ok(Some(Complex {
                re: f64::from(u8::from(flag)),
                im: 0.0,
                suffix: 'i',
            })),
            Item::Direct(Value::Text(text)) => {
                if text.is_empty() {
                    Ok(None)
                } else {
                    parse(text).map(Some)
                }
            }
            Item::Cell(ValueRef::Text(text)) => {
                if text.is_empty() {
                    Ok(None)
                } else {
                    parse(text).map(Some)
                }
            }
            Item::Direct(Value::Error(kind)) => Err(kind.clone()),
            Item::Cell(ValueRef::Error(kind)) => Err(kind),
            Item::Direct(_) | Item::Cell(ValueRef::Empty) => Ok(None),
        };
        match value {
            Ok(Some(z)) => {
                if z.im != 0.0 || z.suffix == 'j' {
                    suffix.get_or_insert(z.suffix);
                }
                total = if product {
                    multiply(total, z)
                } else {
                    Complex {
                        re: total.re + z.re,
                        im: total.im + z.im,
                        ..total
                    }
                };
            }
            Ok(None) => {}
            Err(kind) => {
                failure.get_or_insert(kind);
            }
        }
    });
    if let Some(kind) = failure {
        return error(kind);
    }
    total.suffix = suffix.unwrap_or('i');
    write(total).map_or_else(error, string)
}

fn power(args: &mut Args<'_, '_>) -> Operand {
    let z = match argument_at(args, 0) {
        Ok(z) => z,
        Err(kind) => return error(kind),
    };
    let exponent = match args.number(1) {
        Ok(exponent) => exponent,
        Err(kind) => return error(kind),
    };
    if z.re == 0.0 && z.im == 0.0 {
        return if exponent > 0.0 {
            string("0".to_owned())
        } else {
            error(invalid_argument())
        };
    }
    let modulus = fmath::exp(exponent * fmath::ln(fmath::hypot(z.re, z.im)));
    let angle = fmath::atan2(z.im, z.re) * exponent;
    let result = Complex {
        re: modulus * fmath::cos(angle),
        im: modulus * fmath::sin(angle),
        ..z
    };
    write(result).map_or_else(error, string)
}

fn construct(args: &mut Args<'_, '_>) -> Operand {
    let (re, im) = match (args.number(0), args.number(1)) {
        (Ok(re), Ok(im)) => (re, im),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let suffix = if args.len() > 2 {
        match args.scalar(2) {
            Value::Text(text) if &*text == "i" || text.is_empty() => 'i',
            Value::Text(text) if &*text == "j" => 'j',
            Value::Error(kind) => return error(kind),
            _ => return error(invalid_argument()),
        }
    } else {
        'i'
    };
    write(Complex { re, im, suffix }).map_or_else(error, string)
}
