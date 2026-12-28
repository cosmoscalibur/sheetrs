//! The logical and information functions of the catalog.

use sheetrs_core::{ErrorKind, Value};

use super::{Args, Operand, Run, boolean, error, number};
use crate::eval::{number_of, owned, same};

/// The number of arguments and the calculation of the function called `name`, when it is a
/// logical or an information one.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "NOT" => (1, 1, not),
        "XOR" => (1, super::MANY, xor),
        "NA" => (0, 0, |_| error(ErrorKind::Na)),
        "SWITCH" => (3, super::MANY, switch),
        "IFNA" => (2, 2, ifna),
        "ISERR" => (1, 1, |a| {
            is(
                a,
                |v| matches!(v, Value::Error(kind) if *kind != ErrorKind::Na),
            )
        }),
        "ISERROR" => (1, 1, |a| is(a, |v| matches!(v, Value::Error(_)))),
        "ISNA" => (1, 1, |a| {
            is(a, |v| matches!(v, Value::Error(ErrorKind::Na)))
        }),
        "ISTEXT" => (1, 1, |a| is(a, |v| matches!(v, Value::Text(_)))),
        "ISNONTEXT" => (1, 1, |a| is(a, |v| !matches!(v, Value::Text(_)))),
        "ISLOGICAL" => (1, 1, |a| is(a, |v| matches!(v, Value::Bool(_)))),
        "ISREF" => (1, 1, isref),
        "ISEVEN" | "ISEVEN_ADD" => (1, 1, |a| parity(a, true)),
        "ISODD" | "ISODD_ADD" => (1, 1, |a| parity(a, false)),
        "N" => (1, 1, n),
        "TYPE" => (1, 1, type_of),
        _ => return None,
    })
}

/// Whether the function of the catalog called `name` is calculated for each item of an array.
pub(super) fn maps(name: &str) -> bool {
    matches!(
        name,
        "NOT"
            | "ISERR"
            | "ISERROR"
            | "ISNA"
            | "ISTEXT"
            | "ISNONTEXT"
            | "ISLOGICAL"
            | "ISEVEN"
            | "ISODD"
            | "N"
    )
}

fn is(args: &mut Args<'_, '_>, test: fn(&Value) -> bool) -> Operand {
    boolean(test(&args.scalar(0)))
}

fn not(args: &mut Args<'_, '_>) -> Operand {
    // A text that is not a number in an array written in the call is true, so its negation is false.
    if let Operand::Array(array) = args.operand(0)
        && let Some(Value::Text(text)) = array.values.first()
        && crate::eval::text_number(text).is_none()
    {
        return boolean(false);
    }
    match args.scalar(0) {
        Value::Error(kind) => error(kind),
        Value::Empty | Value::EmptyResult => boolean(true),
        value => match number_of(&value) {
            Ok(x) => boolean(same(x, 0.0)),
            Err(kind) => error(kind),
        },
    }
}

/// `XOR`: whether an odd number of the numbers and booleans it reads are not 0.
fn xor(args: &mut Args<'_, '_>) -> Operand {
    let mut count = 0_u32;
    let mut seen = false;
    let mut failure: Option<ErrorKind> = None;
    let mut text_in_array = false;
    for at in 0..args.len() {
        let operand = args.operand(at);
        let mut take = |value: Value, direct: bool| match value {
            Value::Error(kind) => {
                failure.get_or_insert(kind);
            }
            Value::Text(_) if direct => {
                failure.get_or_insert(ErrorKind::Value);
            }
            Value::Text(_) | Value::Empty | Value::EmptyResult => {}
            other => {
                if let Ok(x) = number_of(&other) {
                    seen = true;
                    count += u32::from(!same(x, 0.0));
                }
            }
        };
        match operand {
            Operand::Scalar(value) => take(value, true),
            Operand::Array(array) => {
                text_in_array |= array.values.iter().any(|v| matches!(v, Value::Text(_)));
                for value in array.values {
                    take(value, false);
                }
            }
            Operand::Area(area) => super::each_cell(args.site, area, &mut |item| {
                if let super::Item::Cell(cell) = item {
                    take(owned(cell), false);
                }
            }),
            Operand::Areas(areas) => {
                for area in areas {
                    super::each_cell(args.site, area, &mut |item| {
                        if let super::Item::Cell(cell) = item {
                            take(owned(cell), false);
                        }
                    });
                }
            }
        }
    }
    if text_in_array {
        return error(ErrorKind::Other("Err:502".into()));
    }
    match failure {
        Some(kind) => error(kind),
        None if !seen => error(ErrorKind::Value),
        None => boolean(count % 2 == 1),
    }
}

fn ifna(args: &mut Args<'_, '_>) -> Operand {
    if args.missing[0] {
        return error(ErrorKind::Other("Err:518".into()));
    }
    let first = args.operand(0);
    if let Value::Error(ErrorKind::Na) = args.site.scalar(first.clone()) {
        args.take(1)
    } else {
        args.frame.taken = Some(0);
        first
    }
}

fn isref(args: &mut Args<'_, '_>) -> Operand {
    boolean(matches!(
        args.operand(0),
        Operand::Area(_) | Operand::Areas(_)
    ))
}

fn parity(args: &mut Args<'_, '_>, even: bool) -> Operand {
    match args.scalar(0) {
        Value::Error(kind) => error(kind),
        Value::Text(_) | Value::Empty => error(ErrorKind::Other("Err:504".into())),
        value => match number_of(&value) {
            Ok(x) => boolean((x.trunc() % 2.0 == 0.0) == even),
            Err(kind) => error(kind),
        },
    }
}

fn n(args: &mut Args<'_, '_>) -> Operand {
    match args.scalar(0) {
        Value::Error(kind) => error(kind),
        Value::Number(x) => number(x),
        Value::Bool(flag) => number(f64::from(u8::from(flag))),
        Value::EmptyResult | Value::Empty | Value::Text(_) => number(0.0),
    }
}

fn type_of(args: &mut Args<'_, '_>) -> Operand {
    let operand = args.operand(0);
    let from_cell = matches!(operand, Operand::Area(_));
    if matches!(operand, Operand::Array(_)) {
        return number(64.0);
    }
    number(match args.site.scalar(operand) {
        Value::Error(ErrorKind::Value) if from_cell => return error(ErrorKind::Value),
        Value::Error(_) => 16.0,
        Value::Text(_) => 2.0,
        Value::Bool(_) if from_cell => 8.0,
        _ => 1.0,
    })
}

/// Whether two values are the same for `SWITCH`: numbers by value, texts without regard to case.
fn equal(a: &Value, b: &Value) -> bool {
    match (a, b) {
        (Value::Text(x), Value::Text(y)) => x.to_lowercase() == y.to_lowercase(),
        _ => match (number_of(a), number_of(b)) {
            (Ok(x), Ok(y)) => same(x, y),
            _ => false,
        },
    }
}

fn switch(args: &mut Args<'_, '_>) -> Operand {
    let expression = args.scalar(0);
    if let Value::Error(kind) = expression {
        return error(kind);
    }
    let mut at = 1;
    // A number compared with a text that is not a number leaves `#VALUE!` for the end, until a
    // later case is compared as it should.
    let mut incomparable = false;
    while at + 1 < args.len() {
        let case = args.scalar(at);
        if let Value::Error(kind) = case {
            return error(kind);
        }
        incomparable = matches!(expression, Value::Number(_))
            && matches!(&case, Value::Text(text) if crate::eval::text_number(text).is_none());
        // The number 0 stops at once.
        if incomparable && matches!(expression, Value::Number(n) if same(n, 0.0)) {
            return error(ErrorKind::Value);
        }
        if equal(&expression, &case) {
            return args.take(at + 1);
        }
        at += 2;
    }
    if at < args.len() {
        args.take(at)
    } else if incomparable {
        error(ErrorKind::Value)
    } else {
        error(ErrorKind::Na)
    }
}
