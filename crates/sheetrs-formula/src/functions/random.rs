//! The functions of the catalog that give random numbers.

use std::cell::Cell;
use std::time::{SystemTime, UNIX_EPOCH};

use sheetrs_core::ErrorKind;

use super::matrix::numbers_matrix;
use super::{Args, Operand, Run, error, number};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "RAND" | "RAND.NV" => (0, 0, |_| number(next())),
        "RANDBETWEEN" | "RANDBETWEEN.NV" => (2, 2, between),
        "RANDARRAY" => (1, 5, array),
        _ => return None,
    })
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    matches!(name, "RANDBETWEEN" | "RANDBETWEEN.NV" | "RANDARRAY")
}

thread_local! {
    static STATE: Cell<u64> = Cell::new(seed());
}

fn seed() -> u64 {
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map_or(0, |elapsed| elapsed.as_nanos());
    // The low bits of the clock, spread by an odd multiplier so a state is never zero.
    u64::try_from(nanos & u128::from(u64::MAX)).unwrap_or(1) | 1
}

/// The next random number in `[0, 1)`, by xorshift.
fn next() -> f64 {
    STATE.with(|state| {
        let mut x = state.get();
        x ^= x << 13;
        x ^= x >> 7;
        x ^= x << 17;
        state.set(x);
        // The 53 high bits make the fraction of a double.
        let bits = u32::try_from(x >> 32).unwrap_or(0);
        let low = u32::try_from((x >> 11) & 0x1F_FFFF).unwrap_or(0);
        (f64::from(bits) * 2_097_152.0 + f64::from(low)) / 9_007_199_254_740_992.0
    })
}

/// A whole number between `low` and `high`, taken from the first whole number at or above `low` to
/// the last at or below `high`.
fn whole_between(low: f64, high: f64) -> f64 {
    let (first, last) = (low.ceil(), high.floor());
    first + (next() * (last - first + 1.0)).floor()
}

fn between(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), args.number(1)) {
        (Ok(low), Ok(high)) => {
            if low > high {
                error(ErrorKind::Other(super::INVALID_ARGUMENT.into()))
            } else {
                super::finite(whole_between(low, high))
            }
        }
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

/// The value of the optional argument `at`, or `default` when it is missing.
fn optional(args: &mut Args<'_, '_>, at: usize, default: f64) -> Result<f64, ErrorKind> {
    if at < args.len() && !args.missing[at] {
        args.number(at)
    } else {
        Ok(default)
    }
}

fn array(args: &mut Args<'_, '_>) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let invalid = || ErrorKind::Other(super::INVALID_ARGUMENT.into());
        let rows = optional(args, 0, 1.0)?.trunc();
        let columns = optional(args, 1, 1.0)?.trunc();
        let (low, high) = (optional(args, 2, 0.0)?, optional(args, 3, 1.0)?);
        let whole = optional(args, 4, 0.0)? != 0.0;
        if !(1.0..=1e7).contains(&rows) || !(1.0..=1e7).contains(&columns) || low > high {
            return Err(invalid());
        }
        let (rows, columns) = (super::whole(rows), super::whole(columns));
        if rows
            .checked_mul(columns)
            .is_none_or(|cells| cells > 10_000_000)
        {
            return Err(invalid());
        }
        let numbers: Vec<f64> = (0..rows * columns)
            .map(|_| {
                if whole {
                    whole_between(low, high)
                } else {
                    low + next() * (high - low)
                }
            })
            .collect();
        if numbers.iter().any(|n| !n.is_finite()) {
            return Err(ErrorKind::Num);
        }
        Ok(numbers_matrix(rows, columns, numbers))
    };
    build(args).unwrap_or_else(error)
}
