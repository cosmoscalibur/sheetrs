//! The functions of the catalog that give random numbers.

use std::cell::Cell;
#[cfg(not(all(target_arch = "wasm32", target_os = "unknown")))]
use std::time::{SystemTime, UNIX_EPOCH};

use sheetrs_core::ErrorKind;

use crate::eval::Site;

use super::matrix::numbers_matrix;
use super::{Args, Operand, Run, error, number};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "RAND" | "RAND.NV" => (0, 0, |args| number(next(args.site))),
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
    /// The calls of a random function in the cell being calculated, which an injected seed counts.
    static CALLS: Cell<u64> = const { Cell::new(0) };
}

/// The count of the calls of the random functions of the cell being calculated, which is the one
/// of the cell that was being calculated when the calculation of another one inside it ends.
pub(crate) struct CellScope(u64);

impl Drop for CellScope {
    fn drop(&mut self) {
        CALLS.with(|calls| calls.set(self.0));
    }
}

/// Starts counting the calls of the random functions of a cell, so that with a seed the numbers of
/// a cell are the same each time it is calculated.
pub(crate) fn begin_cell() -> CellScope {
    CellScope(CALLS.with(|calls| calls.replace(0)))
}

/// The next number from the generator of a seed: it depends on the seed, the cell and the number of
/// calls in it, and on nothing else, so that it does not depend on the order of the calculation.
fn injected(seed: u64, site: &Site<'_>) -> f64 {
    let call = CALLS.with(|calls| {
        let call = calls.get();
        calls.set(call + 1);
        call
    });
    let mut state = seed
        ^ (site.sheet as u64).wrapping_mul(0x9E37_79B9_7F4A_7C15)
        ^ u64::from(site.cell.row).wrapping_mul(0xC2B2_AE3D_27D4_EB4F)
        ^ u64::from(site.cell.col).wrapping_mul(0x1656_67B1_9E37_79F9)
        ^ call.wrapping_mul(0x27D4_EB2F_1656_67C5);
    // splitmix64
    state = state.wrapping_add(0x9E37_79B9_7F4A_7C15);
    let mut z = state;
    z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
    z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
    z ^= z >> 31;
    let bits = u32::try_from(z >> 32).unwrap_or(0);
    let low = u32::try_from((z >> 11) & 0x1F_FFFF).unwrap_or(0);
    (f64::from(bits) * 2_097_152.0 + f64::from(low)) / 9_007_199_254_740_992.0
}

/// The nanoseconds since the Unix epoch, or 0 where the clock is not readable. A browser target has
/// no clock that the standard library reads (`SystemTime::now` panics there).
#[cfg(not(all(target_arch = "wasm32", target_os = "unknown")))]
fn clock_nanos() -> u128 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map_or(0, |elapsed| elapsed.as_nanos())
}

#[cfg(all(target_arch = "wasm32", target_os = "unknown"))]
fn clock_nanos() -> u128 {
    0
}

fn seed() -> u64 {
    let nanos = clock_nanos();
    // The low bits of the clock, spread by an odd multiplier so a state is never zero.
    u64::try_from(nanos & u128::from(u64::MAX)).unwrap_or(1) | 1
}

/// The next random number in `[0, 1)`: from the seed of the workbook when it has one, else by
/// xorshift from the clock. A browser target without a seed takes the moment of the calculation as
/// one, so the numbers of a cell are the same for the same moment.
fn next(site: &Site<'_>) -> f64 {
    let browser = cfg!(all(target_arch = "wasm32", target_os = "unknown"));
    let seed = site.workbook.environment().seed;
    if let Some(seed) = seed.or_else(|| browser.then(|| site.now.to_bits())) {
        return injected(seed, site);
    }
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
fn whole_between(site: &Site<'_>, low: f64, high: f64) -> f64 {
    let (first, last) = (low.ceil(), high.floor());
    first + (next(site) * (last - first + 1.0)).floor()
}

fn between(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), args.number(1)) {
        (Ok(low), Ok(high)) => {
            if low > high {
                error(ErrorKind::Other(super::INVALID_ARGUMENT.into()))
            } else {
                super::finite(whole_between(args.site, low, high))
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
            .is_none_or(|cells| cells > super::MAX_FORMULA_ARRAY_CELLS)
        {
            return Err(invalid());
        }
        let site = args.site;
        let numbers: Vec<f64> = (0..rows * columns)
            .map(|_| {
                if whole {
                    whole_between(site, low, high)
                } else {
                    low + next(site) * (high - low)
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
