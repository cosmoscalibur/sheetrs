//! The Bessel functions of the catalog.

use crate::fmath;
use sheetrs_core::ErrorKind;

use super::{Args, Operand, Run, error, finite};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "BESSELI" => (2, 2, |a| bessel(a, Kind::ModifiedFirst)),
        "BESSELJ" => (2, 2, |a| bessel(a, Kind::First)),
        "BESSELK" => (2, 2, |a| bessel(a, Kind::ModifiedSecond)),
        "BESSELY" => (2, 2, |a| bessel(a, Kind::Second)),
        _ => return None,
    })
}

pub(super) fn analysis(name: &str) -> bool {
    matches!(name, "BESSELI" | "BESSELJ" | "BESSELK" | "BESSELY")
}

#[derive(Clone, Copy)]
enum Kind {
    ModifiedFirst,
    First,
    ModifiedSecond,
    Second,
}

fn invalid() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

fn bessel(args: &mut Args<'_, '_>, kind: Kind) -> Operand {
    let (x, order) = match (args.number(0), args.number(1)) {
        (Ok(x), Ok(order)) => (x, order.trunc()),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    if order < 0.0 || order > 1e6 || !x.is_finite() {
        return error(invalid());
    }
    let n = super::whole(order);
    let value = match kind {
        Kind::ModifiedFirst => modified_first(x, n),
        Kind::First => first(x, n),
        Kind::ModifiedSecond if x > 0.0 => {
            let value = modified_second(x, n);
            if !value.is_finite() {
                return error(invalid());
            }
            value
        }
        Kind::Second if x > 0.0 => second(x, n),
        Kind::ModifiedSecond | Kind::Second => return error(invalid()),
    };
    finite(value)
}

fn count(n: usize) -> f64 {
    crate::numbers::float(i64::try_from(n).unwrap_or(i64::MAX))
}

/// The series `I_n(x) = sum (x/2)^(n+2k) / (k! (n+k)!)`.
fn modified_first(x: f64, n: usize) -> f64 {
    let half = x.abs() / 2.0;
    let mut term = if n <= 170 {
        let factorial: f64 = (1..=n).map(count).product();
        fmath::powi(half, i32::try_from(n).unwrap_or(i32::MAX)) / factorial
    } else {
        (1..=n).fold(1.0, |product, i| product * half / count(i))
    };
    let mut sum = term;
    let square = half * half;
    for k in 1..500 {
        term *= square / (count(k) * count(n + k));
        sum += term;
        if term < sum * 1e-17 {
            break;
        }
    }
    if x < 0.0 && n % 2 == 1 { -sum } else { sum }
}

/// `J_n(x)` by the series for small `x` and Miller's backward recurrence otherwise.
fn first(x: f64, n: usize) -> f64 {
    let ax = x.abs();
    let sign = if x < 0.0 && n % 2 == 1 { -1.0 } else { 1.0 };
    if ax == 0.0 {
        return if n == 0 { 1.0 } else { 0.0 };
    }
    if ax < 1.0 {
        let half = ax / 2.0;
        let mut term = 1.0;
        for i in 1..=n {
            term *= half / count(i);
        }
        let mut sum = term;
        let square = half * half;
        for k in 1..500 {
            term *= -square / (count(k) * count(n + k));
            sum += term;
            if term.abs() < sum.abs() * 1e-17 {
                break;
            }
        }
        return sign * sum;
    }
    if ax > 1e5 {
        let phase = ax - (count(n) / 2.0 + 0.25) * std::f64::consts::PI;
        return sign * (2.0 / (std::f64::consts::PI * ax)).sqrt() * fmath::cos(phase);
    }
    let top = n.max(super::whole(ax));
    let start = 2 * ((top + 20 + super::whole((40.0 * count(top)).sqrt())) / 2);
    let (mut above, mut here) = (0.0_f64, 1e-300_f64);
    let (mut result, mut total) = (0.0, 0.0);
    for k in (1..=start).rev() {
        let below = 2.0 * count(k) / ax * here - above;
        above = here;
        here = below;
        if here.abs() > 1e250 {
            here *= 1e-250;
            above *= 1e-250;
            result *= 1e-250;
            total *= 1e-250;
        }
        if k - 1 == n {
            result = here;
        }
        if (k - 1) % 2 == 0 && k >= 2 {
            total += 2.0 * here;
        }
    }
    // The sum J_0 + 2 (J_2 + J_4 + ...) is 1: `total` holds twice the even terms from J_2 up.
    sign * result / (total + here)
}

/// `K_n(x)` from the polynomial approximations of `K_0` and `K_1`, by the upward recurrence.
fn modified_second(x: f64, n: usize) -> f64 {
    let k0 = if x <= 2.0 {
        let y = x * x / 4.0;
        -fmath::ln(x / 2.0) * modified_first(x, 0)
            + (-57_721_566.0 / 1e8
                + y * (0.422_784_20
                    + y * (0.230_697_56
                        + y * (0.348_859_0e-1
                            + y * (0.262_698e-2 + y * (0.107_50e-3 + y * 0.74e-5))))))
    } else {
        let y = 2.0 / x;
        (fmath::exp(-x) / x.sqrt())
            * (1.253_314_14
                + y * (-0.783_235_8e-1
                    + y * (0.218_956_8e-1
                        + y * (-0.106_244_6e-1
                            + y * (0.587_872e-2 + y * (-0.251_540e-2 + y * 0.532_08e-3))))))
    };
    if n == 0 {
        return k0;
    }
    let k1 = if x <= 2.0 {
        let y = x * x / 4.0;
        fmath::ln(x / 2.0) * modified_first(x, 1)
            + (1.0 / x)
                * (1.0
                    + y * (0.154_431_44
                        + y * (-0.672_785_79
                            + y * (-0.181_568_97
                                + y * (-0.191_940_2e-1
                                    + y * (-0.110_404e-2 + y * (-0.468_6e-4)))))))
    } else {
        let y = 2.0 / x;
        (fmath::exp(-x) / x.sqrt())
            * (1.253_314_14
                + y * (0.234_986_19
                    + y * (-0.365_562_0e-1
                        + y * (0.150_426_8e-1
                            + y * (-0.780_353e-2 + y * (0.325_614e-2 + y * (-0.682_45e-3)))))))
    };
    let step = 2.0 / x;
    let (mut below, mut here) = (k0, k1);
    for k in 1..n {
        let next = below + count(k) * step * here;
        below = here;
        here = next;
    }
    here
}

/// `Y_0` and `Y_1` of a positive `x`: the series for small `x`, the asymptotic expansion for
/// large.
fn second_pair(x: f64) -> (f64, f64) {
    let pi = std::f64::consts::PI;
    if x > 25.0 {
        let (p0, q0) = hankel(x, 0.0);
        let (p1, q1) = hankel(x, 1.0);
        let scale = (2.0 / (pi * x)).sqrt();
        let chi0 = x - 0.25 * pi;
        let chi1 = x - 0.75 * pi;
        return (
            scale * (p0 * fmath::sin(chi0) + q0 * fmath::cos(chi0)),
            scale * (p1 * fmath::sin(chi1) + q1 * fmath::cos(chi1)),
        );
    }
    let euler = std::f64::consts::EULER_GAMMA;
    let half = x / 2.0;
    let square = half * half;
    let log = (fmath::ln(half) + euler) * 2.0 / pi;
    // Y_0
    let mut term = 1.0;
    let mut harmonic = 0.0;
    let mut sum0 = 0.0;
    for k in 1..200 {
        term *= -square / (count(k) * count(k));
        harmonic += 1.0 / count(k);
        sum0 += term * -harmonic;
        if (term * harmonic).abs() < 1e-18 {
            break;
        }
    }
    let y0 = log * first(x, 0) + 2.0 / pi * sum0;
    // Y_1
    let mut term = half;
    let mut sum1 = 0.0;
    let mut h_k = 0.0;
    let mut h_k1 = 1.0;
    sum1 += term * (h_k + h_k1);
    for k in 1..200 {
        term *= -square / (count(k) * count(k + 1));
        h_k += 1.0 / count(k);
        h_k1 += 1.0 / count(k + 1);
        sum1 += term * (h_k + h_k1);
        if (term * (h_k + h_k1)).abs() < 1e-18 {
            break;
        }
    }
    let y1 = -2.0 / (pi * x) + log * first(x, 1) - (1.0 / pi) * sum1;
    (y0, y1)
}

/// The asymptotic series `P` and `Q` of the Hankel expansion for the order `nu` (0 or 1).
fn hankel(x: f64, nu: f64) -> (f64, f64) {
    let mu = 4.0 * nu * nu;
    let (mut p, mut q) = (1.0, 0.0);
    let mut term = 1.0;
    for index in 1..40_i32 {
        let k = f64::from(index);
        term *= (mu - fmath::powi(2.0 * k - 1.0, 2)) / (k * 8.0 * x);
        let negative = (index / 2) % 2 == 1;
        if index % 2 == 1 {
            q += if negative { -term } else { term };
        } else {
            p += if negative { -term } else { term };
        }
        if term.abs() < 1e-17 {
            break;
        }
    }
    (p, q)
}

fn second(x: f64, n: usize) -> f64 {
    let (y0, y1) = second_pair(x);
    if n == 0 {
        return y0;
    }
    let (mut below, mut here) = (y0, y1);
    for k in 1..n {
        let next = 2.0 * count(k) / x * here - below;
        below = here;
        here = next;
    }
    here
}
