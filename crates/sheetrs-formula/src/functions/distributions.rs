//! The distributions of probability of the catalog, and the error function they rest on.

use crate::fmath;
use sheetrs_core::{ErrorKind, Value};

use super::special::{beta_inc, gamma, gamma_p, gamma_q, invert, ln_gamma};
use super::{Args, Operand, Run, error, finite, number};
use crate::eval::{number_of, same};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "ERF" => (1, 2, error_function),
        "ERF.PRECISE" => (1, 1, |a| unary(a, erf)),
        "ERFC" | "ERFC.PRECISE" => (1, 1, |a| unary(a, erfc)),
        "NORMSDIST" => (1, 1, |a| unary(a, normal_cdf)),
        "NORM.S.DIST" => (2, 2, standard_normal),
        "GAUSS" => (1, 1, |a| unary(a, |x| normal_cdf(x) - 0.5)),
        "PHI" => (1, 1, |a| unary(a, normal_pdf)),
        "NORM.DIST" | "NORMDIST" => (4, 4, normal),
        "NORM.S.INV" | "NORMSINV" => (1, 1, |a| probability(a, 0.0, 1.0)),
        "NORM.INV" | "NORMINV" => (3, 3, inverse_normal),
        "CONFIDENCE" | "CONFIDENCE.NORM" => (3, 3, confidence),
        "GAMMALN" | "GAMMALN.PRECISE" => (1, 1, |a| {
            positive(a, |x| {
                if same(x, 1.0) || same(x, 2.0) {
                    0.0
                } else {
                    ln_gamma(x)
                }
            })
        }),
        "GAMMA" => (1, 1, gamma_function),
        "GAMMA.DIST" => (4, 4, |a| gamma_distribution(a, false)),
        "GAMMADIST" => (4, 4, |a| gamma_distribution(a, true)),
        "GAMMA.INV" | "GAMMAINV" => (3, 3, gamma_inverse),
        "CHISQ.DIST" => (3, 3, |a| chi_squared(a, false, false)),
        "CHISQDIST" => (3, 3, |a| chi_squared(a, false, true)),
        "CHISQ.DIST.RT" => (2, 2, |a| chi_squared(a, true, false)),
        "CHIDIST" => (2, 2, |a| chi_squared(a, true, true)),
        "CHISQ.INV" | "CHISQINV" => (2, 2, |a| chi_squared_inverse(a, false)),
        "CHISQ.INV.RT" | "CHIINV" => (2, 2, |a| chi_squared_inverse(a, true)),
        "BETA.DIST" => (4, 6, |a| beta_distribution(a, true)),
        "BETADIST" => (3, 5, |a| beta_distribution(a, false)),
        "BETA.INV" | "BETAINV" => (3, 5, beta_inverse),
        "T.DIST" => (3, 3, t_distribution),
        "T.DIST.RT" => (2, 2, |a| t_tail(a, 1)),
        "T.DIST.2T" => (2, 2, |a| t_tail(a, 2)),
        "TDIST" => (3, 3, t_tails),
        "T.INV" => (2, 2, |a| t_inverse(a, false)),
        "T.INV.2T" | "TINV" => (2, 2, |a| t_inverse(a, true)),
        "F.DIST" => (4, 4, f_distribution),
        "F.DIST.RT" | "FDIST" => (3, 3, |a| f_tail(a)),
        "F.INV" => (3, 3, |a| f_inverse(a, false)),
        "F.INV.RT" | "FINV" => (3, 3, |a| f_inverse(a, true)),
        "BINOM.DIST" | "BINOMDIST" => (4, 4, binomial),
        "BINOM.INV" | "CRITBINOM" => (3, 3, binomial_inverse),
        "NEGBINOM.DIST" => (4, 4, negative_binomial),
        "NEGBINOMDIST" => (3, 3, |a| negative_binomial_probability(a)),
        "POISSON.DIST" | "POISSON" => (3, 3, poisson),
        "EXPON.DIST" => (3, 3, |a| exponential(a, false)),
        "EXPONDIST" => (3, 3, |a| exponential(a, true)),
        "WEIBULL.DIST" | "WEIBULL" => (4, 4, weibull),
        "LOGNORM.DIST" => (4, 4, |a| log_normal(a, false)),
        "LOGNORMDIST" => (3, 4, |a| log_normal(a, true)),
        "LOGNORM.INV" | "LOGINV" => (3, 3, log_normal_inverse),
        "HYPGEOM.DIST" | "HYPGEOMDIST" => (4, 5, hypergeometric),
        _ => return None,
    })
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    matches!(name, "ERF" | "ERFC" | "ERF.PRECISE" | "ERFC.PRECISE")
}

/// The numbers of the arguments `0..count`, or the first error.
fn numbers<const N: usize>(args: &mut Args<'_, '_>) -> Result<[f64; N], ErrorKind> {
    let mut values = [0.0; N];
    for (at, value) in values.iter_mut().enumerate() {
        *value = args.number(at)?;
    }
    Ok(values)
}

fn invalid() -> Operand {
    error(invalid_argument())
}

fn positive(args: &mut Args<'_, '_>, calculate: fn(f64) -> f64) -> Operand {
    match args.number(0) {
        Ok(x) if x <= 0.0 => invalid(),
        Ok(x) => finite(calculate(x)),
        Err(kind) => error(kind),
    }
}

fn gamma_function(args: &mut Args<'_, '_>) -> Operand {
    match args.number(0) {
        Ok(x) if x <= 0.0 && x.fract() == 0.0 => invalid(),
        Ok(x) => finite(gamma(x)),
        Err(kind) => error(kind),
    }
}

/// A distribution whose first three arguments are the value and two parameters, and the fourth
/// asks for the cumulative one.
fn with_flag(
    args: &mut Args<'_, '_>,
    calculate: fn(f64, f64, f64, bool) -> Option<f64>,
) -> Operand {
    let values = numbers::<3>(args);
    let cumulative = flag(args, 3);
    match (values, cumulative) {
        (Ok([x, a, b]), Ok(cumulative)) => {
            calculate(x, a, b, cumulative).map_or_else(invalid, finite)
        }
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

fn gamma_distribution(args: &mut Args<'_, '_>, clamped: bool) -> Operand {
    let values = numbers::<3>(args);
    let cumulative = flag(args, 3);
    match (values, cumulative) {
        (Ok([x, alpha, beta]), Ok(cumulative)) => {
            if alpha <= 0.0 || beta <= 0.0 || (x < 0.0 && !(clamped && cumulative)) {
                return invalid();
            }
            if x < 0.0 {
                return number(0.0);
            }
            if x == 0.0 && !cumulative && alpha < 1.0 {
                return error(ErrorKind::DivZero);
            }
            finite(if cumulative {
                gamma_p(alpha, x / beta)
            } else if x == 0.0 {
                if same(alpha, 1.0) { 1.0 / beta } else { 0.0 }
            } else {
                fmath::exp(
                    (alpha - 1.0) * fmath::ln(x)
                        - x / beta
                        - alpha * fmath::ln(beta)
                        - ln_gamma(alpha),
                )
            })
        }
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

fn gamma_inverse(args: &mut Args<'_, '_>) -> Operand {
    match numbers::<3>(args) {
        Ok([p, alpha, beta]) => {
            if p < 0.0 || p >= 1.0 || alpha <= 0.0 || beta <= 0.0 {
                return invalid();
            }
            if p == 0.0 {
                return number(0.0);
            }
            finite(invert(
                |x| gamma_p(alpha, x / beta),
                p,
                0.0,
                alpha * beta + 1.0,
            ))
        }
        Err(kind) => error(kind),
    }
}

fn chi_squared(args: &mut Args<'_, '_>, right: bool, clamped: bool) -> Operand {
    let x = args.number(0);
    let df = args.number(1);
    let cumulative = if right { Ok(true) } else { flag(args, 2) };
    match (x, df, cumulative) {
        (Ok(x), Ok(df), Ok(cumulative)) => {
            let df = df.trunc();
            if df < 1.0 || df > 1e10 || (x < 0.0 && !clamped) {
                return invalid();
            }
            if x < 0.0 || (x == 0.0 && !cumulative && !right) {
                return number(if right { 1.0 } else { 0.0 });
            }
            finite(if right {
                gamma_q(df / 2.0, x / 2.0)
            } else if cumulative {
                gamma_p(df / 2.0, x / 2.0)
            } else {
                fmath::exp(
                    (df / 2.0 - 1.0) * fmath::ln(x)
                        - x / 2.0
                        - df / 2.0 * fmath::ln(2.0_f64)
                        - ln_gamma(df / 2.0),
                )
            })
        }
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => error(kind),
    }
}

fn chi_squared_inverse(args: &mut Args<'_, '_>, right: bool) -> Operand {
    match numbers::<2>(args) {
        Ok([p, df]) => {
            let df = df.trunc();
            if p < 0.0 || p > 1.0 || df < 1.0 || (right && same(p, 0.0)) || (!right && same(p, 1.0))
            {
                return invalid();
            }
            let target = if right { 1.0 - p } else { p };
            if target <= 0.0 {
                return number(0.0);
            }
            finite(invert(
                |x| gamma_p(df / 2.0, x / 2.0),
                target,
                0.0,
                df + 1.0,
            ))
        }
        Err(kind) => error(kind),
    }
}

/// The bounds `[low, high]` of a beta distribution from the arguments at `at` and `at + 1`.
fn bounds(args: &mut Args<'_, '_>, at: usize) -> Result<(f64, f64), ErrorKind> {
    let low = if args.len() > at && !args.missing[at] {
        args.number(at)?
    } else {
        0.0
    };
    let high = if args.len() > at + 1 && !args.missing[at + 1] {
        args.number(at + 1)?
    } else {
        1.0
    };
    Ok((low, high))
}

fn beta_distribution(args: &mut Args<'_, '_>, flagged: bool) -> Operand {
    let values = numbers::<3>(args);
    let cumulative = if flagged { flag(args, 3) } else { Ok(true) };
    let (low, high) = match bounds(args, if flagged { 4 } else { 3 }) {
        Ok(bounds) => bounds,
        Err(kind) => return error(kind),
    };
    match (values, cumulative) {
        (Ok([x, a, b]), Ok(cumulative)) => {
            if a <= 0.0 || b <= 0.0 || low >= high {
                return invalid();
            }
            if x < low || x > high {
                return if flagged {
                    invalid()
                } else {
                    number(if x < low { 0.0 } else { 1.0 })
                };
            }
            let u = (x - low) / (high - low);
            finite(if cumulative {
                beta_inc(u, a, b)
            } else {
                fmath::powf(u, a - 1.0)
                    * fmath::powf(1.0 - u, b - 1.0)
                    * fmath::exp(ln_gamma(a + b) - ln_gamma(a) - ln_gamma(b))
                    / (high - low)
            })
        }
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

fn beta_inverse(args: &mut Args<'_, '_>) -> Operand {
    let values = numbers::<3>(args);
    let (low, high) = match bounds(args, 3) {
        Ok(bounds) => bounds,
        Err(kind) => return error(kind),
    };
    match values {
        Ok([p, a, b]) => {
            if p < 0.0 || p > 1.0 || a <= 0.0 || b <= 0.0 || low >= high {
                return invalid();
            }
            finite(low + (high - low) * invert(|x| beta_inc(x, a, b), p, 0.0, 1.0))
        }
        Err(kind) => error(kind),
    }
}

pub(super) fn t_cdf(x: f64, df: f64) -> f64 {
    let tail = 0.5 * beta_inc(df / (df + x * x), df / 2.0, 0.5);
    if x > 0.0 { 1.0 - tail } else { tail }
}

fn t_distribution(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), args.number(1), flag(args, 2)) {
        (Ok(x), Ok(df), Ok(cumulative)) => {
            let df = df.trunc();
            if df < 1.0 {
                return invalid();
            }
            finite(if cumulative {
                t_cdf(x, df)
            } else {
                fmath::exp(
                    ln_gamma(f64::midpoint(df, 1.0))
                        - ln_gamma(df / 2.0)
                        - 0.5 * fmath::ln(df * std::f64::consts::PI)
                        - f64::midpoint(df, 1.0) * fmath::ln(1.0 + x * x / df),
                )
            })
        }
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => error(kind),
    }
}

fn t_tail(args: &mut Args<'_, '_>, tails: u8) -> Operand {
    match numbers::<2>(args) {
        Ok([x, df]) => {
            let df = df.trunc();
            if x < 0.0 || df < 1.0 {
                return invalid();
            }
            finite(f64::from(tails) * (1.0 - t_cdf(x, df)))
        }
        Err(kind) => error(kind),
    }
}

fn t_tails(args: &mut Args<'_, '_>) -> Operand {
    match numbers::<3>(args) {
        Ok([x, df, tails]) => {
            let (df, tails) = (df.trunc(), tails.trunc());
            if x < 0.0 || df < 1.0 || !(1.0..=2.0).contains(&tails) {
                return invalid();
            }
            finite(tails * (1.0 - t_cdf(x, df)))
        }
        Err(kind) => error(kind),
    }
}

fn t_inverse(args: &mut Args<'_, '_>, two_sided: bool) -> Operand {
    match numbers::<2>(args) {
        Ok([p, df]) => {
            let df = df.trunc();
            if p <= 0.0 || p > 1.0 || df < 1.0 || (!two_sided && p >= 1.0) {
                return invalid();
            }
            let target = if two_sided { 1.0 - p / 2.0 } else { p };
            if crate::eval::same(target, 0.5) {
                return number(0.0);
            }
            let bound = |q: f64| invert(|x| t_cdf(x, df), q, 0.0, 1.0);
            finite(if target > 0.5 {
                bound(target)
            } else {
                -invert(|x| t_cdf(x, df), 1.0 - target, 0.0, 1.0)
            })
        }
        Err(kind) => error(kind),
    }
}

pub(super) fn f_cdf(x: f64, d1: f64, d2: f64) -> f64 {
    beta_inc(d1 * x / (d1 * x + d2), d1 / 2.0, d2 / 2.0)
}

fn f_distribution(args: &mut Args<'_, '_>) -> Operand {
    match (
        args.number(0),
        args.number(1),
        args.number(2),
        flag(args, 3),
    ) {
        (Ok(x), Ok(d1), Ok(d2), Ok(cumulative)) => {
            let (d1, d2) = (d1.trunc(), d2.trunc());
            if x < 0.0 || d1 < 1.0 || d2 < 1.0 {
                return invalid();
            }
            if x == 0.0 && !cumulative {
                return number(if same(d1, 2.0) { 1.0 } else { 0.0 });
            }
            finite(if cumulative {
                f_cdf(x, d1, d2)
            } else {
                fmath::exp(
                    0.5 * (d1 * fmath::ln(d1 * x) + d2 * fmath::ln(d2)
                        - (d1 + d2) * fmath::ln(d1 * x + d2))
                        - fmath::ln(x)
                        - (ln_gamma(d1 / 2.0) + ln_gamma(d2 / 2.0)
                            - ln_gamma(f64::midpoint(d1, d2))),
                )
            })
        }
        (Err(kind), ..) | (_, Err(kind), ..) | (_, _, Err(kind), _) | (.., Err(kind)) => {
            error(kind)
        }
    }
}

fn f_tail(args: &mut Args<'_, '_>) -> Operand {
    match numbers::<3>(args) {
        Ok([x, d1, d2]) => {
            let (d1, d2) = (d1.trunc(), d2.trunc());
            if x < 0.0 || d1 < 1.0 || d2 < 1.0 {
                return invalid();
            }
            finite(1.0 - f_cdf(x, d1, d2))
        }
        Err(kind) => error(kind),
    }
}

fn f_inverse(args: &mut Args<'_, '_>, right: bool) -> Operand {
    match numbers::<3>(args) {
        Ok([p, d1, d2]) => {
            let (d1, d2) = (d1.trunc(), d2.trunc());
            if p <= 0.0 || p > 1.0 || d1 < 1.0 || d2 < 1.0 {
                return invalid();
            }
            let target = if right { 1.0 - p } else { p };
            if target <= 0.0 {
                return number(0.0);
            }
            finite(invert(|x| f_cdf(x, d1, d2), target, 0.0, 1.0))
        }
        Err(kind) => error(kind),
    }
}

fn ln_choose(n: f64, k: f64) -> f64 {
    ln_gamma(n + 1.0) - ln_gamma(k + 1.0) - ln_gamma(n - k + 1.0)
}

fn binomial(args: &mut Args<'_, '_>) -> Operand {
    match (
        args.number(0),
        args.number(1),
        args.number(2),
        flag(args, 3),
    ) {
        (Ok(k), Ok(n), Ok(p), Ok(cumulative)) => {
            let (k, n) = (k.trunc(), n.trunc());
            if k < 0.0 || k > n || !(0.0..=1.0).contains(&p) {
                return invalid();
            }
            finite(if cumulative {
                binomial_cdf(k, n, p)
            } else if p == 0.0 {
                f64::from(u8::from(k == 0.0))
            } else if same(p, 1.0) {
                f64::from(u8::from(same(k, n)))
            } else {
                fmath::exp(ln_choose(n, k) + k * fmath::ln(p) + (n - k) * fmath::ln(1.0 - p))
            })
        }
        (Err(kind), ..) | (_, Err(kind), ..) | (_, _, Err(kind), _) | (.., Err(kind)) => {
            error(kind)
        }
    }
}

pub(super) fn binomial_cdf(k: f64, n: f64, p: f64) -> f64 {
    if k >= n || p == 0.0 {
        1.0
    } else if same(p, 1.0) {
        0.0
    } else {
        beta_inc(1.0 - p, n - k, k + 1.0)
    }
}

fn binomial_inverse(args: &mut Args<'_, '_>) -> Operand {
    match numbers::<3>(args) {
        Ok([n, p, alpha]) => {
            let n = n.trunc();
            if n < 0.0 || !(0.0..=1.0).contains(&p) || !(0.0..=1.0).contains(&alpha) {
                return invalid();
            }
            if alpha >= 1.0 {
                return number(n);
            }
            let mut k = 0.0;
            while k < n && binomial_cdf(k, n, p) < alpha {
                k += 1.0;
            }
            number(k)
        }
        Err(kind) => error(kind),
    }
}

fn negative_binomial(args: &mut Args<'_, '_>) -> Operand {
    match (
        args.number(0),
        args.number(1),
        args.number(2),
        flag(args, 3),
    ) {
        (Ok(f), Ok(s), Ok(p), Ok(cumulative)) => {
            let (f, s) = (f.trunc(), s.trunc());
            if f < 0.0 || s < 1.0 || !(0.0..=1.0).contains(&p) {
                return invalid();
            }
            finite(negative_binomial_value(f, s, p, cumulative))
        }
        (Err(kind), ..) | (_, Err(kind), ..) | (_, _, Err(kind), _) | (.., Err(kind)) => {
            error(kind)
        }
    }
}

fn negative_binomial_value(f: f64, s: f64, p: f64, cumulative: bool) -> f64 {
    if p == 0.0 {
        0.0
    } else if cumulative {
        beta_inc(p, s, f + 1.0)
    } else if same(p, 1.0) {
        f64::from(u8::from(same(f, 0.0)))
    } else {
        fmath::exp(ln_choose(f + s - 1.0, f) + s * fmath::ln(p) + f * fmath::ln(1.0 - p))
    }
}

fn negative_binomial_probability(args: &mut Args<'_, '_>) -> Operand {
    match numbers::<3>(args) {
        Ok([f, s, p]) => {
            let (f, s) = (f.trunc(), s.trunc());
            if f < 1.0 || s < 1.0 || !(0.0..=1.0).contains(&p) {
                return invalid();
            }
            finite(negative_binomial_value(f, s, p, false))
        }
        Err(kind) => error(kind),
    }
}

fn poisson(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), args.number(1), flag(args, 2)) {
        (Ok(x), Ok(mean), Ok(cumulative)) => {
            let x = x.trunc();
            if x < 0.0 || mean <= 0.0 {
                return invalid();
            }
            finite(if cumulative {
                gamma_q(x + 1.0, mean)
            } else {
                fmath::exp(x * fmath::ln(mean) - mean - ln_gamma(x + 1.0))
            })
        }
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => error(kind),
    }
}

fn exponential(args: &mut Args<'_, '_>, clamped: bool) -> Operand {
    match (args.number(0), args.number(1), flag(args, 2)) {
        (Ok(x), Ok(lambda), Ok(cumulative)) => {
            if lambda <= 0.0 || (x < 0.0 && !clamped) {
                return invalid();
            }
            if x < 0.0 {
                return number(0.0);
            }
            finite(if cumulative {
                1.0 - fmath::exp(-lambda * x)
            } else {
                lambda * fmath::exp(-lambda * x)
            })
        }
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => error(kind),
    }
}

fn weibull(args: &mut Args<'_, '_>) -> Operand {
    with_flag(args, |x, alpha, beta, cumulative| {
        if x < 0.0 || alpha <= 0.0 || beta <= 0.0 {
            return None;
        }
        Some(if cumulative {
            1.0 - fmath::exp(-fmath::powf(x / beta, alpha))
        } else {
            alpha / fmath::powf(beta, alpha)
                * fmath::powf(x, alpha - 1.0)
                * fmath::exp(-fmath::powf(x / beta, alpha))
        })
    })
}

fn log_normal(args: &mut Args<'_, '_>, clamped: bool) -> Operand {
    let cumulative = if args.len() > 3 {
        flag(args, 3)
    } else {
        Ok(true)
    };
    match (numbers::<3>(args), cumulative) {
        (Ok([x, mean, deviation]), Ok(cumulative)) => {
            if deviation <= 0.0 || (x <= 0.0 && !clamped) {
                return invalid();
            }
            if x <= 0.0 {
                return number(0.0);
            }
            let z = (fmath::ln(x) - mean) / deviation;
            finite(if cumulative {
                normal_cdf(z)
            } else {
                normal_pdf(z) / (deviation * x)
            })
        }
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

fn log_normal_inverse(args: &mut Args<'_, '_>) -> Operand {
    match numbers::<3>(args) {
        Ok([p, mean, deviation]) => {
            if p <= 0.0 || p >= 1.0 || deviation <= 0.0 {
                return invalid();
            }
            finite(fmath::exp(mean + deviation * normal_quantile(p)))
        }
        Err(kind) => error(kind),
    }
}

fn hypergeometric(args: &mut Args<'_, '_>) -> Operand {
    let cumulative = if args.len() > 4 {
        flag(args, 4)
    } else {
        Ok(false)
    };
    match (numbers::<4>(args), cumulative) {
        (Ok([k, n, successes, population]), Ok(cumulative)) => {
            let (k, n, successes, population) =
                (k.trunc(), n.trunc(), successes.trunc(), population.trunc());
            if k < 0.0
                || n < 0.0
                || successes < 0.0
                || population <= 0.0
                || n > population
                || successes > population
            {
                return invalid();
            }
            let (first, last) = ((n + successes - population).max(0.0), n.min(successes));
            if k > last {
                return number(if cumulative { 1.0 } else { 0.0 });
            }
            if k < first {
                return number(0.0);
            }
            let probability = |j: f64| {
                fmath::exp(
                    ln_choose(successes, j) + ln_choose(population - successes, n - j)
                        - ln_choose(population, n),
                )
            };
            finite(if cumulative {
                let mut sum = 0.0;
                let mut j = first;
                while j <= k {
                    sum += probability(j);
                    j += 1.0;
                }
                sum
            } else {
                probability(k)
            })
        }
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

fn invalid_argument() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

const SQRT_PI: f64 = 1.772_453_850_905_516;

/// The error function, by its series with positive terms for the arguments that are not large.
pub(super) fn erf(x: f64) -> f64 {
    if x.abs() > 5.9 {
        return x.signum();
    }
    if x.abs() > 2.5 {
        return x.signum() * (1.0 - erfc(x.abs()));
    }
    if crate::eval::same(x, 0.0) {
        return 0.0;
    }
    let squared = x * x;
    let mut term = x;
    let mut sum = x;
    for n in 1..200 {
        term *= 2.0 * squared / (2.0 * f64::from(n) + 1.0);
        sum += term;
        if term.abs() < sum.abs() * 1e-17 {
            break;
        }
    }
    2.0 / SQRT_PI * fmath::exp(-squared) * sum
}

/// The complementary error function, which keeps its digits in the tail.
pub(super) fn erfc(x: f64) -> f64 {
    if x < 0.0 {
        return 2.0 - erfc(-x);
    }
    if x < 2.5 {
        return 1.0 - erf(x);
    }
    // The continued fraction of the tail, from its deepest term up.
    let squared = x * x;
    let mut fraction = 0.0;
    for k in (1..=60).rev() {
        fraction = f64::from(k) / 2.0 / (x + fraction);
    }
    fmath::exp(-squared) / (SQRT_PI * (x + fraction))
}

pub(super) fn normal_cdf(x: f64) -> f64 {
    0.5 * erfc(-x / std::f64::consts::SQRT_2)
}

fn normal_pdf(x: f64) -> f64 {
    fmath::exp(-0.5 * x * x) / (2.0 * std::f64::consts::PI).sqrt()
}

fn unary(args: &mut Args<'_, '_>, calculate: fn(f64) -> f64) -> Operand {
    match args.number(0) {
        Ok(x) => finite(calculate(x)),
        Err(kind) => error(kind),
    }
}

fn error_function(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), args.len() > 1) {
        (Ok(lower), false) => finite(erf(lower)),
        (Ok(lower), true) => match args.number(1) {
            Ok(upper) => finite(erf(upper) - erf(lower)),
            Err(kind) => error(kind),
        },
        (Err(kind), _) => error(kind),
    }
}

fn flag(args: &mut Args<'_, '_>, at: usize) -> Result<bool, ErrorKind> {
    match args.scalar(at) {
        Value::Error(kind) => Err(kind),
        value => number_of(&value).map(|n| n != 0.0),
    }
}

fn standard_normal(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), flag(args, 1)) {
        (Ok(x), Ok(cumulative)) => finite(if cumulative {
            normal_cdf(x)
        } else {
            normal_pdf(x)
        }),
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

fn normal(args: &mut Args<'_, '_>) -> Operand {
    match (
        args.number(0),
        args.number(1),
        args.number(2),
        flag(args, 3),
    ) {
        (Ok(x), Ok(mean), Ok(deviation), Ok(cumulative)) => {
            if deviation <= 0.0 {
                return error(invalid_argument());
            }
            let z = (x - mean) / deviation;
            finite(if cumulative {
                normal_cdf(z)
            } else {
                normal_pdf(z) / deviation
            })
        }
        (Err(kind), ..) | (_, Err(kind), ..) | (_, _, Err(kind), _) | (.., Err(kind)) => {
            error(kind)
        }
    }
}

/// The quantile of the standard normal distribution for the probability `p`: a first estimate
/// refined by Newton's method on the distribution function.
pub(super) fn normal_quantile(p: f64) -> f64 {
    if crate::eval::same(p, 0.5) {
        return 0.0;
    }
    // An estimate from the logistic approximation of the distribution.
    let mut x = if p < 0.5 {
        -(-2.0 * fmath::ln(p)).sqrt()
    } else {
        (-2.0 * fmath::ln(1.0 - p)).sqrt()
    };
    for _ in 0..100 {
        let error = if p < 0.5 {
            normal_cdf(x) - p
        } else {
            (1.0 - p) - normal_cdf(-x)
        };
        let step = error / normal_pdf(x).max(f64::MIN_POSITIVE);
        // A step of Halley's method.
        let next = x - step / (1.0 + x * step / 2.0);
        if (next - x).abs() <= x.abs() * 1e-16 {
            return next;
        }
        x = next;
    }
    x
}

fn probability(args: &mut Args<'_, '_>, mean: f64, deviation: f64) -> Operand {
    match args.number(0) {
        Ok(p) => {
            if p <= 0.0 || p >= 1.0 {
                return error(invalid_argument());
            }
            finite(mean + deviation * normal_quantile(p))
        }
        Err(kind) => error(kind),
    }
}

fn inverse_normal(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), args.number(1), args.number(2)) {
        (Ok(p), Ok(mean), Ok(deviation)) => {
            if p <= 0.0 || p >= 1.0 || deviation <= 0.0 {
                return error(invalid_argument());
            }
            finite(mean + deviation * normal_quantile(p))
        }
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => error(kind),
    }
}

fn confidence(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), args.number(1), args.number(2)) {
        (Ok(alpha), Ok(deviation), Ok(size)) => {
            let size = size.trunc();
            if alpha <= 0.0 || alpha >= 1.0 || deviation <= 0.0 || size < 1.0 {
                return error(invalid_argument());
            }
            finite(-normal_quantile(alpha / 2.0) * deviation / size.sqrt())
        }
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => error(kind),
    }
}
