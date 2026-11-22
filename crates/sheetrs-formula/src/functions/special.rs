//! Special functions that the distributions of probability rest on.

use crate::fmath;

/// The logarithm of the gamma function of a positive number, by the approximation of Lanczos.
pub(super) fn ln_gamma(x: f64) -> f64 {
    const COEFFICIENTS: [f64; 9] = [
        0.999_999_999_999_809_9,
        676.520_368_121_885_1,
        -1_259.139_216_722_402_8,
        771.323_428_777_653_1,
        -176.615_029_162_140_6,
        12.507_343_278_686_905,
        -0.138_571_095_265_720_12,
        9.984_369_578_019_572e-6,
        1.505_632_735_149_311_6e-7,
    ];
    if x < 0.5 {
        let sine = fmath::sin(std::f64::consts::PI * x);
        return fmath::ln(std::f64::consts::PI / sine.abs()) - ln_gamma(1.0 - x);
    }
    let shifted = x - 1.0;
    let mut sum = COEFFICIENTS[0];
    for (index, coefficient) in COEFFICIENTS.iter().enumerate().skip(1) {
        sum += coefficient / (shifted + f64::from(u32::try_from(index).unwrap_or(0)));
    }
    let t = shifted + 7.5;
    0.5 * fmath::ln(2.0 * std::f64::consts::PI) + (shifted + 0.5) * fmath::ln(t) - t
        + fmath::ln(sum)
}

/// The gamma function; the factorials are exact.
pub(super) fn gamma(x: f64) -> f64 {
    if x.fract() == 0.0 && (1.0..=171.0).contains(&x) {
        return (1..u32::try_from(crate::numbers::whole(x).unwrap_or(1)).unwrap_or(1))
            .fold(1.0, |product, factor| product * f64::from(factor));
    }
    if x < 0.5 {
        return std::f64::consts::PI / (fmath::sin(std::f64::consts::PI * x) * gamma(1.0 - x));
    }
    fmath::exp(ln_gamma(x))
}

/// The regularized lower incomplete gamma function, from its series or its continued fraction.
pub(super) fn gamma_p(a: f64, x: f64) -> f64 {
    if x <= 0.0 {
        return 0.0;
    }
    if x < a + 1.0 {
        let mut term = 1.0 / a;
        let mut sum = term;
        for n in 1..1000 {
            term *= x / (a + f64::from(n));
            sum += term;
            if term.abs() < sum.abs() * 1e-17 {
                break;
            }
        }
        sum * fmath::exp(-x + a * fmath::ln(x) - ln_gamma(a))
    } else {
        1.0 - gamma_q_fraction(a, x)
    }
}

/// The regularized upper incomplete gamma function.
pub(super) fn gamma_q(a: f64, x: f64) -> f64 {
    if x <= 0.0 {
        return 1.0;
    }
    if x < a + 1.0 {
        1.0 - gamma_p(a, x)
    } else {
        gamma_q_fraction(a, x)
    }
}

fn gamma_q_fraction(a: f64, x: f64) -> f64 {
    let tiny = 1e-300;
    let mut shifted = x + 1.0 - a;
    let mut carried = 1.0 / tiny;
    let mut denominator = 1.0 / shifted;
    let mut product = denominator;
    for n in 1..1000 {
        let coefficient = -f64::from(n) * (f64::from(n) - a);
        shifted += 2.0;
        denominator = coefficient * denominator + shifted;
        if denominator.abs() < tiny {
            denominator = tiny;
        }
        carried = shifted + coefficient / carried;
        if carried.abs() < tiny {
            carried = tiny;
        }
        denominator = 1.0 / denominator;
        let delta = denominator * carried;
        product *= delta;
        if (delta - 1.0).abs() < 1e-16 {
            break;
        }
    }
    fmath::exp(-x + a * fmath::ln(x) - ln_gamma(a)) * product
}

/// The regularized incomplete beta function.
pub(super) fn beta_inc(x: f64, a: f64, b: f64) -> f64 {
    if x <= 0.0 {
        return 0.0;
    }
    if x >= 1.0 {
        return 1.0;
    }
    let front = fmath::exp(
        ln_gamma(a + b) - ln_gamma(a) - ln_gamma(b) + a * fmath::ln(x) + b * fmath::ln(1.0 - x),
    );
    if x < (a + 1.0) / (a + b + 2.0) {
        front * beta_fraction(x, a, b) / a
    } else {
        1.0 - front * beta_fraction(1.0 - x, b, a) / b
    }
}

fn beta_fraction(x: f64, a: f64, b: f64) -> f64 {
    let tiny = 1e-300;
    let (qab, qap, qam) = (a + b, a + 1.0, a - 1.0);
    let mut carried = 1.0;
    let mut denominator = 1.0 - qab * x / qap;
    if denominator.abs() < tiny {
        denominator = tiny;
    }
    denominator = 1.0 / denominator;
    let mut product = denominator;
    for step in 1..1000 {
        let step = f64::from(step);
        let double = 2.0 * step;
        let coefficient = step * (b - step) * x / ((qam + double) * (a + double));
        denominator = 1.0 + coefficient * denominator;
        if denominator.abs() < tiny {
            denominator = tiny;
        }
        carried = 1.0 + coefficient / carried;
        if carried.abs() < tiny {
            carried = tiny;
        }
        denominator = 1.0 / denominator;
        product *= denominator * carried;
        let coefficient = -(a + step) * (qab + step) * x / ((a + double) * (qap + double));
        denominator = 1.0 + coefficient * denominator;
        if denominator.abs() < tiny {
            denominator = tiny;
        }
        carried = 1.0 + coefficient / carried;
        if carried.abs() < tiny {
            carried = tiny;
        }
        denominator = 1.0 / denominator;
        let delta = denominator * carried;
        product *= delta;
        if (delta - 1.0).abs() < 1e-16 {
            break;
        }
    }
    product
}

/// The value in `low..=high` where the increasing function `cdf` reaches `target`, by bisection.
pub(super) fn invert(cdf: impl Fn(f64) -> f64, target: f64, mut low: f64, mut high: f64) -> f64 {
    while cdf(high) < target && high < 1e300 {
        low = high;
        high *= 2.0;
    }
    for _ in 0..400 {
        let middle = low + (high - low) / 2.0;
        if middle <= low || middle >= high {
            break;
        }
        if cdf(middle) < target {
            low = middle;
        } else {
            high = middle;
        }
    }
    low + (high - low) / 2.0
}
