//! Special functions that the distributions of probability rest on.

use crate::fmath;

/// The numerator and the denominator of the rational function of the approximation of Lanczos with `g` of
/// [`LANCZOS_G`] and 13 terms (those of Boost, `lanczos13m53`), which is the one the oracle evaluates.
const LANCZOS_NUMERATOR: [f64; 13] = [
    23_531_376_880.410_76,
    42_919_803_642.649_1,
    35_711_959_237.355_67,
    17_921_034_426.037_21,
    6_039_542_586.352_028,
    1_439_720_407.311_721_6,
    248_874_557.862_054_17,
    31_426_415.585_400_194,
    2_876_370.628_935_372_5,
    186_056.265_395_223_48,
    8_071.672_002_365_816,
    210.824_277_751_579_36,
    2.506_628_274_631_000_2,
];
const LANCZOS_DENOMINATOR: [f64; 13] = [
    0.0,
    39_916_800.0,
    120_543_840.0,
    150_917_976.0,
    105_258_076.0,
    45_995_730.0,
    13_339_535.0,
    2_637_558.0,
    357_423.0,
    32_670.0,
    1_925.0,
    66.0,
    1.0,
];
const LANCZOS_G: f64 = 6.024_680_040_776_73;

/// The rational function of Lanczos at `z`: in `z` up to 1 and in `1/z` from there, as the oracle evaluates it.
fn lanczos_sum(z: f64) -> f64 {
    let (mut numerator, mut denominator) = (0.0, 0.0);
    if z <= 1.0 {
        for at in (0..13).rev() {
            numerator = numerator * z + LANCZOS_NUMERATOR[at];
            denominator = denominator * z + LANCZOS_DENOMINATOR[at];
        }
    } else {
        let inverse = 1.0 / z;
        for at in 0..13 {
            numerator = numerator * inverse + LANCZOS_NUMERATOR[at];
            denominator = denominator * inverse + LANCZOS_DENOMINATOR[at];
        }
    }
    numerator / denominator
}

/// The gamma function of a number from 1 up, as the oracle writes it: the power is taken in two halves so that
/// the intermediate result does not overflow, and a whole number up to 20 is rounded.
fn gamma_from_one(z: f64) -> f64 {
    let shifted = z + LANCZOS_G - 0.5;
    let half = fmath::powf(shifted, z / 2.0 - 0.25);
    let mut gamma = lanczos_sum(z) * half;
    gamma /= fmath::exp(shifted);
    gamma *= half;
    if z <= 20.0 && crate::eval::same(z, z.floor()) {
        gamma = gamma.round();
    }
    gamma
}

/// The logarithm of the gamma function of a number that is not under -0.5, from the Lanczos approximation as the
/// oracle calculates it.
pub(super) fn ln_gamma(x: f64) -> f64 {
    let log_helper = |z: f64| -> f64 {
        let shifted = z + LANCZOS_G - 0.5;
        fmath::ln(lanczos_sum(z)) + (z - 0.5) * fmath::ln(shifted) - shifted
    };
    if x >= 171.0 {
        log_helper(x)
    } else if x >= 1.0 {
        fmath::ln(gamma_from_one(x))
    } else if x >= 0.5 {
        fmath::ln(gamma_from_one(x + 1.0) / x)
    } else if x > 0.0 {
        log_helper(x + 2.0) - fmath::ln(x + 1.0) - fmath::ln(x)
    } else {
        let sine = fmath::sin(std::f64::consts::PI * x);
        fmath::ln(std::f64::consts::PI / sine.abs()) - ln_gamma(1.0 - x)
    }
}

/// The gamma function; the factorials are exact.
pub(super) fn gamma(x: f64) -> f64 {
    if x >= 1.0 {
        gamma_from_one(x)
    } else if x >= 0.5 {
        gamma_from_one(x + 1.0) / x
    } else if x > 0.0 {
        gamma_from_one(x + 2.0) / (x + 1.0) / x
    } else {
        std::f64::consts::PI / (fmath::sin(std::f64::consts::PI * x) * gamma(1.0 - x))
    }
}

/// The regularized lower incomplete gamma function, from its series or its continued fraction.
pub(super) fn gamma_p(a: f64, x: f64) -> f64 {
    if x <= 0.0 {
        return 0.0;
    }
    if x < a + 1.0 {
        // The series as the oracle sums it: the terms from `1/a`, each the one before times `x` over the next
        // denominator, until a term is under half a unit of the last place of the sum.
        let half_epsilon = f64::EPSILON / 2.0;
        let (mut denominator, mut term) = (a, 1.0 / a);
        let mut sum = term;
        let mut count = 1;
        loop {
            denominator += 1.0;
            term = term * x / denominator;
            sum += term;
            count += 1;
            if term / sum <= half_epsilon || count > 10_000 {
                break;
            }
        }
        fmath::exp(a * fmath::ln(x) - x - ln_gamma(a)) * sum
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
    fmath::exp(a * fmath::ln(x) - x - ln_gamma(a)) * product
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
