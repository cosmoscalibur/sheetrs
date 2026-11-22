//! The transcendental functions of the engine, which delegate to the `libm` crate (pure Rust,
//! pinned) so that a result has the same bits on every platform; only [`powi`] is written here.

pub(crate) fn exp(x: f64) -> f64 {
    libm::exp(x)
}

pub(crate) fn exp_m1(x: f64) -> f64 {
    libm::expm1(x)
}

pub(crate) fn ln(x: f64) -> f64 {
    libm::log(x)
}

pub(crate) fn ln_1p(x: f64) -> f64 {
    libm::log1p(x)
}

pub(crate) fn log10(x: f64) -> f64 {
    libm::log10(x)
}

pub(crate) fn powf(x: f64, y: f64) -> f64 {
    libm::pow(x, y)
}

/// `x` to the whole power `n` by repeated squaring: the order of the operations that the oracle
/// follows in `KURT` and `SKEW`, where `libm::pow` is 2 to 16 units of the last place away from it
/// (`transcendental_bits_platform_independent`, `statistical_functions_calculate`). A call that
/// wants `pow` of the platform uses [`powf`].
pub(crate) fn powi(x: f64, n: i32) -> f64 {
    let mut base = x;
    let mut power = n.unsigned_abs();
    let mut result = 1.0;
    while power != 0 {
        if power & 1 == 1 {
            result *= base;
        }
        base *= base;
        power >>= 1;
    }
    if n < 0 { 1.0 / result } else { result }
}

pub(crate) fn sin(x: f64) -> f64 {
    libm::sin(x)
}

pub(crate) fn cos(x: f64) -> f64 {
    libm::cos(x)
}

pub(crate) fn tan(x: f64) -> f64 {
    libm::tan(x)
}

pub(crate) fn asin(x: f64) -> f64 {
    libm::asin(x)
}

pub(crate) fn acos(x: f64) -> f64 {
    libm::acos(x)
}

pub(crate) fn atan(x: f64) -> f64 {
    libm::atan(x)
}

pub(crate) fn atan2(y: f64, x: f64) -> f64 {
    libm::atan2(y, x)
}

pub(crate) fn sinh(x: f64) -> f64 {
    libm::sinh(x)
}

pub(crate) fn cosh(x: f64) -> f64 {
    libm::cosh(x)
}

pub(crate) fn tanh(x: f64) -> f64 {
    libm::tanh(x)
}

pub(crate) fn hypot(x: f64, y: f64) -> f64 {
    libm::hypot(x, y)
}

pub(crate) fn atanh(x: f64) -> f64 {
    libm::atanh(x)
}
