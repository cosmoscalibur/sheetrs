//! The functions of the catalog on the pricing of options.

use crate::fmath;
use sheetrs_core::ErrorKind;

use super::{Args, Operand, Run, error, finite};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    match name {
        "OPT_PROB_HIT" => Some((6, 6, probability_of_hit as Run)),
        "OPT_PROB_INMONEY" => Some((6, 8, probability_in_the_money as Run)),
        "OPT_TOUCH" => Some((10, 11, touch as Run)),
        "OPT_BARRIER" => Some((12, 13, barrier as Run)),
        _ => None,
    }
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    matches!(name, "OPT_TOUCH" | "OPT_BARRIER")
}

/// The error of an argument out of its range.
fn invalid() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

/// The probability that a price that moves by a geometric Brownian motion with drift `mu` and
/// volatility `sigma` touches the lower or the upper barrier in the time `time`; a barrier of 0 is
/// no barrier.
fn probability_of_hit(args: &mut Args<'_, '_>) -> Operand {
    let mut values = [0.0; 6];
    for (at, slot) in values.iter_mut().enumerate() {
        match args.number(at) {
            Ok(value) => *slot = value,
            Err(kind) => return error(kind),
        }
    }
    let [spot, sigma, mu, time, low, high] = values;
    if spot <= 0.0 || sigma <= 0.0 || time < 0.0 {
        return error(invalid());
    }
    finite(hit_probability(spot, sigma, mu, time, low, high))
}

/// The probability that the price touches a barrier within the time; a barrier of 0 is none.
fn hit_probability(spot: f64, sigma: f64, mu: f64, time: f64, low: f64, high: f64) -> f64 {
    let has_low = low > 0.0;
    let has_high = high > 0.0;
    if (has_low && low >= spot)
        || (has_high && high <= spot)
        || (has_low && has_high && low >= high)
    {
        return 1.0;
    }
    if time == 0.0 {
        return 0.0;
    }
    let drift = mu - sigma * sigma / 2.0;
    let spread = sigma * time.sqrt();
    let c = drift / (sigma * sigma);
    // One barrier: the distance in logarithms `b` is negative below the spot.
    let single = |barrier: f64| {
        let b = fmath::ln(barrier / spot);
        normal_cdf((b - drift * time) / spread)
            + fmath::exp(2.0 * c * b) * normal_cdf((b + drift * time) / spread)
    };
    let hit = match (has_low, has_high) {
        (false, false) => 0.0,
        (true, false) => single(low),
        (false, true) => {
            let b = fmath::ln(high / spot);
            normal_cdf((-b + drift * time) / spread)
                + fmath::exp(2.0 * c * b) * normal_cdf((-b - drift * time) / spread)
        }
        (true, true) => {
            let width = fmath::ln(high / low);
            let start = fmath::ln(spot / low);
            let mut survive = 0.0;
            for k in -30_i32..=30 {
                let shift = 2.0 * f64::from(k) * width;
                let interval = |m: f64| {
                    fmath::exp(c * (m - start))
                        * (normal_cdf((width - m - c * spread * spread) / spread)
                            - normal_cdf((-m - c * spread * spread) / spread))
                };
                survive += interval(start - shift) - interval(-start - shift);
            }
            1.0 - survive
        }
    };
    hit.clamp(0.0, 1.0)
}

/// The call or put that a text asks for: it starts with `c` or `p`, `c` when it is left out.
fn put_or_call(args: &mut Args<'_, '_>, at: usize) -> Result<bool, ErrorKind> {
    if at >= args.len() || args.missing[at] {
        return Ok(true);
    }
    match args.scalar(at) {
        sheetrs_core::Value::Text(text) => match text.chars().next() {
            Some('c') => Ok(true),
            Some('p') => Ok(false),
            _ => Err(invalid()),
        },
        sheetrs_core::Value::Error(kind) => Err(kind),
        _ => Err(invalid()),
    }
}

/// The probability that the price ends where the payoff is positive, taking the payoff to be
/// positive between the two limits (a 0 is no limit) and, for a strike, above it for a call and
/// below it for a put.
fn probability_in_the_money(args: &mut Args<'_, '_>) -> Operand {
    let mut values = [0.0; 6];
    for (at, slot) in values.iter_mut().enumerate() {
        match args.number(at) {
            Ok(value) => *slot = value,
            Err(kind) => return error(kind),
        }
    }
    let [spot, sigma, mu, time, low, high] = values;
    let strike = if args.len() > 6 && !args.missing[6] {
        match args.number(6) {
            Ok(strike) => strike,
            Err(kind) => return error(kind),
        }
    } else {
        -1.0
    };
    let call = match put_or_call(args, 7) {
        Ok(call) => call,
        Err(kind) => return error(kind),
    };
    if spot <= 0.0 || sigma <= 0.0 || time < 0.0 {
        return error(invalid());
    }
    let mut lower = if low > 0.0 { low } else { 0.0 };
    let mut upper = if high > 0.0 { high } else { f64::INFINITY };
    if strike >= 0.0 {
        if call {
            lower = lower.max(strike);
        } else {
            upper = upper.min(strike);
        }
    }
    if upper <= lower {
        return finite(0.0);
    }
    let drift = mu - sigma * sigma / 2.0;
    let spread = sigma * time.sqrt();
    let below = |level: f64| {
        if level <= 0.0 {
            0.0
        } else if level.is_infinite() {
            1.0
        } else if time == 0.0 {
            f64::from(u8::from(spot < level))
        } else {
            normal_cdf((fmath::ln(level / spot) - drift * time) / spread)
        }
    };
    finite((below(upper) - below(lower)).max(0.0))
}

/// The market of a pricing: the spot, the volatility, the domestic and foreign rates and the time.
#[derive(Clone, Copy)]
struct Market {
    spot: f64,
    sigma: f64,
    rate: f64,
    foreign: f64,
    time: f64,
}

/// What a pricing is asked for.
#[derive(Clone, Copy)]
struct Barrier {
    low: f64,
    high: f64,
    knock_in: bool,
    continuous: bool,
}

/// The first letter of a text argument, in lower case.
fn letter(args: &mut Args<'_, '_>, at: usize) -> Result<char, ErrorKind> {
    match args.scalar(at) {
        sheetrs_core::Value::Text(text) => text.chars().next().ok_or_else(invalid),
        sheetrs_core::Value::Error(kind) => Err(kind),
        _ => Err(invalid()),
    }
}

/// The greek that a text names, as the derivative it is: the variable and the order.
fn greek(args: &mut Args<'_, '_>, at: usize) -> Result<&'static str, ErrorKind> {
    if at >= args.len() || args.missing[at] {
        return Ok("value");
    }
    let sheetrs_core::Value::Text(text) = args.scalar(at) else {
        return Err(invalid());
    };
    Ok(match &*text {
        "value" | "price" | "v" | "p" => "value",
        "delta" | "d" => "delta",
        "gamma" | "g" => "gamma",
        "theta" | "t" => "theta",
        "vega" | "e" => "vega",
        "volga" | "o" => "volga",
        "vanna" | "a" => "vanna",
        "rho" | "r" => "rho",
        "rhof" | "f" => "rhof",
        _ => return Err(invalid()),
    })
}

/// A value or a derivative of `value` at the market, by central differences.
fn derive(what: &str, market: Market, value: &dyn Fn(Market) -> f64) -> f64 {
    let step = |x: f64| 1e-4 * x.abs().max(1e-2);
    let spot = |m: Market, d: f64| Market {
        spot: m.spot + d,
        ..m
    };
    let sigma = |m: Market, d: f64| Market {
        sigma: m.sigma + d,
        ..m
    };
    match what {
        "delta" => {
            let h = step(market.spot);
            (value(spot(market, h)) - value(spot(market, -h))) / (2.0 * h)
        }
        "gamma" => {
            let h = step(market.spot);
            (value(spot(market, h)) - 2.0 * value(market) + value(spot(market, -h))) / (h * h)
        }
        "theta" => {
            let h = step(market.time).min(market.time / 2.0);
            let at = |d: f64| {
                value(Market {
                    time: market.time + d,
                    ..market
                })
            };
            -(at(h) - at(-h)) / (2.0 * h)
        }
        "vega" => {
            let h = step(market.sigma);
            (value(sigma(market, h)) - value(sigma(market, -h))) / (2.0 * h)
        }
        "volga" => {
            let h = step(market.sigma);
            (value(sigma(market, h)) - 2.0 * value(market) + value(sigma(market, -h))) / (h * h)
        }
        "vanna" => {
            let (hs, hv) = (step(market.spot), step(market.sigma));
            let at = |ds: f64, dv: f64| value(sigma(spot(market, ds), dv));
            (at(hs, hv) - at(hs, -hv) - at(-hs, hv) + at(-hs, -hv)) / (4.0 * hs * hv)
        }
        "rho" => {
            let h = step(market.rate);
            (value(Market {
                rate: market.rate + h,
                ..market
            }) - value(Market {
                rate: market.rate - h,
                ..market
            })) / (2.0 * h)
        }
        "rhof" => {
            let h = step(market.foreign);
            (value(Market {
                foreign: market.foreign + h,
                ..market
            }) - value(Market {
                foreign: market.foreign - h,
                ..market
            })) / (2.0 * h)
        }
        _ => value(market),
    }
}

/// The probability of the price ending between the limits (a 0 is no limit), for the drift `mu`.
fn between(market: Market, mu: f64, low: f64, high: f64) -> f64 {
    let drift = mu - market.sigma * market.sigma / 2.0;
    let spread = market.sigma * market.time.sqrt();
    let below = |level: f64| {
        if level <= 0.0 {
            0.0
        } else if market.time == 0.0 {
            f64::from(u8::from(market.spot < level))
        } else {
            normal_cdf((fmath::ln(level / market.spot) - drift * market.time) / spread)
        }
    };
    let upper = if high > 0.0 { below(high) } else { 1.0 };
    (upper - below(low)).max(0.0)
}

/// The value of a touch or no-touch paying one unit of the domestic currency, or one of the
/// foreign one as an asset.
fn touch_value(market: Market, barrier: Barrier, foreign: bool) -> f64 {
    let (factor, mu) = if foreign {
        (
            market.spot * fmath::exp(-market.foreign * market.time),
            market.rate - market.foreign + market.sigma * market.sigma,
        )
    } else {
        (
            fmath::exp(-market.rate * market.time),
            market.rate - market.foreign,
        )
    };
    let inside = if barrier.continuous {
        1.0 - hit_probability(
            market.spot,
            market.sigma,
            mu,
            market.time,
            barrier.low,
            barrier.high,
        )
    } else {
        between(market, mu, barrier.low, barrier.high)
    };
    factor
        * if barrier.knock_in {
            1.0 - inside
        } else {
            inside
        }
}

fn touch(args: &mut Args<'_, '_>) -> Operand {
    let build = |args: &mut Args<'_, '_>| -> Result<f64, ErrorKind> {
        let mut values = [0.0; 7];
        for (at, slot) in values.iter_mut().enumerate() {
            *slot = args.number(at)?;
        }
        let [spot, sigma, rate, foreign, time, low, high] = values;
        let currency = letter(args, 7)?;
        let knock = letter(args, 8)?;
        let observed = letter(args, 9)?;
        let what = greek(args, 10)?;
        if spot <= 0.0 || sigma <= 0.0 || time < 0.0 {
            return Err(invalid());
        }
        let is_foreign = match currency {
            'f' => true,
            'd' => false,
            _ => return Err(invalid()),
        };
        let knock_in = match knock {
            'i' => true,
            'o' => false,
            _ => return Err(invalid()),
        };
        let continuous = match observed {
            'c' => true,
            'e' => false,
            _ => return Err(invalid()),
        };
        let barrier = Barrier {
            low,
            high,
            knock_in,
            continuous,
        };
        let market = Market {
            spot,
            sigma,
            rate,
            foreign,
            time,
        };
        Ok(derive(what, market, &|m| {
            touch_value(m, barrier, is_foreign)
        }))
    };
    match build(args) {
        Ok(value) => finite(value),
        Err(kind) => error(kind),
    }
}

/// The integral of `payoff` of the price against the density of the log-price that has not left
/// the corridor between the logarithms of the limits, with a kink at the strike.
fn expected_payoff(
    market: Market,
    low: f64,
    high: f64,
    killed: bool,
    kink: f64,
    payoff: &dyn Fn(f64) -> f64,
) -> f64 {
    let sigma2 = market.sigma * market.sigma;
    let drift = market.rate - market.foreign - sigma2 / 2.0;
    let spread = market.sigma * market.time.sqrt();
    let start = fmath::ln(market.spot);
    let centre = start + drift * market.time;
    let left = (centre - 12.0 * spread).max(if low > 0.0 { fmath::ln(low) } else { f64::MIN });
    let right = (centre + 12.0 * spread).min(if high > 0.0 {
        fmath::ln(high)
    } else {
        f64::MAX
    });
    if market.time == 0.0 {
        return payoff(market.spot);
    }
    if left >= right {
        return 0.0;
    }
    let c = drift / sigma2;
    let var = sigma2 * market.time;
    let normal =
        |x: f64| fmath::exp(-x * x / (2.0 * var)) / (2.0 * std::f64::consts::PI * var).sqrt();
    let density = |y: f64| -> f64 {
        if !killed || (low <= 0.0 && high <= 0.0) {
            return normal(y - centre);
        }
        let (lo, hi) = (fmath::ln(low), fmath::ln(high));
        match (low > 0.0, high > 0.0) {
            (true, true) => {
                let w = hi - lo;
                let (z, yy) = (start - lo, y - lo);
                let mut sum = 0.0;
                for k in -30_i32..=30 {
                    let shift = 2.0 * f64::from(k) * w;
                    sum += normal(yy - z + shift) - normal(yy + z + shift);
                }
                fmath::exp(c * (yy - z) - drift * drift * market.time / (2.0 * sigma2)) * sum
            }
            (true, false) => {
                let (z, yy) = (start - lo, y - lo);
                fmath::exp(c * (yy - z) - drift * drift * market.time / (2.0 * sigma2))
                    * (normal(yy - z) - normal(yy + z))
            }
            _ => {
                let (z, yy) = (hi - start, hi - y);
                fmath::exp(-c * (yy - z) - drift * drift * market.time / (2.0 * sigma2))
                    * (normal(yy - z) - normal(yy + z))
            }
        }
    };
    let integrand = |y: f64| payoff(fmath::exp(y)) * density(y);
    let mut cuts = vec![left, right];
    if kink > 0.0 && fmath::ln(kink) > left && fmath::ln(kink) < right {
        cuts.insert(1, fmath::ln(kink));
    }
    cuts.windows(2)
        .map(|pair| {
            let n = 16_000;
            let h = (pair[1] - pair[0]) / f64::from(n);
            let mut sum = integrand(pair[0]) + integrand(pair[1]);
            for i in 1..n {
                let weight = if i % 2 == 1 { 4.0 } else { 2.0 };
                sum += weight * integrand(pair[0] + f64::from(i) * h);
            }
            sum * h / 3.0
        })
        .sum()
}

/// The value of a barrier option with a vanilla payoff.
fn barrier_value(market: Market, strike: f64, rebate: f64, call: bool, barrier: Barrier) -> f64 {
    let discount = fmath::exp(-market.rate * market.time);
    let payoff = |s: f64| {
        if call {
            (s - strike).max(0.0)
        } else {
            (strike - s).max(0.0)
        }
    };
    let vanilla = if market.time == 0.0 {
        payoff(market.spot)
    } else {
        let spread = market.sigma * market.time.sqrt();
        let forward = market.spot * fmath::exp((market.rate - market.foreign) * market.time);
        let d1 = (fmath::ln(forward / strike) + spread * spread / 2.0) / spread;
        let d2 = d1 - spread;
        let sign = if call { 1.0 } else { -1.0 };
        discount * sign * (forward * normal_cdf(sign * d1) - strike * normal_cdf(sign * d2))
    };
    let outside = (barrier.low > 0.0 && market.spot <= barrier.low)
        || (barrier.high > 0.0 && market.spot >= barrier.high);
    let corridor = if barrier.continuous && outside {
        0.0
    } else if barrier.continuous {
        expected_payoff(market, barrier.low, barrier.high, true, strike, &payoff)
    } else {
        expected_payoff(market, barrier.low, barrier.high, false, strike, &payoff)
    } * discount;
    let touched = touch_value(
        market,
        Barrier {
            knock_in: true,
            ..barrier
        },
        false,
    );
    let untouched = touch_value(
        market,
        Barrier {
            knock_in: false,
            ..barrier
        },
        false,
    );
    if barrier.knock_in {
        vanilla - corridor + rebate * untouched
    } else {
        corridor + rebate * touched
    }
}

fn barrier(args: &mut Args<'_, '_>) -> Operand {
    let build = |args: &mut Args<'_, '_>| -> Result<f64, ErrorKind> {
        let mut values = [0.0; 9];
        for (at, slot) in values.iter_mut().enumerate() {
            *slot = args.number(at)?;
        }
        let [spot, sigma, rate, foreign, time, strike, low, high, rebate] = values;
        let call = put_or_call(args, 9)?;
        let knock = letter(args, 10)?;
        let observed = letter(args, 11)?;
        let what = greek(args, 12)?;
        if spot <= 0.0 || sigma <= 0.0 || time < 0.0 || strike < 0.0 {
            return Err(invalid());
        }
        let knock_in = match knock {
            'i' => true,
            'o' => false,
            _ => return Err(invalid()),
        };
        let continuous = match observed {
            'c' => true,
            'e' => false,
            _ => return Err(invalid()),
        };
        let shape = Barrier {
            low,
            high,
            knock_in,
            continuous,
        };
        let market = Market {
            spot,
            sigma,
            rate,
            foreign,
            time,
        };
        Ok(derive(what, market, &|m| {
            barrier_value(m, strike, rebate, call, shape)
        }))
    };
    match build(args) {
        Ok(value) => finite(value),
        Err(kind) => error(kind),
    }
}

const SQRT_PI: f64 = 1.772_453_850_905_516;

/// The error function by its series with positive terms, for the arguments that are not large.
fn erf_series(x: f64) -> f64 {
    if x.abs() > 5.9 {
        return x.signum();
    }
    if x.abs() > 2.5 {
        return x.signum() * (1.0 - erfc_series(x.abs()));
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

/// The complementary error function: `1 - erf` up to 2.5 and the continued fraction of the tail from
/// there.
fn erfc_series(x: f64) -> f64 {
    if x < 0.0 {
        return 2.0 - erfc_series(-x);
    }
    if x < 2.5 {
        return 1.0 - erf_series(x);
    }
    let squared = x * x;
    let mut fraction = 0.0;
    for k in (1..=60).rev() {
        fraction = f64::from(k) / 2.0 / (x + fraction);
    }
    fmath::exp(-squared) / (SQRT_PI * (x + fraction))
}

/// The standard normal distribution function of the option functions, which stays within one unit of
/// the last place of the oracle's where the one of the distributions (`0.5*erfc(-x*c)`) is 6 units away.
fn normal_cdf(x: f64) -> f64 {
    0.5 * erfc_series(-x / std::f64::consts::SQRT_2)
}
