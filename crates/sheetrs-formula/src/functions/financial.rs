//! The financial functions of the catalog: annuities, depreciation and cash flows.

use crate::fmath;
use sheetrs_core::{ErrorKind, Value, ValueRef};

use super::{Args, Item, Operand, Run, Sum, count_as_float, each_cell, error, finite};
use crate::eval::{ordered_values, same};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these financial functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "PMT" => (3, 5, |a| annuity(a, Quantity::Payment)),
        "FV" => (3, 5, |a| annuity(a, Quantity::FutureValue)),
        "PV" => (3, 5, |a| annuity(a, Quantity::PresentValue)),
        "NPER" => (3, 5, periods),
        "RATE" => (3, 6, rate),
        "IPMT" => (4, 6, |a| split_payment(a, true)),
        "PPMT" => (4, 6, |a| split_payment(a, false)),
        "ISPMT" => (4, 4, simple_interest),
        "SLN" => (3, 3, straight_line),
        "SYD" => (4, 4, sum_of_years),
        "DDB" => (4, 5, declining_balance),
        "DB" => (4, 5, fixed_declining_balance),
        "IRR" => (1, 2, internal_rate),
        "MIRR" => (3, 3, modified_rate),
        "XNPV" => (3, 3, |a| dated_flows(a, false)),
        "XIRR" => (2, 3, |a| dated_flows(a, true)),
        "CUMIPMT" | "CUMIPMT_ADD" => (6, 6, |a| cumulative(a, true)),
        "CUMPRINC" | "CUMPRINC_ADD" => (6, 6, |a| cumulative(a, false)),
        "NPV" => (2, super::MANY, net_present_value),
        "EFFECT" | "EFFECT_ADD" => (2, 2, |a| effect(a, true)),
        "NOMINAL" | "NOMINAL_ADD" => (2, 2, |a| effect(a, false)),
        "PDURATION" => (3, 3, |a| duration(a, true)),
        "RRI" => (3, 3, |a| duration(a, false)),
        "FVSCHEDULE" => (2, 2, schedule),
        "DOLLARDE" => (2, 2, |a| dollar(a, true)),
        "DOLLARFR" => (2, 2, |a| dollar(a, false)),
        _ => return None,
    })
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    matches!(name, "EFFECT_ADD" | "NOMINAL_ADD")
}

fn invalid_argument() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

/// The number at `at`, or `default` when the argument is not there.
fn optional(args: &mut Args<'_, '_>, at: usize, default: f64) -> Result<f64, ErrorKind> {
    if at < args.len() && !args.missing[at] {
        args.number(at)
    } else {
        Ok(default)
    }
}

/// Whether the payments fall at the start of the periods.
fn at_start(args: &mut Args<'_, '_>, at: usize) -> Result<f64, ErrorKind> {
    optional(args, at, 0.0).map(|kind| f64::from(u8::from(is_due(kind))))
}

#[derive(Clone, Copy)]
enum Quantity {
    Payment,
    FutureValue,
    PresentValue,
}

fn annuity(args: &mut Args<'_, '_>, quantity: Quantity) -> Operand {
    let values: Result<[f64; 5], ErrorKind> = (|| {
        Ok([
            args.number(0)?,
            args.number(1)?,
            args.number(2)?,
            optional(args, 3, 0.0)?,
            at_start(args, 4)?,
        ])
    })();
    let [rate, periods, first, second, kind] = match values {
        Ok(values) => values,
        Err(failure) => return error(failure),
    };
    // The arguments are (rate, periods, payment, present value, type) for `FV` and `PV`, and
    // (rate, periods, present value, future value, type) for `PMT`.
    let result = match quantity {
        Quantity::Payment => {
            let (present, future) = (first, second);
            payment(rate, periods, present, future, kind)
        }
        Quantity::FutureValue => {
            let (pmt, present) = (first, second);
            future_value(rate, periods, pmt, present, kind)
        }
        Quantity::PresentValue => {
            let (pmt, future) = (first, second);
            present_value(rate, periods, pmt, future, kind)
        }
    };
    finite(result)
}

/// Whether the payments fall at the start of the periods: any `type` that is not 0.
fn is_due(kind: f64) -> bool {
    !same(kind, 0.0)
}

/// The payment that pays `present` and `future` off, from the exponential of the periods of the
/// logarithm of the growth, as the oracle writes it.
fn payment(rate: f64, periods: f64, present: f64, future: f64, kind: f64) -> f64 {
    if rate == 0.0 {
        -(present + future) / periods
    } else {
        let exponent = periods * fmath::ln_1p(rate);
        -(future + present * fmath::exp(exponent)) * rate
            / ((1.0 + rate * kind) * fmath::exp_m1(exponent))
    }
}

/// The future value of `present` and of `periods` payments of `pmt`.
fn future_value(rate: f64, periods: f64, pmt: f64, present: f64, kind: f64) -> f64 {
    if rate == 0.0 {
        -(present + pmt * periods)
    } else {
        let term = fmath::powf(1.0 + rate, periods);
        if is_due(kind) {
            -(present * term + pmt * (1.0 + rate) * (term - 1.0) / rate)
        } else {
            -(present * term + pmt * (term - 1.0) / rate)
        }
    }
}

/// The present value of `future` and of `periods` payments of `pmt`, with the powers of a negative
/// exponent that the oracle uses.
fn present_value(rate: f64, periods: f64, pmt: f64, future: f64, kind: f64) -> f64 {
    if rate == 0.0 {
        -(future + pmt * periods)
    } else if is_due(kind) {
        -(future * fmath::powf(1.0 + rate, -periods)
            + pmt * (1.0 - fmath::powf(1.0 + rate, -periods + 1.0)) / rate
            + pmt)
    } else {
        -(future * fmath::powf(1.0 + rate, -periods)
            + pmt * (1.0 - fmath::powf(1.0 + rate, -periods)) / rate)
    }
}

/// The balance that is left after `period` payments of `pmt` of a loan of `present`, which the
/// interest of the next period is taken from.
fn interest_of(rate: f64, period: f64, pmt: f64, present: f64, kind: f64) -> f64 {
    let balance = if is_due(kind) {
        if same(period, 1.0) {
            return 0.0;
        }
        future_value(rate, period - 2.0, pmt, present, 1.0) - pmt
    } else if same(period, 1.0) {
        -present
    } else {
        future_value(rate, period - 1.0, pmt, present, 0.0)
    };
    balance * rate
}

fn periods(args: &mut Args<'_, '_>) -> Operand {
    let values: Result<[f64; 5], ErrorKind> = (|| {
        Ok([
            args.number(0)?,
            args.number(1)?,
            args.number(2)?,
            optional(args, 3, 0.0)?,
            at_start(args, 4)?,
        ])
    })();
    let [rate, pmt, present, future, kind] = match values {
        Ok(values) => values,
        Err(failure) => return error(failure),
    };
    // Nothing to pay off takes no periods, whatever the rate and the payment.
    if present + future == 0.0 {
        return finite(0.0);
    }
    if rate == 0.0 {
        return finite(-(present + future) / pmt + 0.0);
    }
    let adjusted = pmt * (1.0 + rate * kind);
    let result =
        fmath::ln((adjusted - future * rate) / (present * rate + adjusted)) / fmath::ln_1p(rate);
    finite(result)
}

/// The rate at which the annuity has no balance, by Newton's method.
fn rate(args: &mut Args<'_, '_>) -> Operand {
    let values: Result<[f64; 6], ErrorKind> = (|| {
        Ok([
            args.number(0)?,
            args.number(1)?,
            args.number(2)?,
            optional(args, 3, 0.0)?,
            at_start(args, 4)?,
            optional(args, 5, 0.1)?,
        ])
    })();
    let [periods, pmt, present, future, kind, guess] = match values {
        Ok(values) => values,
        Err(failure) => return error(failure),
    };
    if periods <= 0.0 {
        return error(invalid_argument());
    }
    let mut rate = guess;
    for _ in 0..RATE_ITERATIONS {
        let (term, slope) = rate_terms(rate, periods, pmt, present, future, kind);
        if term.abs() < 1e-14 {
            return finite(rate);
        }
        let next = rate - term / slope;
        if !next.is_finite() || next < -1.0 {
            break;
        }
        let step = (next - rate).abs();
        rate = next;
        if step < RATE_STEP {
            return finite(rate);
        }
    }
    error(ErrorKind::Other("Err:523".into()))
}

/// The step of the iteration of `RATE` below which its last iterate is the answer.
const RATE_STEP: f64 = 1e-7;

/// The iterations of `RATE` before it is `Err:523`.
const RATE_ITERATIONS: u32 = 150;

/// The balance of the annuity at `rate` and its derivative with respect to the rate, as the oracle
/// writes them: the terms of the geometric series and its derivative apart.
fn rate_terms(
    rate: f64,
    periods: f64,
    pmt: f64,
    present: f64,
    future: f64,
    kind: f64,
) -> (f64, f64) {
    let due = f64::from(u8::from(is_due(kind)));
    let power_before = fmath::powf(1.0 + rate, periods - 1.0);
    // The power of a whole number of periods is the one before times the base; of a fraction of
    // them, a power of its own.
    let power = if same(periods, periods.round()) {
        power_before * (1.0 + rate)
    } else {
        fmath::powf(1.0 + rate, periods)
    };
    let (series, series_slope) = if rate == 0.0 {
        (periods, periods * (periods - 1.0) / 2.0)
    } else {
        let series = (power - 1.0) / rate;
        (series, periods * power_before / rate - series / rate)
    };
    // A payment at the start of the periods is moved into the future value and the present value,
    // and the balance is that of a payment at the end.
    let (future, present) = (future - pmt * due, present + pmt * due);
    let term = future + present * power + pmt * series;
    let slope = present * periods * power_before + pmt * series_slope;
    (term, slope)
}

fn split_payment(args: &mut Args<'_, '_>, interest: bool) -> Operand {
    let values: Result<[f64; 6], ErrorKind> = (|| {
        Ok([
            args.number(0)?,
            args.number(1)?,
            args.number(2)?,
            args.number(3)?,
            optional(args, 4, 0.0)?,
            at_start(args, 5)?,
        ])
    })();
    let [rate, period, periods, present, future, kind] = match values {
        Ok(values) => values,
        Err(failure) => return error(failure),
    };
    if period < 1.0 || period > periods {
        return error(invalid_argument());
    }
    let pmt = payment(rate, periods, present, future, kind);
    let interest_paid = interest_of(rate, period, pmt, present, kind);
    finite(if interest {
        interest_paid
    } else {
        pmt - interest_paid
    })
}

fn simple_interest(args: &mut Args<'_, '_>) -> Operand {
    match (
        args.number(0),
        args.number(1),
        args.number(2),
        args.number(3),
    ) {
        (Ok(rate), Ok(period), Ok(periods), Ok(present)) => {
            finite(present * rate * (period / periods - 1.0))
        }
        (Err(kind), ..) | (_, Err(kind), ..) | (_, _, Err(kind), _) | (.., Err(kind)) => {
            error(kind)
        }
    }
}

fn straight_line(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), args.number(1), args.number(2)) {
        (Ok(cost), Ok(salvage), Ok(life)) => {
            if life == 0.0 {
                error(ErrorKind::DivZero)
            } else {
                finite((cost - salvage) / life)
            }
        }
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => error(kind),
    }
}

fn sum_of_years(args: &mut Args<'_, '_>) -> Operand {
    match (
        args.number(0),
        args.number(1),
        args.number(2),
        args.number(3),
    ) {
        (Ok(cost), Ok(salvage), Ok(life), Ok(period)) => {
            if life <= 0.0 {
                return error(ErrorKind::Num);
            }
            finite((cost - salvage) * (life - period + 1.0) * 2.0 / (life * (life + 1.0)))
        }
        (Err(kind), ..) | (_, Err(kind), ..) | (_, _, Err(kind), _) | (.., Err(kind)) => {
            error(kind)
        }
    }
}

fn net_present_value(args: &mut Args<'_, '_>) -> Operand {
    let rate = match args.number(0) {
        Ok(rate) => rate,
        Err(kind) => return error(kind),
    };
    let mut flows: Vec<f64> = Vec::new();
    let mut failure: Option<ErrorKind> = None;
    for at in 1..args.len() {
        let operand = args.operand(at);
        let values: Vec<(Value, bool)> = match operand {
            Operand::Scalar(value) => vec![(value, true)],
            Operand::Area(area) => ordered_values(args.site, area, false)
                .into_iter()
                .map(|value| (value, false))
                .collect(),
            Operand::Areas(areas) => areas
                .into_iter()
                .flat_map(|area| ordered_values(args.site, area, false))
                .map(|value| (value, false))
                .collect(),
            Operand::Array(array) => array
                .values
                .into_iter()
                .map(|value| (value, false))
                .collect(),
        };
        let from_array = matches!(args.operand(at), Operand::Array(_));
        for (value, direct) in values {
            match value {
                Value::Number(n) => flows.push(n),
                Value::Bool(flag) => flows.push(f64::from(u8::from(flag))),
                Value::Error(kind) => {
                    failure.get_or_insert(kind);
                }
                Value::Text(_) if direct => {
                    failure.get_or_insert(ErrorKind::Other(super::TEXT_IN_PARAMETERS.into()));
                }
                Value::Text(_) if from_array => {
                    failure.get_or_insert(invalid_argument());
                }
                _ => {}
            }
        }
    }
    if let Some(kind) = failure {
        return error(kind);
    }
    let terms: Vec<f64> = flows
        .iter()
        .enumerate()
        .map(|(index, flow)| flow / fmath::powf(1.0 + rate, count_as_float(index + 1)))
        .collect();
    finite(Sum::of(&terms))
}

fn effect(args: &mut Args<'_, '_>, effective: bool) -> Operand {
    match (args.number(0), args.number(1)) {
        (Ok(rate), Ok(periods)) => {
            let periods = periods.trunc();
            if rate <= 0.0 || periods < 1.0 {
                return error(invalid_argument());
            }
            finite(if effective {
                fmath::powf(1.0 + rate / periods, periods) - 1.0
            } else {
                (fmath::powf(1.0 + rate, 1.0 / periods) - 1.0) * periods
            })
        }
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

/// `PDURATION` and `RRI`.
fn duration(args: &mut Args<'_, '_>, periods: bool) -> Operand {
    match (args.number(0), args.number(1), args.number(2)) {
        (Ok(first), Ok(second), Ok(third)) => {
            if periods {
                let (rate, present, future) = (first, second, third);
                if rate <= 0.0 || present <= 0.0 || future <= 0.0 {
                    return error(invalid_argument());
                }
                finite(fmath::ln(future / present) / fmath::ln_1p(rate))
            } else {
                let (count, present, future) = (first, second, third);
                if count <= 0.0 || present == 0.0 {
                    return error(invalid_argument());
                }
                if (future / present) < 0.0 {
                    return error(ErrorKind::Num);
                }
                finite(fmath::powf(future / present, 1.0 / count) - 1.0)
            }
        }
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => error(kind),
    }
}

fn schedule(args: &mut Args<'_, '_>) -> Operand {
    let principal = match args.number(0) {
        Ok(principal) => principal,
        Err(kind) => return error(kind),
    };
    let mut rates: Vec<f64> = Vec::new();
    let mut take = |item: Item<'_>| match item {
        Item::Direct(Value::Number(n)) => rates.push(*n),
        Item::Cell(ValueRef::Number(n)) => rates.push(n),
        _ => {}
    };
    match args.operand(1) {
        Operand::Scalar(value) => take(Item::Direct(&value)),
        Operand::Area(area) => each_cell(args.site, area, &mut take),
        Operand::Areas(areas) => {
            for area in areas {
                each_cell(args.site, area, &mut take);
            }
        }
        Operand::Array(array) => {
            for value in &array.values {
                take(Item::Cell(super::as_ref(value)));
            }
        }
    }
    finite(
        rates
            .iter()
            .fold(principal, |total, rate| total * (1.0 + rate)),
    )
}

fn dollar(args: &mut Args<'_, '_>, decimal: bool) -> Operand {
    match (args.number(0), args.number(1)) {
        (Ok(price), Ok(fraction)) => {
            let fraction = fraction.trunc();
            if fraction < 1.0 {
                return error(invalid_argument());
            }
            let whole_part = price.trunc();
            let rest = price - whole_part;
            let digits = fmath::log10(fraction).ceil();
            let scale = fmath::powf(10_f64, digits);
            finite(if decimal {
                whole_part + rest * scale / fraction
            } else {
                whole_part + rest * fraction / scale
            })
        }
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

/// The cash flows of the argument at `at`: the numbers of a range or an array.
fn flows_of(args: &mut Args<'_, '_>, at: usize) -> Result<Vec<f64>, ErrorKind> {
    let values: Vec<Value> = match args.operand(at) {
        Operand::Scalar(Value::Error(kind)) => return Err(kind),
        Operand::Scalar(value) => vec![value],
        Operand::Area(area) => ordered_values(args.site, area, false),
        Operand::Areas(areas) => areas
            .into_iter()
            .flat_map(|area| ordered_values(args.site, area, false))
            .collect(),
        Operand::Array(array) => array.values,
    };
    let mut flows = Vec::new();
    for value in values {
        match value {
            Value::Number(n) => flows.push(n),
            Value::Bool(flag) => flows.push(f64::from(u8::from(flag))),
            Value::Error(kind) => return Err(kind),
            _ => {}
        }
    }
    Ok(flows)
}

fn declining_balance(args: &mut Args<'_, '_>) -> Operand {
    let values: Result<[f64; 5], ErrorKind> = (|| {
        Ok([
            args.number(0)?,
            args.number(1)?,
            args.number(2)?,
            args.number(3)?,
            optional(args, 4, 2.0)?,
        ])
    })();
    let [cost, salvage, life, period, factor] = match values {
        Ok(values) => values,
        Err(failure) => return error(failure),
    };
    if cost < 0.0
        || salvage < 0.0
        || salvage > cost
        || life <= 0.0
        || period < 1.0
        || period > life
        || factor <= 0.0
    {
        return error(invalid_argument());
    }
    // The value at the start of the period less the value at its end, which does not go under the salvage.
    let rate = factor / life;
    let (rate, before) = if rate >= 1.0 {
        (1.0, if same(period, 1.0) { cost } else { 0.0 })
    } else {
        (rate, cost * fmath::powf(1.0 - rate, period - 1.0))
    };
    let after = cost * fmath::powf(1.0 - rate, period);
    let depreciation = if after < salvage {
        before - salvage
    } else {
        before - after
    };
    finite(depreciation.max(0.0))
}

/// The longest life `DB` accepts; a longer one, even by a fraction of a period, is `Err:502`.
const DB_LIFE_LIMIT: f64 = 1200.0;

fn fixed_declining_balance(args: &mut Args<'_, '_>) -> Operand {
    let values: Result<[f64; 5], ErrorKind> = (|| {
        Ok([
            args.number(0)?,
            args.number(1)?,
            args.number(2)?,
            args.number(3)?,
            optional(args, 4, 12.0)?,
        ])
    })();
    let [cost, salvage, life, period, month] = match values {
        Ok(values) => values,
        Err(failure) => return error(failure),
    };
    let too_long = life > DB_LIFE_LIMIT;
    let (life, period, month) = (life.trunc(), period.trunc(), month.trunc());
    if too_long
        || cost < 0.0
        || salvage < 0.0
        || life <= 0.0
        || period <= 0.0
        || !(1.0..=12.0).contains(&month)
    {
        return error(invalid_argument());
    }
    let rate = ((1.0 - fmath::powf(salvage / cost, 1.0 / life)) * 1000.0).round() / 1000.0;
    if period > life + 1.0 {
        return finite(0.0);
    }
    if same(period, 1.0) {
        return finite(cost * rate * month / 12.0);
    }
    // The book value before the period: the first period depreciates a fraction of a year, then each
    // period takes the same fraction of what is left, as a power through the logarithm of the factor.
    let remaining = if same(period, 2.0) {
        1.0
    } else {
        fmath::exp((period - 2.0) * fmath::ln_1p(-rate))
    };
    let book = cost * remaining - cost * rate * (month / 12.0) * remaining;
    let paid = book * rate;
    finite(if same(period, life + 1.0) {
        paid * (12.0 - month) / 12.0
    } else {
        paid
    })
}

/// The net present value of `flows` at `rate` and its derivative with respect to the rate, each
/// added in the order of the flows as the oracle adds the numbers of a sum.
fn net_value(rate: f64, flows: &[f64]) -> (f64, f64) {
    let mut value = Sum::default();
    let mut slope = Sum::default();
    for (index, flow) in flows.iter().enumerate() {
        let exponent = count_as_float(index);
        value.push(flow / fmath::powf(1.0 + rate, exponent));
        slope.push(-exponent * flow / fmath::powf(1.0 + rate, exponent + 1.0));
    }
    (value.result(), slope.result())
}

/// The step of the iteration of `IRR` below which its last iterate is the answer.
const IRR_STEP: f64 = 1e-7;

/// The iterations of `IRR` before it is `Err:523`.
const IRR_ITERATIONS: u32 = 20;

fn internal_rate(args: &mut Args<'_, '_>) -> Operand {
    let flows = match flows_of(args, 0) {
        Ok(flows) => flows,
        Err(kind) => return error(kind),
    };
    let guess = match optional(args, 1, 0.1) {
        Ok(guess) => guess,
        Err(kind) => return error(kind),
    };
    let (positive, negative) = (
        flows.iter().any(|f| *f > 0.0),
        flows.iter().any(|f| *f < 0.0),
    );
    if !positive || !negative {
        return error(ErrorKind::Other("Err:523".into()));
    }
    let mut rate = guess;
    for _ in 0..IRR_ITERATIONS {
        let (value, slope) = net_value(rate, &flows);
        let next = rate - value / slope;
        if !next.is_finite() {
            break;
        }
        if (next - rate).abs() < IRR_STEP {
            return finite(next);
        }
        rate = next;
    }
    error(ErrorKind::Other("Err:523".into()))
}

fn modified_rate(args: &mut Args<'_, '_>) -> Operand {
    let flows = match flows_of(args, 0) {
        Ok(flows) => flows,
        Err(kind) => return error(kind),
    };
    match (args.number(1), args.number(2)) {
        (Ok(finance), Ok(reinvest)) => {
            let count = count_as_float(flows.len());
            let (mut positive, mut negative) = (0.0, 0.0);
            for (index, flow) in flows.iter().enumerate() {
                let exponent = count_as_float(index);
                if *flow > 0.0 {
                    positive += flow * fmath::powf(1.0 + reinvest, count - 1.0 - exponent);
                } else {
                    negative += flow / fmath::powf(1.0 + finance, exponent);
                }
            }
            if positive == 0.0 || negative == 0.0 {
                return error(invalid_argument());
            }
            finite(fmath::powf(-positive / negative, 1.0 / (count - 1.0)) - 1.0)
        }
        (Err(kind), _) | (_, Err(kind)) => error(kind),
    }
}

fn dated_flows(args: &mut Args<'_, '_>, solve: bool) -> Operand {
    let (rate_at, flows_at, dates_at) = if solve { (2, 0, 1) } else { (0, 1, 2) };
    let flows = flows_of(args, flows_at);
    let dates = flows_of(args, dates_at);
    let rate = if solve {
        optional(args, rate_at, 0.1)
    } else {
        args.number(rate_at)
    };
    let (flows, dates, mut rate) = match (flows, dates, rate) {
        (Ok(flows), Ok(dates), Ok(rate)) => (flows, dates, rate),
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
    };
    let too_few = !solve && (flows.len() < 2 || rate <= -1.0);
    if flows.len() != dates.len() || flows.is_empty() || too_few {
        return error(invalid_argument());
    }
    let value = |rate: f64| -> f64 {
        flows
            .iter()
            .zip(&dates)
            .map(|(flow, date)| flow / fmath::powf(1.0 + rate, (date - dates[0]) / 365.0))
            .sum()
    };
    if !solve {
        return finite(value(rate));
    }
    if !flows.iter().any(|f| *f > 0.0) || !flows.iter().any(|f| *f < 0.0) {
        return error(invalid_argument());
    }
    // Newton's method with the derivative written out, which stops when the step or the value is
    // under `XIRR_EPSILON`.
    let slope = |rate: f64| -> f64 {
        flows
            .iter()
            .zip(&dates)
            .skip(1)
            .fold(0.0, |total, (flow, date)| {
                let years = (date - dates[0]) / 365.0;
                total - years * flow / fmath::powf(1.0 + rate, years + 1.0)
            })
    };
    for _ in 0..XIRR_ITERATIONS {
        let at = value(rate);
        let next = rate - at / slope(rate);
        let step = (next - rate).abs();
        rate = next;
        if !next.is_finite() {
            return error(invalid_argument());
        }
        if step <= XIRR_EPSILON || at.abs() <= XIRR_EPSILON {
            return finite(rate);
        }
    }
    error(ErrorKind::Other("Err:523".into()))
}

/// The step or the value of `XIRR` at or under which its iterate is the answer.
const XIRR_EPSILON: f64 = 1e-10;

/// The iterations of `XIRR` before it is `Err:523`.
const XIRR_ITERATIONS: u32 = 50;

fn cumulative(args: &mut Args<'_, '_>, interest: bool) -> Operand {
    let values: Result<[f64; 6], ErrorKind> = (|| {
        Ok([
            args.number(0)?,
            args.number(1)?,
            args.number(2)?,
            args.number(3)?,
            args.number(4)?,
            args.number(5)?,
        ])
    })();
    let [rate, periods, present, first, last, kind] = match values {
        Ok(values) => values,
        Err(failure) => return error(failure),
    };
    let (periods, first, last) = (periods.trunc(), first.trunc(), last.trunc());
    if rate <= 0.0
        || periods < 1.0
        || present <= 0.0
        || first < 1.0
        || last < first
        || last > periods
        || !(same(kind, 0.0) || same(kind, 1.0))
    {
        return error(invalid_argument());
    }
    let pmt = payment(rate, periods, present, 0.0, kind);
    let mut total = 0.0;
    let mut period = first;
    while period <= last {
        let paid = interest_of(rate, period, pmt, present, kind);
        total += if interest { paid } else { pmt - paid };
        period += 1.0;
    }
    finite(total)
}
