//! The financial functions of the catalog on securities and on the depreciation of assets.

use crate::fmath;
use sheetrs_core::ErrorKind;

use super::calendar::{days_in_month, fraction_of_year, thirty_day_months, us_days360};
use super::{Args, Operand, Run, days_of, error, number};
use crate::dates::{civil_from_days, days_from_civil, zero_of};
use crate::eval::same;

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    matches!(name, "ODDFPRICE" | "ODDFYIELD" | "ODDLPRICE" | "ODDLYIELD")
}

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "DISC" => (4, 5, discount),
        "PRICEDISC" => (4, 5, price_discount),
        "YIELDDISC" => (4, 5, yield_discount),
        "INTRATE" => (4, 5, interest_rate),
        "RECEIVED" => (4, 5, received),
        "ACCRINTM" => (4, 5, accrued_at_maturity),
        "ACCRINT" => (6, 7, accrued),
        "PRICEMAT" => (5, 6, price_at_maturity),
        "YIELDMAT" => (5, 6, yield_at_maturity),
        "TBILLPRICE" => (3, 3, bill_price),
        "TBILLYIELD" => (3, 3, bill_yield),
        "TBILLEQ" => (3, 3, bill_equivalent),
        "COUPDAYBS" => (3, 4, |a| coupon(a, Coupon::DaysSincePrevious)),
        "COUPDAYS" => (3, 4, |a| coupon(a, Coupon::DaysInPeriod)),
        "COUPDAYSNC" => (3, 4, |a| coupon(a, Coupon::DaysToNext)),
        "COUPNCD" => (3, 4, |a| coupon(a, Coupon::Next)),
        "COUPNUM" => (3, 4, |a| coupon(a, Coupon::Count)),
        "COUPPCD" => (3, 4, |a| coupon(a, Coupon::Previous)),
        "PRICE" => (6, 7, price),
        "YIELD" => (6, 7, yield_to_maturity),
        "DURATION" => (5, 6, |a| duration(a, false)),
        "MDURATION" => (5, 6, |a| duration(a, true)),
        "ODDLPRICE" => (7, 8, |a| odd_last(a, false)),
        "ODDLYIELD" => (7, 8, |a| odd_last(a, true)),
        "ODDFPRICE" => (8, 9, |a| odd_first(a, false)),
        "ODDFYIELD" => (8, 9, |a| odd_first(a, true)),
        "VDB" => (5, 7, variable_depreciation),
        "AMORLINC" => (6, 7, |a| french_depreciation(a, false)),
        "AMORDEGRC" => (6, 7, |a| french_depreciation(a, true)),
        _ => return None,
    })
}

fn invalid() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

type Outcome = Result<f64, ErrorKind>;

fn finished(outcome: Outcome) -> Operand {
    match outcome {
        Ok(value) if value.is_finite() => number(value),
        Ok(_) => error(ErrorKind::Num),
        Err(kind) => error(kind),
    }
}

/// A date argument, as the days since 1970-01-01.
fn date_at(args: &mut Args<'_, '_>, at: usize) -> Result<i64, ErrorKind> {
    let serial = args.number(at)?;
    days_of(args, serial)
        .map(|(days, _)| days)
        .ok_or_else(invalid)
}

/// The basis of the day count, `0` when it is left out.
fn basis_at(args: &mut Args<'_, '_>, at: usize) -> Result<u8, ErrorKind> {
    if at < args.len() && !args.missing[at] {
        crate::numbers::whole(args.number(at)?.trunc())
            .and_then(|basis| u8::try_from(basis).ok())
            .filter(|basis| *basis <= 4)
            .ok_or_else(invalid)
    } else {
        Ok(0)
    }
}

/// Whether a number is a frequency of coupons in a year.
fn is_frequency(value: f64) -> bool {
    crate::numbers::whole(value.trunc()).is_some_and(|n| matches!(n, 1 | 2 | 4))
}

fn years(low: i64, high: i64, basis: u8) -> Outcome {
    fraction_of_year(low.min(high), low.max(high), f64::from(basis)).ok_or_else(invalid)
}

/// The settlement and maturity with the numbers that follow, for the functions on a security with
/// a price or a rate: the dates are in order.
struct Security {
    settlement: i64,
    maturity: i64,
    basis: u8,
}

impl Security {
    fn read(args: &mut Args<'_, '_>, basis_at_index: usize) -> Result<Self, ErrorKind> {
        let (settlement, maturity) = (date_at(args, 0)?, date_at(args, 1)?);
        let basis = basis_at(args, basis_at_index)?;
        if settlement >= maturity {
            return Err(invalid());
        }
        Ok(Self {
            settlement,
            maturity,
            basis,
        })
    }

    fn years(&self) -> Outcome {
        years(self.settlement, self.maturity, self.basis)
    }

    /// The part of a year to divide by, an invalid argument when the basis counts no day between
    /// the dates.
    fn divisor(&self) -> Outcome {
        let years = self.years()?;
        if years == 0.0 {
            return Err(invalid());
        }
        Ok(years)
    }
}

fn numbers<const N: usize>(args: &mut Args<'_, '_>, first: usize) -> Result<[f64; N], ErrorKind> {
    let mut out = [0.0; N];
    for (offset, slot) in out.iter_mut().enumerate() {
        *slot = args.number(first + offset)?;
    }
    Ok(out)
}

fn discount(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let security = Security::read(args, 4)?;
        let [price, redemption] = numbers(args, 2)?;
        if price <= 0.0 || redemption <= 0.0 {
            return Err(invalid());
        }
        Ok((1.0 - price / redemption) / security.divisor()?)
    })())
}

fn price_discount(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let security = Security::read(args, 4)?;
        let [rate, redemption] = numbers(args, 2)?;
        if rate <= 0.0 || redemption <= 0.0 {
            return Err(invalid());
        }
        Ok(redemption * (1.0 - rate * security.years()?))
    })())
}

fn yield_discount(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let security = Security::read(args, 4)?;
        let [price, redemption] = numbers(args, 2)?;
        if price <= 0.0 || redemption <= 0.0 {
            return Err(invalid());
        }
        Ok((redemption / price - 1.0) / security.divisor()?)
    })())
}

fn interest_rate(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let security = Security::read(args, 4)?;
        let [investment, redemption] = numbers(args, 2)?;
        if investment <= 0.0 || redemption <= 0.0 {
            return Err(invalid());
        }
        Ok((redemption / investment - 1.0) / security.years()?)
    })())
}

fn received(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let security = Security::read(args, 4)?;
        let [investment, rate] = numbers(args, 2)?;
        if investment <= 0.0 || rate <= 0.0 {
            return Err(invalid());
        }
        Ok(investment / (1.0 - rate * security.years()?))
    })())
}

fn accrued_at_maturity(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let (issue, settlement) = (date_at(args, 0)?, date_at(args, 1)?);
        let [rate, par] = numbers(args, 2)?;
        let basis = basis_at(args, 4)?;
        if rate <= 0.0 || par <= 0.0 || issue >= settlement {
            return Err(invalid());
        }
        Ok(par * rate * years(issue, settlement, basis)?)
    })())
}

fn accrued(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let (issue, _first, settlement) = (date_at(args, 0)?, date_at(args, 1)?, date_at(args, 2)?);
        let [rate, par, frequency] = numbers(args, 3)?;
        let basis = basis_at(args, 6)?;
        if rate <= 0.0 || par <= 0.0 || !is_frequency(frequency) || issue >= settlement {
            return Err(invalid());
        }
        Ok(par * rate * years(issue, settlement, basis)?)
    })())
}

fn price_at_maturity(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let security = Security::read(args, 5)?;
        let issue = date_at(args, 2)?;
        let [rate, yield_rate] = numbers(args, 3)?;
        if rate < 0.0 || yield_rate < 0.0 || issue > security.settlement {
            return Err(invalid());
        }
        let issue_to_maturity = years(issue, security.maturity, security.basis)?;
        let issue_to_settlement = years(issue, security.settlement, security.basis)?;
        let settlement_to_maturity = security.years()?;
        let mut value = 1.0 + issue_to_maturity * rate;
        value /= 1.0 + settlement_to_maturity * yield_rate;
        value -= issue_to_settlement * rate;
        Ok(value * 100.0)
    })())
}

fn yield_at_maturity(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let security = Security::read(args, 5)?;
        let issue = date_at(args, 2)?;
        let [rate, price] = numbers(args, 3)?;
        if rate < 0.0 || price <= 0.0 || issue > security.settlement {
            return Err(invalid());
        }
        let issue_to_maturity = years(issue, security.maturity, security.basis)?;
        let issue_to_settlement = years(issue, security.settlement, security.basis)?;
        let settlement_to_maturity = security.years()?;
        let mut value = 1.0 + issue_to_maturity * rate;
        value /= price / 100.0 + issue_to_settlement * rate;
        value -= 1.0;
        Ok(value / settlement_to_maturity)
    })())
}

/// The settlement and the maturity of a treasury bill.
fn bill(args: &mut Args<'_, '_>) -> Result<(i64, i64), ErrorKind> {
    let (settlement, maturity) = (date_at(args, 0)?, date_at(args, 1)?);
    if settlement > maturity {
        return Err(invalid());
    }
    Ok((settlement, maturity))
}

fn bill_price(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let (settlement, maturity) = bill(args)?;
        let rate = args.number(2)?;
        let days = thirty_day_months(settlement, maturity + 1, false);
        if rate <= 0.0 || days % 360 == 0 {
            return Err(invalid());
        }
        Ok(100.0 * (1.0 - rate * crate::numbers::float(days) / 360.0))
    })())
}

fn bill_yield(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let (settlement, maturity) = bill(args)?;
        let price = args.number(2)?;
        // The settlement day is counted, so the year of 360 days is 361.
        let days = us_days360(settlement, maturity) + 1;
        if price <= 0.0 || maturity == settlement || days > 360 {
            return Err(invalid());
        }
        Ok((100.0 / price - 1.0) / crate::numbers::float(days) * 360.0)
    })())
}

fn bill_equivalent(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let (settlement, maturity) = bill(args)?;
        let rate = args.number(2)?;
        let days = us_days360(settlement, maturity + 1);
        let discounted = 360.0 - rate * crate::numbers::float(days);
        if rate <= 0.0 || days > 360 || discounted == 0.0 {
            return Err(invalid());
        }
        Ok(365.0 * rate / discounted)
    })())
}

#[derive(Clone, Copy)]
enum Coupon {
    DaysSincePrevious,
    DaysInPeriod,
    DaysToNext,
    Next,
    Count,
    Previous,
}

/// The coupon dates around the settlement: the previous one, the next one and how many are left
/// from the settlement to the maturity.
struct Schedule {
    previous: i64,
    next: i64,
    count: i64,
    frequency: f64,
}

fn add_months(days: i64, months: i64, end_of_month: bool) -> i64 {
    let (year, month, day) = civil_from_days(days);
    let total = year * 12 + (month - 1) + months;
    let (new_year, new_month) = (total.div_euclid(12), total.rem_euclid(12) + 1);
    let last = days_in_month(new_year, new_month);
    let new_day = if end_of_month { last } else { day.min(last) };
    days_from_civil(new_year, new_month, new_day)
}

impl Schedule {
    fn of(settlement: i64, maturity: i64, frequency: f64) -> Result<Self, ErrorKind> {
        let per_year = crate::numbers::whole(frequency.trunc())
            .filter(|n| matches!(n, 1 | 2 | 4))
            .ok_or_else(invalid)?;
        if settlement >= maturity {
            return Err(invalid());
        }
        let frequency = crate::numbers::float(per_year);
        let step = 12 / per_year;
        let (year, month, day) = civil_from_days(maturity);
        let end_of_month = day == days_in_month(year, month);
        let mut count = 0;
        let mut next = maturity;
        loop {
            let previous = add_months(maturity, -(count + 1) * step, end_of_month);
            count += 1;
            if previous <= settlement {
                return Ok(Self {
                    previous,
                    next,
                    count,
                    frequency,
                });
            }
            next = previous;
        }
    }

    /// The days from `low` to `high` by `basis`: of months of 30 days for `0` and `4`, the days
    /// themselves otherwise.
    fn days(low: i64, high: i64, basis: u8) -> f64 {
        crate::numbers::float(match basis {
            0 => thirty_day_months(low, high, false),
            4 => thirty_day_months(low, high, true),
            _ => high - low,
        })
    }

    fn since_previous(&self, settlement: i64, basis: u8) -> f64 {
        Self::days(self.previous, settlement, basis)
    }

    fn in_period(&self, basis: u8) -> f64 {
        match basis {
            1 => crate::numbers::float(self.next - self.previous),
            3 => 365.0 / self.frequency,
            _ => 360.0 / self.frequency,
        }
    }

    fn to_next(&self, settlement: i64, basis: u8) -> f64 {
        if matches!(basis, 0 | 4) {
            self.in_period(basis) - self.since_previous(settlement, basis)
        } else {
            crate::numbers::float(self.next - settlement)
        }
    }
}

fn coupon(args: &mut Args<'_, '_>, what: Coupon) -> Operand {
    finished((|| {
        let (settlement, maturity) = (date_at(args, 0)?, date_at(args, 1)?);
        let frequency = args.number(2)?.trunc();
        let basis = basis_at(args, 3)?;
        let schedule = Schedule::of(settlement, maturity, frequency)?;
        let zero = zero_of(args.site.workbook.date_system());
        Ok(match what {
            Coupon::DaysSincePrevious => schedule.since_previous(settlement, basis),
            Coupon::DaysInPeriod => schedule.in_period(basis),
            Coupon::DaysToNext => schedule.to_next(settlement, basis),
            Coupon::Next => crate::numbers::float(schedule.next - zero),
            Coupon::Previous => crate::numbers::float(schedule.previous - zero),
            Coupon::Count => crate::numbers::float(schedule.count),
        })
    })())
}

/// The inputs of the functions on a bond with coupons, and what they give for a yield.
struct Bond {
    settlement: i64,
    maturity: i64,
    rate: f64,
    frequency: f64,
    basis: u8,
    schedule: Schedule,
}

impl Bond {
    /// Reads the dates, the rate and the frequency; `later` is the place of the argument after the
    /// price or the yield, where the redemption (when `redemption`) and the frequency start.
    fn read(args: &mut Args<'_, '_>, frequency_at: usize) -> Result<Self, ErrorKind> {
        let (settlement, maturity) = (date_at(args, 0)?, date_at(args, 1)?);
        let rate = args.number(2)?;
        let frequency = args.number(frequency_at)?.trunc();
        let basis = basis_at(args, frequency_at + 1)?;
        if rate < 0.0 {
            return Err(invalid());
        }
        let schedule = Schedule::of(settlement, maturity, frequency)?;
        Ok(Self {
            settlement,
            maturity,
            rate,
            frequency,
            basis,
            schedule,
        })
    }

    /// The price of 100 at a yield, for the redemption.
    fn price(&self, yield_rate: f64, redemption: f64) -> f64 {
        let schedule = &self.schedule;
        let period = schedule.in_period(self.basis);
        let to_next = schedule.to_next(self.settlement, self.basis) / period;
        let count = crate::numbers::float(schedule.count);
        let growth = 1.0 + yield_rate / self.frequency;
        let mut value = redemption / fmath::powf(growth, count - 1.0 + to_next);
        let coupon = 100.0 * self.rate / self.frequency;
        for step in 0..schedule.count {
            value += coupon / fmath::powf(growth, crate::numbers::float(step) + to_next);
        }
        value - coupon * schedule.since_previous(self.settlement, self.basis) / period
    }
}

fn price(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let yield_rate = args.number(3)?;
        let redemption = args.number(4)?;
        let bond = Bond::read(args, 5)?;
        if yield_rate < 0.0 || redemption <= 0.0 {
            return Err(invalid());
        }
        Ok(bond.price(yield_rate, redemption))
    })())
}

fn yield_to_maturity(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let target = args.number(3)?;
        let redemption = args.number(4)?;
        let bond = Bond::read(args, 5)?;
        if target <= 0.0 || redemption <= 0.0 {
            return Err(invalid());
        }
        // The price falls as the yield rises: bisection between a low and a high yield.
        let (mut low, mut high) = (0.0_f64, 1.0_f64);
        while bond.price(high, redemption) > target && high < 1e6 {
            high *= 2.0;
        }
        if bond.price(low, redemption) < target {
            low = -0.99;
        }
        for _ in 0..200 {
            let middle = f64::midpoint(low, high);
            if bond.price(middle, redemption) > target {
                low = middle;
            } else {
                high = middle;
            }
        }
        Ok(f64::midpoint(low, high))
    })())
}

fn duration(args: &mut Args<'_, '_>, modified: bool) -> Operand {
    finished((|| {
        let bond = {
            let yield_rate = args.number(3)?;
            let bond = Bond::read(args, 4)?;
            if yield_rate < 0.0 {
                return Err(invalid());
            }
            (bond, yield_rate)
        };
        let (bond, yield_rate) = bond;
        let schedule = &bond.schedule;
        let year_fraction = years(bond.settlement, bond.maturity, bond.basis)?;
        let count = crate::numbers::float(schedule.count);
        let coupon = bond.rate * 100.0 / bond.frequency;
        let growth = 1.0 + yield_rate / bond.frequency;
        let shift = year_fraction * bond.frequency - count;
        let mut total = 0.0;
        let mut weight = 0.0;
        for step in 1..=schedule.count {
            let t = crate::numbers::float(step) + shift;
            total += t * coupon / fmath::powf(growth, t);
            weight += coupon / fmath::powf(growth, t);
        }
        let last = count + shift;
        total += last * 100.0 / fmath::powf(growth, last);
        weight += 100.0 / fmath::powf(growth, last);
        let mut value = total / weight / bond.frequency;
        if modified {
            value /= growth;
        }
        Ok(value)
    })())
}

/// The book value of an asset after `period` whole periods: declining by `factor` of its value
/// over the life, then in a straight line from the period where that gives more, when `switch`.
fn book_value(cost: f64, salvage: f64, life: f64, factor: f64, period: f64, switch: bool) -> f64 {
    let ratio = 1.0 - factor / life;
    let mut switched_at = None;
    if switch {
        let mut at = 0.0;
        while at < life {
            let book = cost * fmath::powf(ratio, at);
            if (book - salvage) / (life - at) > book * factor / life {
                switched_at = Some(at);
                break;
            }
            at += 1.0;
        }
    }
    let value = match switched_at {
        Some(at) if period > at => {
            let book = cost * fmath::powf(ratio, at);
            book - (book - salvage) * (period - at) / (life - at)
        }
        _ => cost * fmath::powf(ratio, period),
    };
    value.max(salvage)
}

/// The depreciation of an asset by the end of period `end`, which can be a fraction of a period.
fn depreciated_by(cost: f64, salvage: f64, life: f64, factor: f64, end: f64, switch: bool) -> f64 {
    let whole = end.floor();
    let by = |period: f64| cost - book_value(cost, salvage, life, factor, period, switch);
    by(whole) + (by(whole + 1.0) - by(whole)) * (end - whole)
}

fn variable_depreciation(args: &mut Args<'_, '_>) -> Operand {
    finished((|| {
        let [cost, salvage, life, start, end] = numbers(args, 0)?;
        let factor = if args.len() > 5 && !args.missing[5] {
            args.number(5)?
        } else {
            2.0
        };
        let no_switch = args.len() > 6 && !args.missing[6] && args.number(6)? != 0.0;
        if cost < 0.0
            || salvage < 0.0
            || salvage > cost
            || life <= 0.0
            || start < 0.0
            || end < start
            || end > life
            || life > 1e6
            || factor <= 0.0
        {
            return Err(invalid());
        }
        let by = |t: f64| depreciated_by(cost, salvage, life, factor, t, !no_switch);
        Ok(by(end) - by(start))
    })())
}

fn french_depreciation(args: &mut Args<'_, '_>, degressive: bool) -> Operand {
    finished((|| {
        let cost = args.number(0)?;
        let (purchase, first_end) = (date_at(args, 1)?, date_at(args, 2)?);
        let [salvage, period, rate] = numbers(args, 3)?;
        let basis = basis_at(args, 6)?;
        if cost <= 0.0
            || salvage < 0.0
            || salvage > cost
            || rate <= 0.0
            || period < 0.0
            || purchase > first_end
        {
            return Err(invalid());
        }
        let period = period.trunc();
        let first = years(purchase, first_end, basis)?;
        if degressive {
            let usable = 1.0 / rate;
            let coefficient = if usable < 3.0 {
                1.0
            } else if usable < 5.0 {
                1.5
            } else if usable <= 6.0 {
                2.0
            } else {
                2.5
            };
            let rate = rate * coefficient;
            let round = |value: f64| value.abs().round().copysign(value);
            let mut last = round(first * rate * cost);
            let mut book = cost - last;
            let mut rest = book - salvage;
            let mut step = 0.0;
            while step < period {
                last = round(rate * book);
                rest -= last;
                if last == 0.0 {
                    break;
                }
                if rest < 0.0 {
                    return Ok(if period - step <= 1.0 {
                        round(book * 0.5)
                    } else {
                        0.0
                    });
                }
                book -= last;
                step += 1.0;
            }
            Ok(last)
        } else {
            let one = cost * rate;
            let initial = first * rate * cost;
            let full = ((cost - salvage - initial) / one).trunc();
            Ok(if period == 0.0 {
                initial
            } else if period <= full {
                one
            } else if same(period, full + 1.0) {
                cost - salvage - one * full - initial
            } else {
                0.0
            })
        }
    })())
}

/// `ODDLPRICE` and `ODDLYIELD`: a security whose last coupon period is odd.
fn odd_last(args: &mut Args<'_, '_>, yield_asked: bool) -> Operand {
    finished((|| {
        let (settlement, maturity, last) =
            (date_at(args, 0)?, date_at(args, 1)?, date_at(args, 2)?);
        let [rate, given] = numbers(args, 3)?;
        let [redemption, frequency] = numbers(args, 5)?;
        let basis = basis_at(args, 7)?;
        if !is_frequency(frequency)
            || settlement >= maturity
            || last >= settlement
            || rate <= 0.0
            || given < 0.0
            || (yield_asked && given <= 0.0)
            || redemption <= 0.0
        {
            return Err(invalid());
        }
        let per_year = frequency.trunc();
        let accrued = years(last, settlement, basis)? * per_year;
        let to_maturity = years(settlement, maturity, basis)? * per_year;
        let since_last = years(last, maturity, basis)? * per_year;
        let coupon = 100.0 * rate / per_year;
        let full = redemption + since_last * coupon;
        let interest = accrued * coupon;
        if yield_asked {
            let base = given + interest;
            Ok((full - base) / base / to_maturity * per_year)
        } else {
            Ok(full / (1.0 + to_maturity * given / per_year) - interest)
        }
    })())
}

/// `ODDFPRICE` and `ODDFYIELD`: the oracle answers `#VALUE!` where the arguments are valid.
fn odd_first(args: &mut Args<'_, '_>, yield_asked: bool) -> Operand {
    finished((|| {
        let (settlement, maturity, issue, first) = (
            date_at(args, 0)?,
            date_at(args, 1)?,
            date_at(args, 2)?,
            date_at(args, 3)?,
        );
        let [rate, given, redemption, frequency] = numbers(args, 4)?;
        let basis = basis_at(args, 8)?;
        let _ = redemption;
        if !is_frequency(frequency)
            || issue >= settlement
            || settlement >= first
            || first > maturity
            || rate < 0.0
            || given < 0.0
            || (yield_asked && given <= 0.0)
        {
            return Err(invalid());
        }
        let _ = basis;
        Err(ErrorKind::Value)
    })())
}
