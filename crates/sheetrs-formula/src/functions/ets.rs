//! The `FORECAST.ETS` functions: forecasts by exponential triple smoothing (additive error and
//! trend, additive or multiplicative seasonality).

use sheetrs_core::ErrorKind;

use super::matrix::{matrix_at, strict};
use super::normal_inverse::normal_quantile;
use super::{Args, Operand, Run, error, finite};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "FORECAST.ETS.ADD" => (3, 6, |a| forecast(a, false)),
        "FORECAST.ETS.MULT" => (3, 6, |a| forecast(a, true)),
        "FORECAST.ETS.PI.ADD" => (3, 7, |a| interval(a, false)),
        "FORECAST.ETS.PI.MULT" => (3, 7, |a| interval(a, true)),
        "FORECAST.ETS.SEASONALITY" => (2, 4, seasonality),
        "FORECAST.ETS.STAT.ADD" => (3, 6, |a| statistic(a, false)),
        "FORECAST.ETS.STAT.MULT" => (3, 6, |a| statistic(a, true)),
        _ => return None,
    })
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    name.starts_with("FORECAST.ETS")
}

fn invalid() -> ErrorKind {
    ErrorKind::Other(super::INVALID_ARGUMENT.into())
}

/// A series at a regular step: the first time, the step and the values.
struct Series {
    start: f64,
    step: f64,
    values: Vec<f64>,
}

/// The aggregate of the values at one time: `1` average, `2` and `3` count, `4` maximum,
/// `5` median, `6` minimum, `7` sum.
fn aggregate(mut values: Vec<f64>, how: i32) -> f64 {
    let count = crate::numbers::float(i64::try_from(values.len()).unwrap_or(1));
    values.sort_by(f64::total_cmp);
    match how {
        2 | 3 => count,
        4 => values[values.len() - 1],
        5 => {
            let middle = values.len() / 2;
            if values.len() % 2 == 1 {
                values[middle]
            } else {
                f64::midpoint(values[middle - 1], values[middle])
            }
        }
        6 => values[0],
        7 => values.iter().sum(),
        _ => values.iter().sum::<f64>() / count,
    }
}

fn series_of(
    args: &mut Args<'_, '_>,
    values_at: usize,
    completion: f64,
    how: i32,
) -> Result<Series, ErrorKind> {
    let (values, times) = (matrix_at(args, values_at)?, matrix_at(args, values_at + 1)?);
    if values.values.len() != times.values.len() {
        return Err(invalid());
    }
    let mut points: Vec<(f64, f64)> = Vec::new();
    for (value, time) in values.values.iter().zip(&times.values) {
        points.push((strict(time)?, strict(value)?));
    }
    points.sort_by(|a, b| a.0.total_cmp(&b.0));
    let mut merged: Vec<(f64, Vec<f64>)> = Vec::new();
    for (time, value) in points {
        match merged.last_mut() {
            Some((last, group)) if (*last - time).abs() < 1e-12 => group.push(value),
            _ => merged.push((time, vec![value])),
        }
    }
    if merged.len() < 2 {
        return Err(ErrorKind::Num);
    }
    let step = merged
        .windows(2)
        .map(|pair| pair[1].0 - pair[0].0)
        .fold(f64::INFINITY, f64::min);
    let start = merged[0].0;
    let span = merged[merged.len() - 1].0 - start;
    if !(span / step).is_finite() || span / step > 1_000_000.0 {
        return Err(invalid());
    }
    let count = crate::numbers::whole((span / step).round())
        .and_then(|n| usize::try_from(n).ok())
        .unwrap_or(0)
        + 1;
    let mut values = vec![f64::NAN; count];
    for (time, group) in merged {
        let at = (time - start) / step;
        if (at - at.round()).abs() > 1e-6 {
            return Err(invalid());
        }
        values[super::whole(at.round())] = aggregate(group, how);
    }
    for at in 0..count {
        if values[at].is_nan() {
            let before = (0..at).rev().find(|&i| !values[i].is_nan());
            let after = (at + 1..count).find(|&i| !values[i].is_nan());
            values[at] = match (completion != 0.0, before, after) {
                (true, Some(b), Some(a)) => {
                    let fraction = crate::numbers::float(i64::try_from(at - b).unwrap_or(0))
                        / crate::numbers::float(i64::try_from(a - b).unwrap_or(1));
                    values[b] + (values[a] - values[b]) * fraction
                }
                _ => 0.0,
            };
        }
    }
    Ok(Series {
        start,
        step,
        values,
    })
}

/// The fitted smoothing of a series.
struct Model {
    alpha: f64,
    beta: f64,
    gamma: f64,
    period: usize,
    level: f64,
    trend: f64,
    seasons: Vec<f64>,
    fitted: Vec<f64>,
    multiplicative: bool,
}

impl Model {
    /// The forecast `steps` after the last value.
    fn ahead(&self, steps: f64) -> f64 {
        let n = self.fitted.len();
        let at = |h: usize| {
            let base =
                self.level + crate::numbers::float(i64::try_from(h).unwrap_or(0)) * self.trend;
            let season = self.seasons[(n + h - 1) % self.period];
            if self.multiplicative {
                base * season
            } else {
                base + season
            }
        };
        let low = steps.floor();
        let (a, b) = (at(super::whole(low)), at(super::whole(low) + 1));
        a + (b - a) * (steps - low)
    }
}

/// Runs the smoothing with the parameters and gives the sum of squares of the errors and the model.
fn run(values: &[f64], period: usize, multiplicative: bool, parameters: [f64; 3]) -> (f64, Model) {
    let [alpha, beta, gamma] = parameters;
    let n = values.len();
    let m = period.max(1);
    let seasonal = m > 1 && n >= 2 * m;
    let mean = |slice: &[f64]| {
        slice.iter().sum::<f64>() / crate::numbers::float(i64::try_from(slice.len()).unwrap_or(1))
    };
    let (mut level, mut trend, mut seasons) = if seasonal {
        let (first, second) = (mean(&values[..m]), mean(&values[m..2 * m]));
        let trend = (second - first) / crate::numbers::float(i64::try_from(m).unwrap_or(1));
        let level =
            first - trend * (crate::numbers::float(i64::try_from(m).unwrap_or(1)) - 1.0) / 2.0;
        let seasons = (0..m)
            .map(|i| {
                let expected = level + trend * crate::numbers::float(i64::try_from(i).unwrap_or(0));
                if multiplicative {
                    values[i] / expected
                } else {
                    values[i] - expected
                }
            })
            .collect();
        (level, trend, seasons)
    } else {
        (
            values[0],
            values[1] - values[0],
            vec![if multiplicative { 1.0 } else { 0.0 }; m],
        )
    };
    let start = usize::from(!seasonal);
    let mut fitted = vec![values[0]; n];
    let mut sse = 0.0;
    if !seasonal {
        level = values[0];
    }
    for t in start..n {
        let season = seasons[t % m];
        let base = level + trend;
        let forecast = if multiplicative {
            base * season
        } else {
            base + season
        };
        fitted[t] = forecast;
        let miss = values[t] - forecast;
        sse += miss * miss;
        let deseasoned = if multiplicative {
            values[t] / season
        } else {
            values[t] - season
        };
        let new_level = alpha * deseasoned + (1.0 - alpha) * base;
        trend = beta * (new_level - level) + (1.0 - beta) * trend;
        if seasonal {
            seasons[t % m] = if multiplicative {
                gamma * values[t] / new_level + (1.0 - gamma) * season
            } else {
                gamma * (values[t] - new_level) + (1.0 - gamma) * season
            };
        }
        level = new_level;
    }
    let model = Model {
        alpha,
        beta,
        gamma,
        period: m,
        level,
        trend,
        seasons,
        fitted,
        multiplicative,
    };
    (sse, model)
}

/// The model that smooths the series best: the parameters from a search that narrows round the
/// best of a grid.
fn fit(values: &[f64], period: usize, multiplicative: bool) -> Model {
    let seasonal = period > 1 && values.len() >= 2 * period;
    let mut best = [0.0, 0.0, 0.0];
    let mut width = 0.5;
    let mut least = run(values, period, multiplicative, best).0;
    for _ in 0..40 {
        let mut moved = false;
        for slot in 0..3 {
            if slot == 2 && !seasonal {
                continue;
            }
            for direction in [-1.0, 1.0] {
                let mut trial = best;
                trial[slot] = (trial[slot] + direction * width).clamp(0.0, 1.0);
                let sse = run(values, period, multiplicative, trial).0;
                if sse < least - 1e-15 {
                    least = sse;
                    best = trial;
                    moved = true;
                }
            }
        }
        if !moved {
            width /= 2.0;
        }
    }
    run(values, period, multiplicative, best).1
}

/// The length of the season of a series: the lag that its deviations from a line repeat at.
fn detect_period(values: &[f64]) -> usize {
    let n = values.len();
    if n < 4 {
        return 1;
    }
    let count = crate::numbers::float(i64::try_from(n).unwrap_or(1));
    let mean_x = (count - 1.0) / 2.0;
    let mean_y = values.iter().sum::<f64>() / count;
    let (mut sxy, mut sxx) = (0.0, 0.0);
    for (i, y) in values.iter().enumerate() {
        let dx = crate::numbers::float(i64::try_from(i).unwrap_or(0)) - mean_x;
        sxy += dx * (y - mean_y);
        sxx += dx * dx;
    }
    let slope = sxy / sxx;
    let residuals: Vec<f64> = values
        .iter()
        .enumerate()
        .map(|(i, y)| {
            y - mean_y - slope * (crate::numbers::float(i64::try_from(i).unwrap_or(0)) - mean_x)
        })
        .collect();
    let energy: f64 = residuals.iter().map(|r| r * r).sum();
    if energy < 1e-12 {
        return 1;
    }
    let mut best = (1, 0.3);
    for lag in 2..=n / 2 {
        let sum: f64 = (lag..n).map(|i| residuals[i] * residuals[i - lag]).sum();
        let correlation = sum / energy;
        if correlation > best.1 {
            best = (lag, correlation);
        }
    }
    best.0
}

/// A number argument, `default` when it is left out.
fn number_at(args: &mut Args<'_, '_>, at: usize, default: f64) -> Result<f64, ErrorKind> {
    if at < args.len() && !args.missing[at] {
        args.number(at)
    } else {
        Ok(default)
    }
}

fn forecast(args: &mut Args<'_, '_>, multiplicative: bool) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let target = args.number(0)?;
        let (series, model) = model_of_shifted(args, 1, 3, multiplicative)?;
        let index = (target - series.start) / series.step;
        if !index.is_finite() || index.abs() > 1e9 {
            return Err(invalid());
        }
        let last = crate::numbers::float(i64::try_from(series.values.len() - 1).unwrap_or(0));
        if index <= last {
            let low = index.floor().max(0.0);
            let (a, b) = (
                model.fitted[super::whole(low)],
                model.fitted[(super::whole(low) + 1).min(series.values.len() - 1)],
            );
            return Ok(a + (b - a) * (index - low));
        }
        Ok(model.ahead(index - last))
    };
    match build(args) {
        Ok(value) => finite(value),
        Err(kind) => error(kind),
    }
}

/// The series of a call and its model, for a call whose values and timeline start at `data` and whose options start at
/// `options`.
fn model_of_shifted(
    args: &mut Args<'_, '_>,
    data: usize,
    options: usize,
    multiplicative: bool,
) -> Result<(Series, Model), ErrorKind> {
    let seasonal = number_at(args, options, 1.0)?.trunc();
    let completion = number_at(args, options + 1, 1.0)?;
    let how = number_at(args, options + 2, 1.0)?.trunc();
    if seasonal < 0.0 || !(1.0..=7.0).contains(&how) {
        return Err(invalid());
    }
    let series = series_of(
        args,
        data,
        completion,
        i32::try_from(super::whole(how)).unwrap_or(1),
    )?;
    let period = if (seasonal - 1.0).abs() < f64::EPSILON {
        detect_period(&series.values)
    } else if seasonal == 0.0 {
        1
    } else {
        super::whole(seasonal).min(series.values.len())
    };
    let model = fit(&series.values, period, multiplicative);
    Ok((series, model))
}

fn interval(args: &mut Args<'_, '_>, multiplicative: bool) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let target = args.number(0)?;
        let confidence = number_at(args, 3, 0.95)?;
        if !(confidence > 0.0 && confidence < 1.0) {
            return Err(invalid());
        }
        let (series, model) = model_of_shifted(args, 1, 4, multiplicative)?;
        let n = series.values.len();
        let sse: f64 = series
            .values
            .iter()
            .zip(&model.fitted)
            .map(|(y, f)| (y - f) * (y - f))
            .sum();
        let sigma = (sse / crate::numbers::float(i64::try_from(n).unwrap_or(1))).sqrt();
        let last = crate::numbers::float(i64::try_from(n - 1).unwrap_or(0));
        let steps = ((target - series.start) / series.step - last).max(1.0);
        let spread = sigma
            * (1.0
                + (steps - 1.0)
                    * model.alpha
                    * model.alpha
                    * (1.0
                        + steps * model.beta
                        + steps * (2.0 * steps - 1.0) / 6.0 * model.beta * model.beta))
                .sqrt();
        Ok(normal_quantile(f64::midpoint(1.0, confidence)) * spread)
    };
    match build(args) {
        Ok(value) => finite(value),
        Err(kind) => error(kind),
    }
}

fn seasonality(args: &mut Args<'_, '_>) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let completion = number_at(args, 2, 1.0)?;
        let how = number_at(args, 3, 1.0)?.trunc();
        if !(1.0..=7.0).contains(&how) {
            return Err(invalid());
        }
        let series = series_of(
            args,
            0,
            completion,
            i32::try_from(super::whole(how)).unwrap_or(1),
        )?;
        Ok(crate::numbers::float(
            i64::try_from(detect_period(&series.values)).unwrap_or(1),
        ))
    };
    match build(args) {
        Ok(value) => finite(value),
        Err(kind) => error(kind),
    }
}

fn statistic(args: &mut Args<'_, '_>, multiplicative: bool) -> Operand {
    let build = |args: &mut Args<'_, '_>| {
        let kind = args.number(2)?.trunc();
        if !(1.0..=9.0).contains(&kind) {
            return Err(invalid());
        }
        let (series, model) = model_of_shifted(args, 0, 3, multiplicative)?;
        let n = series.values.len();
        let errors: Vec<f64> = series
            .values
            .iter()
            .zip(&model.fitted)
            .map(|(y, f)| y - f)
            .collect();
        let count = crate::numbers::float(i64::try_from(n).unwrap_or(1));
        let mae = errors.iter().map(|e| e.abs()).sum::<f64>() / count;
        Ok(match super::whole(kind) {
            1 => model.alpha,
            2 => model.beta,
            3 => model.gamma,
            4 => {
                let naive: f64 = series
                    .values
                    .windows(2)
                    .map(|w| (w[1] - w[0]).abs())
                    .sum::<f64>()
                    / (count - 1.0);
                if naive == 0.0 { 0.0 } else { mae / naive }
            }
            5 => {
                errors
                    .iter()
                    .zip(&series.values)
                    .zip(&model.fitted)
                    .map(|((e, y), f)| {
                        if y.abs() + f.abs() == 0.0 {
                            0.0
                        } else {
                            2.0 * e.abs() / (y.abs() + f.abs())
                        }
                    })
                    .sum::<f64>()
                    / count
            }
            6 => mae,
            7 => (errors.iter().map(|e| e * e).sum::<f64>() / count).sqrt(),
            8 => series.step,
            _ => crate::numbers::float(i64::try_from(model.period).unwrap_or(1)),
        })
    };
    match build(args) {
        Ok(value) => finite(value),
        Err(kind) => error(kind),
    }
}
