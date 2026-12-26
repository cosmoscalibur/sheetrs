//! The changes that a color of a theme carries as children, as `LibreOffice` applies them one
//! after another: in the channels, in the linear channels or in hue, saturation and luminance,
//! each held in whole units.

use sheetrs_formula::numbers::whole;

/// The units of a whole share, `100%`.
const UNITS: i64 = 100_000;
/// The units of a degree of hue.
const DEGREE: i64 = 60_000;
/// The units of a turn of hue.
const TURN: i64 = 360 * DEGREE;
/// The exponent that makes a channel linear.
const GAMMA: f64 = 2.3;

/// A color in the terms of the last change that was applied to it.
#[derive(Clone, Copy)]
enum Color {
    /// The channels, from 0 to 255.
    Channels([i64; 3]),
    /// The linear channels, in units.
    Linear([i64; 3]),
    /// Hue, saturation and luminance, in units.
    Hsl([i64; 3]),
}

/// `color` after the changes `modifiers`, each the name of its element and its `val`, in order.
/// An element that changes no color (`alpha`) or a value out of its range leaves it as it is.
pub(super) fn modified(color: u32, modifiers: &[(String, i64)]) -> u32 {
    let [_, red, green, blue] = color.to_be_bytes();
    let start = Color::Channels([red, green, blue].map(i64::from));
    packed(
        modifiers
            .iter()
            .fold(start, |color, (name, value)| apply(color, name, *value))
            .channels(),
    )
}

/// `color` with its luminance moved by the share `tint`, as the `tint` of a color of a sheet
/// moves it, the new luminance cut to a unit.
pub(super) fn lightened(color: u32, tint: f64) -> u32 {
    let [_, red, green, blue] = color.to_be_bytes();
    let [hue, saturation, luminance] = hsl_of_channels([red, green, blue].map(i64::from));
    let luminance = if tint < 0.0 {
        float(luminance) * (1.0 + tint)
    } else {
        float(luminance) * (1.0 - tint) + float(UNITS) * tint
    };
    packed(channels_of_hsl([
        hue,
        saturation,
        truncated(luminance, UNITS),
    ]))
}

fn packed([red, green, blue]: [i64; 3]) -> u32 {
    let byte = |value: i64| u32::try_from(value.clamp(0, 255)).unwrap_or(0);
    byte(red) << 16 | byte(green) << 8 | byte(blue)
}

fn apply(color: Color, name: &str, value: i64) -> Color {
    let set = |old: i64, max: i64| {
        if (0..=max).contains(&value) {
            value
        } else {
            old
        }
    };
    let scaled = |old: i64, max: i64| truncated(float(old) * float(value) / float(UNITS), max);
    let moved = |old: i64, max: i64| old.saturating_add(value).clamp(0, max);
    let linear = |change: &dyn Fn(i64) -> i64| Color::Linear(color.linear().map(change));
    let one_linear = |at: usize, change: &dyn Fn(i64, i64) -> i64| {
        let mut channels = color.linear();
        if let Some(channel) = channels.get_mut(at) {
            *channel = change(*channel, UNITS);
        }
        Color::Linear(channels)
    };
    let one_of_hsl = |at: usize, change: &dyn Fn(i64, i64) -> i64| {
        let mut hsl = color.hsl();
        let max = if at == 0 { TURN } else { UNITS };
        if let Some(part) = hsl.get_mut(at) {
            *part = change(*part, max);
        }
        // A color made black or white stays gray when its luminance changes again.
        if at == 2 && (hsl[2] == 0 || hsl[2] == UNITS) {
            hsl[1] = 0;
        }
        Color::Hsl(hsl)
    };
    let in_range = (0..=UNITS).contains(&value);
    let factor = float(value) / float(UNITS);
    match name {
        "red" => one_linear(0, &set),
        "redMod" => one_linear(0, &scaled),
        "redOff" => one_linear(0, &moved),
        "green" => one_linear(1, &set),
        "greenMod" => one_linear(1, &scaled),
        "greenOff" => one_linear(1, &moved),
        "blue" => one_linear(2, &set),
        "blueMod" => one_linear(2, &scaled),
        "blueOff" => one_linear(2, &moved),
        "hue" => one_of_hsl(0, &set),
        "hueMod" => one_of_hsl(0, &scaled),
        "hueOff" => one_of_hsl(0, &moved),
        "sat" => one_of_hsl(1, &set),
        "satMod" => one_of_hsl(1, &scaled),
        "satOff" => one_of_hsl(1, &moved),
        "lum" => one_of_hsl(2, &set),
        "lumMod" => one_of_hsl(2, &scaled),
        "lumOff" => one_of_hsl(2, &moved),
        // The office makes the color linear before it looks at the value.
        "shade" => linear(&|channel| {
            if in_range {
                truncated(float(channel) * factor, UNITS)
            } else {
                channel
            }
        }),
        "tint" => linear(&|channel| {
            if in_range {
                truncated(float(UNITS) - float(UNITS - channel) * factor, UNITS)
            } else {
                channel
            }
        }),
        "gray" => {
            let [red, green, blue] = color.channels();
            Color::Channels([(red * 22 + green * 72 + blue * 6) / 100; 3])
        }
        "comp" => {
            let [hue, saturation, luminance] = color.hsl();
            Color::Hsl([(hue + 180 * DEGREE) % TURN, saturation, luminance])
        }
        "inv" => linear(&|channel| UNITS - channel),
        "gamma" => linear(&|channel| powered(channel, 1.0 / GAMMA)),
        "invGamma" => linear(&|channel| powered(channel, GAMMA)),
        _ => color,
    }
}

impl Color {
    fn channels(self) -> [i64; 3] {
        match self {
            Self::Channels(channels) => channels,
            Self::Linear(linear) => {
                linear.map(|channel| powered(channel, 1.0 / GAMMA) * 255 / UNITS)
            }
            Self::Hsl(hsl) => channels_of_hsl(hsl),
        }
    }

    fn linear(self) -> [i64; 3] {
        match self {
            Self::Linear(linear) => linear,
            other => other
                .channels()
                .map(|channel| powered(channel * UNITS / 255, GAMMA)),
        }
    }

    fn hsl(self) -> [i64; 3] {
        match self {
            Self::Hsl(hsl) => hsl,
            other => hsl_of_channels(other.channels()),
        }
    }
}

fn float(value: i64) -> f64 {
    i32::try_from(value).map_or(f64::from(i32::MAX), f64::from)
}

/// `value` cut to a whole number from 0 to `max`.
fn truncated(value: f64, max: i64) -> i64 {
    whole(value.clamp(0.0, float(max))).unwrap_or(0)
}

/// The share `units` raised to `exponent`, rounded to units.
fn powered(units: i64, exponent: f64) -> i64 {
    let share = float(units) / float(UNITS);
    truncated(libm::pow(share, exponent) * float(UNITS) + 0.5, UNITS)
}

fn hsl_of_channels(channels: [i64; 3]) -> [i64; 3] {
    let [red, green, blue] = channels.map(|channel| float(channel) / 255.0);
    let low = red.min(green).min(blue);
    let high = red.max(green).max(blue);
    let range = high - low;
    let rounded = |value: f64| whole(value + 0.5).unwrap_or(0);
    let [first, second, third] = channels;
    let top = first.max(second).max(third);
    let hue = |part: f64, from: f64| rounded((part / range * 60.0 + from) * float(DEGREE));
    let hue = if first == second && second == third {
        0
    } else if first == top {
        hue(green - blue, 360.0) % TURN
    } else if second == top {
        hue(blue - red, 120.0)
    } else {
        hue(red - green, 240.0)
    };
    let luminance = rounded(f64::midpoint(low, high) * float(UNITS));
    let saturation = if luminance == 0 || luminance == UNITS {
        0
    } else if luminance <= UNITS / 2 {
        rounded(range / (low + high) * float(UNITS))
    } else {
        rounded(range / (2.0 - high - low) * float(UNITS))
    };
    [hue, saturation, luminance]
}

fn channels_of_hsl([hue, saturation, luminance]: [i64; 3]) -> [i64; 3] {
    let share = |value: i64| float(value) / float(UNITS);
    let mut channels = [share(luminance); 3];
    if saturation != 0 && luminance != UNITS {
        channels = [0.0; 3];
        if luminance > 0 {
            let hue = float(hue) / float(TURN) * 6.0;
            let pure = if hue <= 1.0 {
                [1.0, hue, 0.0]
            } else if hue <= 2.0 {
                [2.0 - hue, 1.0, 0.0]
            } else if hue <= 3.0 {
                [0.0, 1.0, hue - 2.0]
            } else if hue <= 4.0 {
                [0.0, 4.0 - hue, 1.0]
            } else if hue <= 5.0 {
                [hue - 4.0, 0.0, 1.0]
            } else {
                [1.0, 0.0, 6.0 - hue]
            };
            let light = 2.0 * share(luminance) - 1.0;
            channels = pure.map(|channel| {
                let value = (channel - 0.5) * share(saturation) + 0.5;
                if light < 0.0 {
                    value * (light + 1.0)
                } else {
                    1.0 - (1.0 - value) * (1.0 - light)
                }
            });
        }
    }
    channels.map(|channel| whole(channel * 255.0 + 0.5).unwrap_or(0))
}
