//! `CONVERT`: a number from one unit to another of the same kind.

use crate::fmath;
use std::collections::HashMap;
use std::sync::OnceLock;

use sheetrs_core::ErrorKind;

use super::{Args, Operand, Run, error, text};

const LISTING: &str = include_str!("../../data/units.tsv");

/// The number of arguments and the calculation of the function called `name`, when it is
/// `CONVERT`.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    match name {
        "CONVERT" => Some((3, 3, convert as Run)),
        "CONVERT_OOO" => Some((3, 3, convert_ooo as Run)),
        _ => None,
    }
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    matches!(name, "CONVERT" | "CONVERT_OOO")
}

/// `CONVERT_OOO` answers `#N/A` to every call the oracle was given, units that `CONVERT` takes
/// included.
fn convert_ooo(args: &mut Args<'_, '_>) -> Operand {
    match (args.number(0), text(args, 1), text(args, 2)) {
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => error(kind),
        _ => error(ErrorKind::Na),
    }
}

/// A unit of the table: its kind, how many of it make one of the base unit, and whether it takes
/// prefixes.
struct Unit {
    kind: &'static str,
    per_base: f64,
    prefixes: bool,
}

fn units() -> &'static HashMap<&'static str, Unit> {
    static CELL: OnceLock<HashMap<&'static str, Unit>> = OnceLock::new();
    CELL.get_or_init(|| {
        LISTING
            .lines()
            .filter(|line| !line.starts_with('#'))
            .filter_map(|line| {
                let mut fields = line.split('\t');
                let (name, kind, per_base, prefixes) = (
                    fields.next()?,
                    fields.next()?,
                    fields.next()?,
                    fields.next()?,
                );
                Some((
                    name,
                    Unit {
                        kind,
                        per_base: per_base.parse().ok()?,
                        prefixes: prefixes == "p",
                    },
                ))
            })
            .collect()
    })
}

/// The power of ten that a prefix multiplies by.
fn prefix(text: &str) -> Option<i32> {
    Some(match text {
        "Y" => 24,
        "Z" => 21,
        "E" => 18,
        "P" => 15,
        "T" => 12,
        "G" => 9,
        "M" => 6,
        "k" => 3,
        "h" => 2,
        "da" | "e" => 1,
        "d" => -1,
        "c" => -2,
        "m" => -3,
        "u" => -6,
        "n" => -9,
        "p" => -12,
        "f" => -15,
        "a" => -18,
        "z" => -21,
        "y" => -24,
        _ => return None,
    })
}

/// What a binary prefix multiplies by.
fn binary_prefix(text: &str) -> Option<f64> {
    let power = match text {
        "ki" => 1,
        "Mi" => 2,
        "Gi" => 3,
        "Ti" => 4,
        "Pi" => 5,
        "Ei" => 6,
        "Zi" => 7,
        "Yi" => 8,
        _ => return None,
    };
    Some(fmath::powi(1024_f64, power))
}

/// The kind of a unit and how many of it make one of the base unit, with its prefix applied.
fn find_unit(name: &str) -> Option<(&'static str, f64)> {
    let table = units();
    if let Some(unit) = table.get(name) {
        return Some((unit.kind, unit.per_base));
    }
    for split in 1..name.len().min(3) {
        if !name.is_char_boundary(split) {
            continue;
        }
        let (head, rest) = name.split_at(split);
        let Some((base, unit)) = table.get_key_value(rest) else {
            continue;
        };
        if !unit.prefixes {
            continue;
        }
        // The prefix of a unit of area or of volume is the one of its length, to the power.
        let power = if base.ends_with('2') {
            2
        } else if base.ends_with('3') {
            3
        } else {
            1
        };
        let multiplier = match prefix(head) {
            Some(exponent) => fmath::powi(10_f64, exponent * power),
            None if unit.kind == "information" => binary_prefix(head)?,
            None => return None,
        };
        return Some((unit.kind, unit.per_base / multiplier));
    }
    None
}

/// A temperature in kelvin, from a unit of temperature.
fn to_kelvin(value: f64, unit: &str) -> Option<f64> {
    Some(match unit {
        "C" | "cel" => value + 273.15,
        "F" | "fah" => (value - 32.0) * 5.0 / 9.0 + 273.15,
        "K" | "kel" => value,
        "Rank" => value * 5.0 / 9.0,
        "Reau" => value * 5.0 / 4.0 + 273.15,
        _ => return None,
    })
}

fn from_kelvin(value: f64, unit: &str) -> Option<f64> {
    Some(match unit {
        "C" | "cel" => value - 273.15,
        "F" | "fah" => (value - 273.15) * 9.0 / 5.0 + 32.0,
        "K" | "kel" => value,
        "Rank" => value * 1.8,
        "Reau" => (value - 273.15) * 4.0 / 5.0,
        _ => return None,
    })
}

fn convert(args: &mut Args<'_, '_>) -> Operand {
    let (amount, from, to) = match (args.number(0), text(args, 1), text(args, 2)) {
        (Ok(amount), Ok(from), Ok(to)) => (amount, from, to),
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
    };
    let invalid = || error(ErrorKind::Other(super::INVALID_ARGUMENT.into()));
    if let (Some(kelvin), true) = (to_kelvin(amount, &from), to_kelvin(0.0, &to).is_some()) {
        return from_kelvin(kelvin, &to).map_or_else(invalid, super::finite);
    }
    let (Some((first_kind, from_factor)), Some((second_kind, to_factor))) =
        (find_unit(&from), find_unit(&to))
    else {
        return invalid();
    };
    if first_kind != second_kind {
        return invalid();
    }
    super::finite(amount * to_factor / from_factor)
}
