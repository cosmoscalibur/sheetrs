//! The setting of the application that says how a text read as a number in arithmetic and in a
//! condition is converted (`Syntax/StringConversion` and `EmptyStringAsZero` of the configuration
//! of `LibreOffice`).
//!
//! It is the configuration of the application, in no document, and the office holds it once for
//! every document it has open, so it is one value of the process here too.

use std::sync::atomic::{AtomicU8, Ordering};

use sheetrs_core::ErrorKind;

/// What a text becomes when a formula reads it as a number (`A1+1`, `-A1`, `IF(A1,..)`); a function
/// that reads the text itself (`VALUE`, `DATEVALUE`) does not follow it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum StringConversion {
    /// Generate `#VALUE!`, whatever the text says.
    Error,
    /// Treat as zero, whatever the text says.
    Zero,
    /// Convert only what has one reading: a whole number with an optional sign and exponent, and a
    /// date or a time written in ISO 8601; anything else is `#VALUE!`.
    Unambiguous,
    /// Convert also what depends on the locale (`1,5`, `50%`, `$5`, dates in the order of the
    /// locale, `TRUE`). It is the setting of a new installation.
    #[default]
    Locale,
}

/// The conversion of texts to numbers.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct TextConversion {
    /// How a text is converted.
    pub mode: StringConversion,
    /// Whether an empty text, or one of blanks, is zero where it would be `#VALUE!`. It changes
    /// nothing in [`StringConversion::Error`] and in [`StringConversion::Zero`].
    pub empty_as_zero: bool,
}

static STATE: AtomicU8 = AtomicU8::new(encode(TextConversion {
    mode: StringConversion::Locale,
    empty_as_zero: false,
}));

const fn encode(conversion: TextConversion) -> u8 {
    (match conversion.mode {
        StringConversion::Error => 0,
        StringConversion::Zero => 1,
        StringConversion::Unambiguous => 2,
        StringConversion::Locale => 3,
    }) | (conversion.empty_as_zero as u8) << 2
}

/// Makes `conversion` the setting of every calculation of the process from now on.
pub fn set_text_conversion(conversion: TextConversion) {
    STATE.store(encode(conversion), Ordering::Relaxed);
}

/// The setting that the calculations follow.
#[must_use]
pub fn text_conversion() -> TextConversion {
    let state = STATE.load(Ordering::Relaxed);
    TextConversion {
        mode: match state & 3 {
            0 => StringConversion::Error,
            1 => StringConversion::Zero,
            2 => StringConversion::Unambiguous,
            _ => StringConversion::Locale,
        },
        empty_as_zero: state & 4 != 0,
    }
}

/// A whole number with an optional sign and exponent, between the blanks that the conversion
/// skips (a space or a tab before, spaces after), or `NaN` or `INF`. A number too big for a double
/// is infinity, which an arithmetic operator turns into `#NUM!` and a condition takes as true.
fn whole_number(text: &str) -> Option<f64> {
    let text = text.trim_start_matches([' ', '\t']).trim_end_matches(' ');
    match text {
        "NaN" => return Some(f64::NAN),
        "INF" => return Some(f64::INFINITY),
        _ => {}
    }
    let (mantissa, exponent) = match text.find(['e', 'E']) {
        Some(at) => (&text[..at], Some(&text[at + 1..])),
        None => (text, None),
    };
    let digits = |part: &str| !part.is_empty() && part.bytes().all(|byte| byte.is_ascii_digit());
    let signed = |part: &str| digits(part.strip_prefix(['+', '-']).unwrap_or(part));
    if !signed(mantissa) || exponent.is_some_and(|part| !signed(part)) {
        return None;
    }
    text.parse().ok()
}

/// The number that `text` is when a formula reads it as one, by the setting of the application, or
/// `#VALUE!` when the setting makes it one. `locale` is the reading that depends on the locale.
pub(crate) fn operand(
    text: &str,
    locale: impl FnOnce(&str) -> Option<f64>,
) -> Result<f64, ErrorKind> {
    let conversion = text_conversion();
    let blank = text.trim_matches([' ', '\t']).is_empty();
    match conversion.mode {
        StringConversion::Error => Err(ErrorKind::Value),
        StringConversion::Zero => Ok(0.0),
        _ if blank => {
            if conversion.empty_as_zero {
                Ok(0.0)
            } else {
                Err(ErrorKind::Value)
            }
        }
        StringConversion::Unambiguous => whole_number(text)
            .or_else(|| crate::datetext::unambiguous(text.trim_matches(' ')))
            .ok_or(ErrorKind::Value),
        StringConversion::Locale => locale(text).ok_or(ErrorKind::Value),
    }
}
