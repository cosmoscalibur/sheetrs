//! The width of the digit of the default font of a document, which `LibreOffice` multiplies by the
//! width in characters of an XLSX column to get its size.

use crate::digit_data::{FALLBACK, FAMILIES};

/// The width of the digit of the default font that the model uses when a document names none:
/// Arial 10 and Calibri 11.
pub(crate) const DEFAULT_TWIPS: f64 = 111.0;

/// A face the office draws a set of fonts with: the lowercase names it answers to and the twips
/// of its digit measured by half-point of size.
pub(crate) struct Family {
    pub(crate) names: &'static [&'static str],
    pub(crate) measured: &'static [(u16, u16)],
}

/// The width in whole twips of the digit of `font` at `points`, as the office on Linux draws it,
/// for the sizes that were measured (1, 1.5, 2 points and so on, every half point from 1 up to the one at which a column of 100
/// characters stops fitting the 65535 twips of the office, which depends on the face). A font with
/// no face of its own is drawn with the face the office takes for it. `None` for a size that was
/// not measured, which is not extrapolated.
#[must_use]
pub fn digit_twips(font: &str, points: f64) -> Option<f64> {
    if !(points.is_finite() && points > 0.0) {
        return None;
    }
    let font = font.trim().to_lowercase();
    let family = FAMILIES
        .iter()
        .find(|family| family.names.contains(&font.as_str()))
        .unwrap_or(&FAMILIES[FALLBACK]);
    // The measured sizes are whole numbers of half points, so the margin only absorbs the error of
    // the product and no size between two halves finds one.
    let doubled = points * 2.0;
    family
        .measured
        .iter()
        .find(|(size, _)| (f64::from(*size) - doubled).abs() < 1e-9)
        .map(|(_, twips)| f64::from(*twips))
}

#[cfg(test)]
mod tests {
    use super::digit_twips;

    /// The twips that the office gives the digit of each font and size, from the observations of
    /// the oracle (`observe_digit.py`): the width read for a column of 100 characters, for the
    /// sizes that did not wrap.
    #[test]
    fn digit_matches_observations() {
        let text = include_str!("../../sheetrs-testkit/data/digit_observations.tsv");
        let mut found = 0;
        for line in text.lines().skip(1) {
            let mut fields = line.split('\t');
            let (Some(name), Some(size), Some(hundredths)) =
                (fields.next(), fields.next(), fields.next())
            else {
                continue;
            };
            let (Ok(size), Ok(hundredths)) = (size.parse::<f64>(), hundredths.parse::<f64>())
            else {
                continue;
            };
            let twips = (hundredths * 1440.0 / 2540.0 / 100.0).round();
            // A size that the model measured is the one observed; one it left out wrapped.
            if let Some(digit) = digit_twips(name, size) {
                assert_eq!(digit, twips, "{name} {size}");
                found += 1;
            }
        }
        assert!(found > 1000);
    }

    #[test]
    fn unmeasured_size_is_absent() {
        // The writer of XLSX that builds its own styles relies on this one.
        assert_eq!(digit_twips("Calibri", 11.0), Some(111.0));
        assert_eq!(digit_twips("arial", 10.0), Some(111.0));
        assert_eq!(digit_twips("Arial", 12.0), Some(133.0));
        assert_eq!(digit_twips("Arial", 40.0), Some(445.0));
        // Not a half point, past what fits the office, not a size.
        assert_eq!(digit_twips("Arial", 10.25), None);
        assert_eq!(digit_twips("Arial", 1000.0), None);
        assert_eq!(digit_twips("Arial", 1e308), None);
        assert_eq!(digit_twips("Foo", 0.0), None);
        assert_eq!(digit_twips("Foo", f64::NAN), None);
    }
}
