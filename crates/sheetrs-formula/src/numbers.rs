//! Whole numbers from the numbers of a formula, without casts that lose what they cut.

/// The whole number a finite number has once its decimals are cut off; `None` when it is not
/// finite or does not fit.
#[must_use]
pub fn whole(value: f64) -> Option<i64> {
    if !value.is_finite() {
        return None;
    }
    let bits = value.to_bits();
    let negative = bits >> 63 == 1;
    let exponent = i64::try_from((bits >> 52) & 0x7ff).ok()?;
    let fraction = bits & ((1_u64 << 52) - 1);
    if exponent == 0 {
        // A subnormal number is under 1.
        return Some(0);
    }
    let mantissa = fraction | (1_u64 << 52);
    let shift = exponent - 1075;
    let magnitude = if shift >= 0 {
        let shift = u32::try_from(shift).ok()?;
        let shifted = u128::from(mantissa).checked_shl(shift)?;
        if shifted >> 64 != 0 {
            return None;
        }
        u64::try_from(shifted).ok()?
    } else if shift <= -64 {
        0
    } else {
        mantissa >> u32::try_from(-shift).ok()?
    };
    let magnitude = i64::try_from(magnitude).ok()?;
    Some(if negative { -magnitude } else { magnitude })
}

/// The number that a whole number is, to the precision a number has.
#[must_use]
pub fn float(value: i64) -> f64 {
    let high = value.div_euclid(1 << 32);
    let low = value.rem_euclid(1 << 32);
    f64::from(i32::try_from(high).unwrap_or(0)) * 4_294_967_296.0
        + f64::from(u32::try_from(low).unwrap_or(0))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn decimals_are_truncated_toward_zero() {
        assert_eq!(whole(2.9), Some(2));
        assert_eq!(whole(-2.9), Some(-2));
        assert_eq!(whole(-0.5), Some(0));
        assert_eq!(whole(0.0), Some(0));
        assert_eq!(whole(1e-320), Some(0));
    }

    #[test]
    fn a_number_beyond_the_precision_of_a_double_keeps_its_value() {
        assert_eq!(whole(4_294_967_296.0), Some(4_294_967_296));
    }

    #[test]
    fn a_negative_number_beyond_the_precision_of_a_double_keeps_its_value() {
        assert_eq!(
            whole(-9_007_199_254_740_993.0),
            Some(-9_007_199_254_740_992)
        );
    }

    #[test]
    fn a_number_out_of_the_range_of_integers_has_no_whole_part() {
        assert_eq!(whole(1e19), None);
    }

    #[test]
    fn nan_has_no_whole_part() {
        assert_eq!(whole(f64::NAN), None);
    }
}
