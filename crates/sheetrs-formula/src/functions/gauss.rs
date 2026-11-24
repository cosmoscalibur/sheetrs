//! `GAUSS`: the probability of a standard normal variable being between 0 and `x`, calculated as the oracle does: by
//! a Taylor series of its own for each stretch of the argument, which gives a result that is less exact than the
//! distribution function itself where the series is cut short (between 0.5 and 1 it differs from the exact
//! value by up to millions of units of the last place).

/// The coefficients of the series in `x` squared of `GAUSS` divided by `x` (the powers 1 to 23 of `x` in all): the
/// Taylor coefficients of the mathematics, but for the one of `x^19`, which the oracle takes with the opposite sign.
const GAUSS_SMALL: [f64; 12] = [
    0.398_942_280_401_432_7,
    -0.066_490_380_066_905_44,
    0.009_973_557_010_035_817,
    -0.001_187_328_215_480_454_3,
    0.000_115_434_687_616_155_29,
    -9.444_656_259_503_615e-06,
    6.659_693_516_316_651e-07,
    -4.122_667_414_862_689e-08,
    2.273_529_824_372_806_5e-09,
    1.130_117_164_161_921_3e-10,
    5.112_434_790_256_310_6e-12,
    -2.121_761_474_217_046e-13,
];

/// The Taylor coefficients of `GAUSS` around 2, to the power 23 of the distance.
const GAUSS_AT_2: [f64; 24] = [
    0.477_249_868_051_820_8,
    0.053_990_966_513_188_05,
    -0.053_990_966_513_188_05,
    0.026_995_483_256_594_024,
    -0.004_499_247_209_432_337,
    -0.002_249_623_604_716_168_7,
    0.001_349_774_162_829_701_3,
    -0.000_117_837_426_913_704_09,
    -0.000_115_159_303_574_756_26,
    3.704_737_285_544_484e-05,
    2.826_907_968_889_365_6e-06,
    -3.545_131_955_243_554e-06,
    3.766_956_312_610_949e-07,
    1.920_240_792_141_847e-07,
    -5.226_908_590_495_572e-08,
    -4.917_993_449_741_147e-09,
    3.663_779_192_340_060_3e-09,
    -1.598_199_720_910_467_7e-10,
    -1.738_123_791_710_633_3e-10,
    2.624_030_753_130_431_2e-11,
    5.609_187_207_604_147e-12,
    -1.721_269_836_664_161_4e-12,
    -8.634_288_097_876_226e-14,
    7.894_417_654_745_639e-14,
];

/// The Taylor coefficients of `GAUSS` around 4, to the power 20 of the distance.
const GAUSS_AT_4: [f64; 21] = [
    0.499_968_328_758_166_9,
    0.000_133_830_225_764_885_34,
    -0.000_267_660_451_529_770_7,
    0.000_334_575_564_412_213_4,
    -0.000_289_965_489_157_251_6,
    0.000_181_786_056_663_969_28,
    -8.252_863_922_167_93e-05,
    2.551_802_519_048_706_8e-05,
    -3.916_658_392_920_752e-06,
    -7.401_820_522_214_641e-07,
    6.442_202_335_926_525e-07,
    -1.737_015_533_973_902_1e-07,
    9.095_954_648_171_546e-09,
    9.449_431_181_147_807e-09,
    -3.299_570_753_833_761e-09,
    2.949_207_469_512_816e-10,
    1.187_447_739_024_823_6e-10,
    -4.420_395_858_098_564e-11,
    3.614_224_840_089_235e-12,
    1.436_383_354_942_488e-12,
    -4.584_767_949_927_245e-13,
];

/// The value of a Taylor series of `coefficients` in `distance`, by Horner's rule.
fn horner(coefficients: &[f64], distance: f64) -> f64 {
    let mut value = 0.0;
    for coefficient in coefficients.iter().rev() {
        value = value * distance + coefficient;
    }
    value
}

/// `GAUSS(x)`: a series in `x` squared up to 1, the series around 2 up to 3, the series around 4 up to 5
/// and the first terms of the asymptotic expansion of the tail from 5.
pub(super) fn gauss(x: f64) -> f64 {
    let magnitude = x.abs();
    let value = if magnitude < 1.0 {
        horner(&GAUSS_SMALL, magnitude * magnitude) * magnitude
    } else if magnitude < 3.0 {
        horner(&GAUSS_AT_2, magnitude - 2.0)
    } else if magnitude < 5.0 {
        horner(&GAUSS_AT_4, magnitude - 4.0)
    } else {
        let density = crate::fmath::exp(-magnitude * magnitude / 2.0) * 0.398_942_280_401_432_7;
        let squared = 1.0 / (magnitude * magnitude);
        // 1 - 1/x^2 + 3/x^4 - 15/x^6 + 105/x^8
        let series = (((105.0 * squared - 15.0) * squared + 3.0) * squared - 1.0) * squared + 1.0;
        0.5 - density / magnitude * series
    };
    if x < 0.0 { -value } else { value }
}
