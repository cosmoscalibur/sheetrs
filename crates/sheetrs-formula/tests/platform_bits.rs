//! The transcendental functions give the same bits on every platform: each input has the bits of
//! the result of the engine, which are the same on Linux, Windows, macOS and WASM, and the bits that
//! the oracle observed, which the result may differ from as much as the tolerance of
//! `numeric_tolerances.tsv` approves.

use sheetrs_core::{CellPos, DateSystem, Value};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};
use sheetrs_testkit::tolerance;

/// The column of the formulas in the workbook of the oracle, and the moment of the calculations.
const FORMULA_COLUMN: u32 = 3;
const NOW: f64 = 46_000.5;

/// The input, the bits of the engine and the bits of the oracle.
const CASES: &[(&str, u64, u64)] = &[
    (
        "_xlfn.PDURATION(0.05,100,200)",
        0x402c_69d4_7652_416b,
        0x402c_69d4_7652_416b,
    ),
    (
        "PMT(0.05,10,1000,0,1)",
        0xc05e_d59c_b860_871e,
        0xc05e_d59c_b860_871f,
    ),
    (
        "PMT(0.1,1,0,500)",
        0xc07f_4000_0000_0000,
        0xc07f_4000_0000_0000,
    ),
    (
        "_xlfn.CSC(-2.5)",
        0xbffa_bc18_3b05_b36d,
        0xbffa_bc18_3b05_b36b,
    ),
    (
        "KURT(1,2,3,10)",
        0x4009_d2f1_a9fb_e768,
        0x4009_d2f1_a9fb_e768,
    ),
    ("POWER(0,0)", 0x3ff0_0000_0000_0000, 0x3ff0_0000_0000_0000),
    ("ACOS(0)", 0x3ff9_21fb_5444_2d18, 0x3ff9_21fb_5444_2d18),
    ("ACOS(1)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("ACOS(-1)", 0x4009_21fb_5444_2d18, 0x4009_21fb_5444_2d18),
    ("ACOS(0.5)", 0x3ff0_c152_382d_7366, 0x3ff0_c152_382d_7366),
    ("ACOS(-0.5)", 0x4000_c152_382d_7366, 0x4000_c152_382d_7366),
    ("ACOSH(1)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("ACOSH(2)", 0x3ff5_1242_7198_0434, 0x3ff5_1242_7198_0434),
    ("ACOSH(10)", 0x4007_f21e_d1ce_05d4, 0x4007_f21e_d1ce_05d4),
    ("ACOSH(3.7)", 0x3fff_b920_6e74_8ee9, 0x3fff_b920_6e74_8ee9),
    ("ACOSH(1E10)", 0x4037_b810_429a_7c2a, 0x4037_b810_429a_7c2a),
    ("ASIN(0)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("ASIN(1)", 0x3ff9_21fb_5444_2d18, 0x3ff9_21fb_5444_2d18),
    ("ASIN(-1)", 0xbff9_21fb_5444_2d18, 0xbff9_21fb_5444_2d18),
    ("ASIN(0.5)", 0x3fe0_c152_382d_7366, 0x3fe0_c152_382d_7366),
    ("ASIN(-0.5)", 0xbfe0_c152_382d_7366, 0xbfe0_c152_382d_7366),
    ("ATAN(0)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("ATAN(1)", 0x3fe9_21fb_5444_2d18, 0x3fe9_21fb_5444_2d18),
    ("ATAN(-1)", 0xbfe9_21fb_5444_2d18, 0xbfe9_21fb_5444_2d18),
    ("ATAN(0.5)", 0x3fdd_ac67_0561_bb4f, 0x3fdd_ac67_0561_bb4f),
    ("ATAN(-0.5)", 0xbfdd_ac67_0561_bb4f, 0xbfdd_ac67_0561_bb4f),
    ("ATANH(0)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("ATANH(0.5)", 0x3fe1_93ea_7aad_030a, 0x3fe1_93ea_7aad_030b),
    ("ATANH(-0.5)", 0xbfe1_93ea_7aad_030a, 0xbfe1_93ea_7aad_030b),
    ("ATANH(FALSE)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    (
        "ATANH(0.000001)",
        0x3eb0_c6f7_a0b5_f3b3,
        0x3eb0_c6f7_a0b5_f3b3,
    ),
    ("COS(0)", 0x3ff0_0000_0000_0000, 0x3ff0_0000_0000_0000),
    ("COS(1)", 0x3fe1_4a28_0fb5_068c, 0x3fe1_4a28_0fb5_068c),
    ("COS(-1)", 0x3fe1_4a28_0fb5_068c, 0x3fe1_4a28_0fb5_068c),
    ("COS(0.5)", 0x3fec_1528_065b_7d50, 0x3fec_1528_065b_7d50),
    ("COS(-0.5)", 0x3fec_1528_065b_7d50, 0x3fec_1528_065b_7d50),
    ("COSH(0)", 0x3ff0_0000_0000_0000, 0x3ff0_0000_0000_0000),
    ("COSH(1)", 0x3ff8_b075_51d9_f551, 0x3ff8_b075_51d9_f550),
    ("COSH(-1)", 0x3ff8_b075_51d9_f551, 0x3ff8_b075_51d9_f550),
    ("COSH(0.5)", 0x3ff2_0ac1_862a_e8d0, 0x3ff2_0ac1_862a_e8d0),
    ("COSH(-0.5)", 0x3ff2_0ac1_862a_e8d0, 0x3ff2_0ac1_862a_e8d0),
    ("_xlfn.COT(1)", 0x3fe4_8c05_d04e_1cfd, 0x3fe4_8c05_d04e_1cfd),
    (
        "_xlfn.COT(-1)",
        0xbfe4_8c05_d04e_1cfd,
        0xbfe4_8c05_d04e_1cfd,
    ),
    (
        "_xlfn.COT(0.5)",
        0x3ffd_49ad_7e47_c0a3,
        0x3ffd_49ad_7e47_c0a3,
    ),
    (
        "_xlfn.COT(-0.5)",
        0xbffd_49ad_7e47_c0a3,
        0xbffd_49ad_7e47_c0a3,
    ),
    ("_xlfn.COT(2)", 0xbfdd_4a42_e92f_aa4e, 0xbfdd_4a42_e92f_aa4e),
    ("_xlfn.CSC(1)", 0x3ff3_03aa_9620_b224, 0x3ff3_03aa_9620_b224),
    (
        "_xlfn.CSC(-1)",
        0xbff3_03aa_9620_b224,
        0xbff3_03aa_9620_b224,
    ),
    (
        "_xlfn.CSC(0.5)",
        0x4000_afc7_73ab_69dc,
        0x4000_afc7_73ab_69dc,
    ),
    (
        "_xlfn.CSC(-0.5)",
        0xc000_afc7_73ab_69dc,
        0xc000_afc7_73ab_69dc,
    ),
    ("_xlfn.CSC(2)", 0x3ff1_9893_a272_f912, 0x3ff1_9893_a272_f912),
    (
        "_xlfn.SECH(0)",
        0x3ff0_0000_0000_0000,
        0x3ff0_0000_0000_0000,
    ),
    (
        "_xlfn.SECH(1)",
        0x3fe4_bcdc_50ed_6be7,
        0x3fe4_bcdc_50ed_6be8,
    ),
    (
        "_xlfn.SECH(-1)",
        0x3fe4_bcdc_50ed_6be7,
        0x3fe4_bcdc_50ed_6be8,
    ),
    (
        "_xlfn.SECH(0.5)",
        0x3fec_60d1_ff04_0dd1,
        0x3fec_60d1_ff04_0dd1,
    ),
    (
        "_xlfn.SECH(-0.5)",
        0x3fec_60d1_ff04_0dd1,
        0x3fec_60d1_ff04_0dd1,
    ),
    ("SIN(0)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("SIN(1)", 0x3fea_ed54_8f09_0cee, 0x3fea_ed54_8f09_0cee),
    ("SIN(-1)", 0xbfea_ed54_8f09_0cee, 0xbfea_ed54_8f09_0cee),
    ("SIN(0.5)", 0x3fde_aee8_744b_05f0, 0x3fde_aee8_744b_05f0),
    ("SIN(-0.5)", 0xbfde_aee8_744b_05f0, 0xbfde_aee8_744b_05f0),
    ("SINH(0)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("SINH(1)", 0x3ff2_cd9f_c44e_b982, 0x3ff2_cd9f_c44e_b982),
    ("SINH(-1)", 0xbff2_cd9f_c44e_b982, 0xbff2_cd9f_c44e_b982),
    ("SINH(0.5)", 0x3fe0_acd0_0fe6_3b97, 0x3fe0_acd0_0fe6_3b97),
    ("SINH(-0.5)", 0xbfe0_acd0_0fe6_3b97, 0xbfe0_acd0_0fe6_3b97),
    ("TAN(0)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("TAN(1)", 0x3ff8_eb24_5cbe_e3a6, 0x3ff8_eb24_5cbe_e3a6),
    ("TAN(-1)", 0xbff8_eb24_5cbe_e3a6, 0xbff8_eb24_5cbe_e3a6),
    ("TAN(0.5)", 0x3fe1_7b4f_5bf3_474a, 0x3fe1_7b4f_5bf3_474a),
    ("TAN(-0.5)", 0xbfe1_7b4f_5bf3_474a, 0xbfe1_7b4f_5bf3_474a),
    ("TANH(0)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("TANH(1)", 0x3fe8_5efa_b514_f394, 0x3fe8_5efa_b514_f394),
    ("TANH(-1)", 0xbfe8_5efa_b514_f394, 0xbfe8_5efa_b514_f394),
    ("TANH(0.5)", 0x3fdd_9353_d756_8af3, 0x3fdd_9353_d756_8af3),
    ("TANH(-0.5)", 0xbfdd_9353_d756_8af3, 0xbfdd_9353_d756_8af3),
    ("EXP(0)", 0x3ff0_0000_0000_0000, 0x3ff0_0000_0000_0000),
    ("EXP(1)", 0x4005_bf0a_8b14_576a, 0x4005_bf0a_8b14_5769),
    ("EXP(-1)", 0x3fd7_8b56_362c_ef38, 0x3fd7_8b56_362c_ef38),
    ("EXP(0.5)", 0x3ffa_6129_8e1e_069c, 0x3ffa_6129_8e1e_069c),
    ("EXP(-0.5)", 0x3fe3_68b2_fc6f_960a, 0x3fe3_68b2_fc6f_960a),
    ("LOG10(1)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("LOG10(0.5)", 0xbfd3_4413_509f_79ff, 0xbfd3_4413_509f_79ff),
    ("LOG10(2)", 0x3fd3_4413_509f_79ff, 0x3fd3_4413_509f_79ff),
    ("LOG10(10)", 0x3ff0_0000_0000_0000, 0x3ff0_0000_0000_0000),
    ("LOG10(3.7)", 0x3fe2_2eb5_61cc_c100, 0x3fe2_2eb5_61cc_c100),
    ("ATAN2(0,1)", 0x3ff9_21fb_5444_2d18, 0x3ff9_21fb_5444_2d18),
    ("ATAN2(1,0)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("LOG(1)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("LOG(1,10)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("ATAN2(1,1)", 0x3fe9_21fb_5444_2d18, 0x3fe9_21fb_5444_2d18),
    ("ATAN2(-1,1)", 0x4002_d97c_7f33_21d2, 0x4002_d97c_7f33_21d2),
    ("ATAN2(1,-1)", 0xbfe9_21fb_5444_2d18, 0xbfe9_21fb_5444_2d18),
    ("LOG(0.5)", 0xbfd3_4413_509f_79fe, 0xbfd3_4413_509f_79fe),
    ("LOG(0.5,10)", 0xbfd3_4413_509f_79fe, 0xbfd3_4413_509f_79fe),
    ("LOG(8,0.5)", 0xc008_0000_0000_0000, 0xc008_0000_0000_0000),
    ("IMABS(TRUE)", 0x3ff0_0000_0000_0000, 0x3ff0_0000_0000_0000),
    ("IMABS(5)", 0x4014_0000_0000_0000, 0x4014_0000_0000_0000),
    ("IMABS(0)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("IMABS(-3)", 0x4008_0000_0000_0000, 0x4008_0000_0000_0000),
    ("IMABS(A1)", 0x3ff0_0000_0000_0000, 0x3ff0_0000_0000_0000),
    (
        "KURT(0.5,1.5,2.5,8)",
        0x4006_fe90_13d6_4730,
        0x4006_fe90_13d6_4730,
    ),
    (
        "SKEW(1,2,3,10)",
        0x3ffc_37d6_d52b_dddb,
        0x3ffc_37d6_d52b_dddb,
    ),
    (
        "SKEW(TRUE,1,3)",
        0x3ffb_b67a_e858_4ca2,
        0x3ffb_b67a_e858_4ca2,
    ),
    ("SKEW(-1,0,1)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("SKEW(0,1,2)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    (
        "SKEW(0.5,1.5,2.5,8)",
        0x3ffa_6ddd_f878_a9e5,
        0x3ffa_6ddd_f878_a9e5,
    ),
    ("FISHER(0.5)", 0x3fe1_93ea_7aad_030a, 0x3fe1_93ea_7aad_030b),
    ("FISHER(0)", 0x0000_0000_0000_0000, 0x0000_0000_0000_0000),
    ("FISHER(-0.5)", 0xbfe1_93ea_7aad_030a, 0xbfe1_93ea_7aad_030b),
    (
        "FISHER(0.999)",
        0x400e_66cf_de9c_7c2d,
        0x400e_66cf_de9c_7c2d,
    ),
    ("FISHER(0.1)", 0x3fb9_af93_cd23_4412, 0x3fb9_af93_cd23_4412),
    (
        "PMT(0.05,10,1000)",
        0xc060_3025_7a65_e08a,
        0xc060_3025_7a65_e08a,
    ),
    (
        "PMT(0.05,10,1000,500)",
        0xc065_2838_3798_d0cf,
        0xc065_2838_3798_d0cf,
    ),
    (
        "FV(0.05,10,1000)",
        0xc0c8_90f2_3e9a_d867,
        0xc0c8_90f2_3e9a_d864,
    ),
    (
        "FV(0.05,10,1000,1000,1)",
        0xc0cc_f9d7_44dd_87a4,
        0xc0cc_f9d7_44dd_87a2,
    ),
    (
        "PV(0.05,10,1000)",
        0xc0be_29bc_2451_adab,
        0xc0be_29bc_2451_adab,
    ),
    (
        "PV(0.05,10,1000,1000,1)",
        0xc0c1_08de_1228_d6d6,
        0xc0c1_08de_1228_d6d4,
    ),
    (
        "PMT(0.05,10,-1000)",
        0x4060_3025_7a65_e08a,
        0x4060_3025_7a65_e08a,
    ),
    (
        "PMT(0.05,10,-1000,0,1)",
        0x405e_d59c_b860_871e,
        0x405e_d59c_b860_871f,
    ),
    (
        "FV(0.05,10,-1000)",
        0x40c8_90f2_3e9a_d867,
        0x40c8_90f2_3e9a_d864,
    ),
    (
        "FV(0.05,10,-1000,-1000,1)",
        0x40cc_f9d7_44dd_87a4,
        0x40cc_f9d7_44dd_87a2,
    ),
    (
        "PV(0.05,10,-1000)",
        0x40be_29bc_2451_adab,
        0x40be_29bc_2451_adab,
    ),
    (
        "PV(0.05,10,-1000,-1000,1)",
        0x40c1_08de_1228_d6d6,
        0x40c1_08de_1228_d6d4,
    ),
    (
        "FV(0.05,10,0)",
        0x8000_0000_0000_0000,
        0x8000_0000_0000_0000,
    ),
    (
        "PV(0.05,10,0)",
        0x8000_0000_0000_0000,
        0x8000_0000_0000_0000,
    ),
    (
        "NPER(0.05,-100,1000)",
        0x402c_69d4_7652_416b,
        0x402c_69d4_7652_416b,
    ),
    (
        "NPER(0.05,-100,1000,0,1)",
        0x402a_81a7_1649_e028,
        0x402a_81a7_1649_e028,
    ),
    (
        "NPER(0.05,-100,1000,100)",
        0x402e_69d4_7652_416c,
        0x402e_69d4_7652_416c,
    ),
    (
        "NPER(0.05,-100,-1000)",
        0xc020_9eea_f165_b5ab,
        0xc020_9eea_f165_b5ab,
    ),
    (
        "NPER(0.05,-100,-1000,0,1)",
        0xc01f_ee05_df64_3366,
        0xc01f_ee05_df64_3366,
    ),
    (
        "_xlfn.PDURATION(0.1,1,2)",
        0x401d_1714_f603_9ee6,
        0x401d_1714_f603_9ee6,
    ),
    (
        "_xlfn.PDURATION(0.05,2,1)",
        0xc02c_69d4_7652_416b,
        0xc02c_69d4_7652_416b,
    ),
    ("0^0", 0x3ff0_0000_0000_0000, 0x3ff0_0000_0000_0000),
    ("2^-1", 0x3fe0_0000_0000_0000, 0x3fe0_0000_0000_0000),
    ("2^3^2", 0x4050_0000_0000_0000, 0x4050_0000_0000_0000),
    ("-2^2", 0x4010_0000_0000_0000, 0x4010_0000_0000_0000),
    ("2^0.5", 0x3ff6_a09e_667f_3bcd, 0x3ff6_a09e_667f_3bcd),
];

#[test]
fn transcendental_bits_platform_independent() -> Result<(), Box<dyn std::error::Error>> {
    let workbook = sheetrs_testkit::formulas::fixture(&[], DateSystem::Date1900, true)?;
    let mut differences = Vec::new();
    for &(input, engine, oracle) in CASES {
        let expression = parse(
            input,
            Dialect::Ooxml,
            Context {
                names: &[],
                sheets: None,
            },
        )
        .map_err(|error| format!("{input}: {error:?}"))?;
        let site = Site {
            workbook: &workbook,
            sheet: 0,
            cell: CellPos {
                row: 0,
                col: FORMULA_COLUMN,
            },
            now: NOW,
            resolver: None,
        };
        let Value::Number(value) = evaluate(&expression, &site) else {
            differences.push(format!("{input}: not a number"));
            continue;
        };
        if value.to_bits() != engine {
            differences.push(format!(
                "{input}: bits {:#018x}, expected {engine:#018x}",
                value.to_bits()
            ));
        }
        let ulps = tolerance::ulps(f64::from_bits(engine), f64::from_bits(oracle));
        if ulps.is_none_or(|ulps| ulps > tolerance::allowed(input)) {
            differences.push(format!(
                "{input}: {ulps:?} units of the last place from the oracle"
            ));
        }
        for row in tolerance::rows_of_case(input) {
            if ulps.unwrap_or(0) != row.ulps {
                differences.push(format!(
                    "{input}: the row of {} in numeric_tolerances.tsv says {} units of the last place and the case has {}",
                    row.function,
                    row.ulps,
                    ulps.unwrap_or(0)
                ));
            }
        }
    }
    assert!(
        differences.is_empty(),
        "
{}",
        differences.join(
            "
"
        )
    );
    Ok(())
}
