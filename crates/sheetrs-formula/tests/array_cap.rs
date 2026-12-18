//! The arrays that `SEQUENCE`, `MUNIT`, `RANDARRAY` and `EXPAND` build stop at the cap of cells with
//! `Err:502`: 40 million cells, 16 million on WebAssembly (`MAX_FORMULA_ARRAY_CELLS`).

use sheetrs_core::{CellPos, ErrorKind, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

/// The cap of the platform, which the tests state apart from the engine to fix it.
const CAP: u32 = if cfg!(target_family = "wasm") {
    16_000_000
} else {
    40_000_000
};

fn value_of(text: &str) -> Value {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    let expression = parse(text, Dialect::Ooxml, Context::default()).expect("a formula");
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 0, col: 0 },
        now: 46_000.5,
        resolver: None,
    };
    evaluate(&expression, &site)
}

/// The side of the largest square array that the cap allows.
fn square() -> u32 {
    let sides = (1..=CAP).take_while(|side| side * side <= CAP).count();
    u32::try_from(sides).unwrap_or(0)
}

fn refused() -> Value {
    Value::Error(ErrorKind::Other("Err:502".into()))
}

fn number_of(text: &str) -> f64 {
    match value_of(text) {
        Value::Number(number) => number,
        other => panic!("{text}: {other:?}"),
    }
}

/// A formula that sums the array of `text` is refused, with `Err:502`, one cell over the cap.
fn assert_refused(texts: &[String]) {
    for text in texts {
        assert_eq!(value_of(text), refused(), "{text}");
    }
}

/// One cell over the cap is refused before any memory is taken, in each shape of `SEQUENCE`.
#[test]
fn a_sequence_one_cell_over_the_cap_is_refused_with_err_502() {
    let side = square() + 1;
    let over = CAP + 1;
    assert_refused(&[
        format!("SUM(_xlfn.SEQUENCE({over}))"),
        format!("SUM(_xlfn.SEQUENCE(1,{over}))"),
        format!("SUM(_xlfn.SEQUENCE({side},{side}))"),
    ]);
}

#[test]
fn a_unit_matrix_one_cell_over_the_cap_is_refused_with_err_502() {
    let side = square() + 1;
    assert_refused(&[format!("SUM(_xlfn.MUNIT({side}))")]);
}

#[test]
fn a_random_array_one_cell_over_the_cap_is_refused_with_err_502() {
    let side = square() + 1;
    let over = CAP + 1;
    assert_refused(&[
        format!("SUM(_xlfn.RANDARRAY({side},{side}))"),
        format!("SUM(_xlfn.RANDARRAY(1,{over}))"),
    ]);
}

#[test]
fn an_expanded_array_one_cell_over_the_cap_is_refused_with_err_502() {
    let side = square() + 1;
    let over = CAP + 1;
    assert_refused(&[
        format!("SUM(_xlfn.EXPAND({{1}},{side},{side}))"),
        format!("SUM(_xlfn.EXPAND({{1}},1,{over}))"),
    ]);
}

/// The cap itself is calculated, in each of the four functions (the peak is about 1.2 GiB).
#[test]
fn a_sequence_of_the_size_of_the_cap_is_calculated() {
    assert_eq!(
        number_of(&format!("SUM(_xlfn.SEQUENCE(1,{CAP}))")),
        f64::from(CAP) * (f64::from(CAP) + 1.0) / 2.0
    );
}

#[test]
fn a_unit_matrix_of_the_size_of_the_cap_is_calculated() {
    let side = square();
    assert_eq!(
        number_of(&format!("SUM(_xlfn.MUNIT({side}))")),
        f64::from(side)
    );
}

/// The mean of the numbers in [0, 1) of `RANDARRAY` is a half: over millions of cells the sum is
/// within 1 % of the half of the cells.
#[test]
fn a_random_array_of_the_size_of_the_cap_is_calculated() {
    let side = square();
    let cells = f64::from(side) * f64::from(side);
    let sum = number_of(&format!("SUM(_xlfn.RANDARRAY({side},{side}))"));
    assert!((sum - cells / 2.0).abs() < cells / 100.0, "{sum}");
}

#[test]
fn an_expanded_array_of_the_size_of_the_cap_is_calculated() {
    let side = square();
    assert_eq!(
        number_of(&format!("SUM(_xlfn.EXPAND({{1}},{side},{side},0))")),
        1.0
    );
}
