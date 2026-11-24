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

/// One cell over the cap is refused before any memory is taken, in each shape of the four functions.
#[test]
fn arrays_stop_at_cap() {
    let side = square() + 1;
    let over = CAP + 1;
    for text in [
        format!("SUM(_xlfn.SEQUENCE({over}))"),
        format!("SUM(_xlfn.SEQUENCE(1,{over}))"),
        format!("SUM(_xlfn.SEQUENCE({side},{side}))"),
        format!("SUM(_xlfn.MUNIT({side}))"),
        format!("SUM(_xlfn.RANDARRAY({side},{side}))"),
        format!("SUM(_xlfn.RANDARRAY(1,{over}))"),
        format!("SUM(_xlfn.EXPAND({{1}},{side},{side}))"),
        format!("SUM(_xlfn.EXPAND({{1}},1,{over}))"),
    ] {
        assert_eq!(value_of(&text), refused(), "{text}");
    }
}

/// `RANDARRAY` and `EXPAND` calculate between 10 million cells and the cap.
#[test]
fn random_and_expand_above_ten_million() {
    let side = 3200;
    assert!(side * side > 10_000_000 && side * side <= CAP);
    let random = number_of(&format!("SUM(_xlfn.RANDARRAY({side},{side}))"));
    assert!(random > 0.0 && random < f64::from(side * side));
    assert_eq!(
        number_of(&format!("SUM(_xlfn.EXPAND({{1}},{side},{side},2))")),
        f64::from(side * side - 1) * 2.0 + 1.0
    );
}

/// The cap itself is calculated, in each of the four functions (the peak is about 1.2 GiB).
#[test]
#[ignore = "takes about 1.2 GiB"]
fn arrays_fill_cap() {
    let side = square();
    assert_eq!(
        number_of(&format!("SUM(_xlfn.SEQUENCE(1,{CAP}))")),
        f64::from(CAP) * (f64::from(CAP) + 1.0) / 2.0
    );
    assert_eq!(
        number_of(&format!("SUM(_xlfn.MUNIT({side}))")),
        f64::from(side)
    );
    assert!(number_of(&format!("SUM(_xlfn.RANDARRAY({side},{side}))")) > 0.0);
    assert_eq!(
        number_of(&format!("SUM(_xlfn.EXPAND({{1}},{side},{side},0))")),
        1.0
    );
}

/// The peak resident memory of this process in KiB, from the kernel, on Linux.
fn peak_kib() -> Option<u64> {
    std::fs::read_to_string("/proc/self/status")
        .ok()?
        .lines()
        .find_map(|line| line.strip_prefix("VmHWM:"))
        .and_then(|rest| rest.split_whitespace().next()?.parse().ok())
}

/// Does nothing unless `SHEETRS_ARRAY_FORMULA` is set. Calculates that formula and prints its value and the peak memory of the
/// process: one run per formula, as the peak of one cannot be told from the peak of the one before.
/// The measurements of the documentation are made with it (`docs/specs/formulas/values.md`).
#[test]
#[ignore = "measures the peak memory of the formula in SHEETRS_ARRAY_FORMULA"]
fn peak_memory_of_formula() {
    let Ok(text) = std::env::var("SHEETRS_ARRAY_FORMULA") else {
        return;
    };
    let value = value_of(&text);
    let shown = match &value {
        Value::Number(_) => "a number".to_owned(),
        other => format!("{other:?}"),
    };
    println!(
        "{text} -> {shown}; peak {} MiB",
        peak_kib().unwrap_or(0) / 1024
    );
}
