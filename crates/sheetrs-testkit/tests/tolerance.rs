//! The table of approved numeric exceptions is well formed.

use std::fs;

use sheetrs_testkit::tolerance::{self, rows};

#[test]
fn tolerance_cases_exist_in_tables() -> Result<(), Box<dyn std::error::Error>> {
    let mut inputs = Vec::new();
    for entry in fs::read_dir(concat!(env!("CARGO_MANIFEST_DIR"), "/data"))? {
        let path = entry?.path();
        let is_inputs = path
            .file_name()
            .and_then(|name| name.to_str())
            .is_some_and(|name| name.ends_with("_inputs.txt"));
        if is_inputs {
            inputs.extend(fs::read_to_string(path)?.lines().map(str::to_owned));
        }
    }
    for row in rows() {
        assert!(
            inputs.contains(&row.case),
            "{}: the case {:?} is in no table of inputs",
            row.function,
            row.case
        );
        assert!(
            row.ulps > 0,
            "{}: a row of 0 units is no exception",
            row.function
        );
        assert!(
            tolerance::allowed(&row.case) == row.ulps || !row.open,
            "{}: the cap of the case is not the one of its row",
            row.function
        );
        assert!(
            row.open || tolerance::allowed(&row.case) >= row.ulps,
            "{}: the case does not call the function",
            row.function
        );
    }
    Ok(())
}

#[test]
fn tolerance_applies_to_root_call_only() {
    // The function that is the formula, through parentheses, a sign and the `INDEX` that picks an item.
    assert_eq!(tolerance::allowed("EXP(1)"), 1);
    assert_eq!(tolerance::allowed("-EXP(1)"), 1);
    assert_eq!(tolerance::allowed("(EXP(1))"), 1);
    assert_eq!(tolerance::allowed("_xlfn.ACOTH(2)"), 1);
    assert_eq!(tolerance::allowed("EXP(A1+B1*2)"), 1);
    assert_eq!(tolerance::allowed("INDEX(GROWTH({2,4,6},{1,2,3}),1,3)"), 1);
    assert_eq!(tolerance::allowed("(-0.001)^(1/3)"), 1);
    // A longer expression, a call among the arguments and text that looks like a call do not.
    assert_eq!(tolerance::allowed("A1+B1+EXP(1)"), 0);
    assert_eq!(tolerance::allowed("EXP(1)+A1"), 0);
    assert_eq!(tolerance::allowed("EXP(EXP(1))"), 0);
    assert_eq!(tolerance::allowed("EXP(SUM(A1:B2))"), 0);
    assert_eq!(tolerance::allowed("SUM(A1:B2)^2"), 0);
    assert_eq!(tolerance::allowed("A1^B1^EXP(1)"), 0);
    assert_eq!(tolerance::allowed(r#""a^b""#), 0);
    assert_eq!(tolerance::allowed(r#"LEN("EXP(1)")"#), 0);
    assert_eq!(tolerance::allowed(r#"EXP(1)&"x""#), 0);
    assert_eq!(tolerance::allowed("IF(TRUE,EXP(1),0)"), 0);
    assert_eq!(
        tolerance::allowed("INDEX(GROWTH({2,4,6},{1,2,3}),EXP(1),3)"),
        0
    );
}
