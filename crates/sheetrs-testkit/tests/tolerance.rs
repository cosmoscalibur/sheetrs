//! The table of approved numeric exceptions is well formed.

use std::fs;

use sheetrs_testkit::tolerance::{self, EXCEPTION_LIMIT, Standing, rows};

fn inputs() -> Result<Vec<String>, Box<dyn std::error::Error>> {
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
    Ok(inputs)
}

#[test]
fn every_tolerance_case_is_a_formula_input_of_the_oracle_data()
-> Result<(), Box<dyn std::error::Error>> {
    let inputs = inputs()?;
    for row in rows() {
        assert!(
            inputs.contains(&row.case),
            "{}: the case {:?} is in no table of inputs",
            row.function,
            row.case
        );
    }
    Ok(())
}

#[test]
fn a_tolerance_row_is_of_at_least_one_unit() {
    for row in rows() {
        assert!(
            row.ulps > 0,
            "{}: a row of 0 units is no exception",
            row.function
        );
    }
}

#[test]
fn the_cap_of_the_case_is_the_one_of_its_row() {
    for row in rows() {
        assert!(
            tolerance::allowed(&row.case) == row.ulps || row.kind == Standing::Approved,
            "{}: the cap of the case is not the one of its row",
            row.function
        );
    }
}

#[test]
fn the_case_of_an_approved_tolerance_calls_its_function() {
    for row in rows() {
        assert!(
            row.kind != Standing::Approved || tolerance::allowed(&row.case) >= row.ulps,
            "{}: the case does not call the function",
            row.function
        );
    }
}

#[test]
fn an_approved_exception_is_from_two_units_to_under_the_limit() {
    for row in rows() {
        assert!(
            row.kind != Standing::Exception || (2..EXCEPTION_LIMIT).contains(&row.ulps),
            "{}: an exception is from 2 units to under {EXCEPTION_LIMIT}, and the case {:?} has {}",
            row.function,
            row.case,
            row.ulps
        );
    }
}

#[test]
fn an_approved_case_is_of_one_unit() {
    for row in rows() {
        assert!(
            row.kind != Standing::Case || row.ulps == 1,
            "{}: an approved case is of one unit, and the case {:?} has {}",
            row.function,
            row.case,
            row.ulps
        );
    }
}

#[test]
fn the_function_that_is_the_formula_has_the_tolerance() {
    assert_eq!(tolerance::allowed("EXP(1)"), 1);
}

#[test]
fn a_negated_function_has_the_tolerance() {
    assert_eq!(tolerance::allowed("-EXP(1)"), 1);
}

#[test]
fn a_function_in_parentheses_has_the_tolerance() {
    assert_eq!(tolerance::allowed("(EXP(1))"), 1);
}

#[test]
fn a_function_with_the_prefix_of_the_file_has_the_tolerance() {
    assert_eq!(tolerance::allowed("_xlfn.ACOTH(2)"), 1);
}

#[test]
fn a_function_of_an_expression_has_the_tolerance() {
    assert_eq!(tolerance::allowed("EXP(A1+B1*2)"), 1);
}

#[test]
fn the_function_that_an_index_picks_has_the_tolerance() {
    assert_eq!(tolerance::allowed("INDEX(GROWTH({2,4,6},{1,2,3}),1,3)"), 1);
}

#[test]
fn a_power_of_a_negative_number_has_the_tolerance() {
    assert_eq!(tolerance::allowed("(-0.001)^(1/3)"), 1);
}

/// A longer expression, a call among the arguments and text that looks like a call do not.
#[test]
fn a_call_after_a_sum_has_no_tolerance() {
    assert_eq!(tolerance::allowed("A1+B1+EXP(1)"), 0);
}

#[test]
fn a_call_before_a_sum_has_no_tolerance() {
    assert_eq!(tolerance::allowed("EXP(1)+A1"), 0);
}

#[test]
fn a_call_inside_a_call_has_no_tolerance() {
    assert_eq!(tolerance::allowed("EXP(EXP(1))"), 0);
}

#[test]
fn a_call_of_a_range_function_has_no_tolerance() {
    assert_eq!(tolerance::allowed("EXP(SUM(A1:B2))"), 0);
}

#[test]
fn a_power_of_a_call_has_no_tolerance() {
    assert_eq!(tolerance::allowed("SUM(A1:B2)^2"), 0);
}

#[test]
fn a_call_in_a_chain_of_powers_has_no_tolerance() {
    assert_eq!(tolerance::allowed("A1^B1^EXP(1)"), 0);
}

#[test]
fn a_power_sign_inside_a_text_has_no_tolerance() {
    assert_eq!(tolerance::allowed(r#""a^b""#), 0);
}

#[test]
fn a_call_inside_a_text_has_no_tolerance() {
    assert_eq!(tolerance::allowed(r#"LEN("EXP(1)")"#), 0);
}

#[test]
fn a_call_joined_to_a_text_has_no_tolerance() {
    assert_eq!(tolerance::allowed(r#"EXP(1)&"x""#), 0);
}

#[test]
fn a_call_inside_a_conditional_has_no_tolerance() {
    assert_eq!(tolerance::allowed("IF(TRUE,EXP(1),0)"), 0);
}

#[test]
fn a_call_inside_the_index_of_an_index_has_no_tolerance() {
    assert_eq!(
        tolerance::allowed("INDEX(GROWTH({2,4,6},{1,2,3}),EXP(1),3)"),
        0
    );
}

/// The rows of one table of `docs/numeric-exceptions.md` as (function, case, units), for the
/// section that starts with `heading`; the units are in column `units_at` of the table.
fn documented(document: &str, heading: &str, units_at: usize) -> Vec<(String, String, u64)> {
    let mut in_section = false;
    let mut rows = Vec::new();
    for line in document.lines() {
        if let Some(title) = line.strip_prefix("## ") {
            in_section = title == heading;
        } else if in_section && line.starts_with("| `") {
            let cells: Vec<&str> = line.trim_matches('|').split(" | ").map(str::trim).collect();
            let cell = |at: usize| {
                cells.get(at).copied().unwrap_or_else(|| {
                    panic!("{heading:?}: the row {line:?} has no column {at}");
                })
            };
            let ulps = cell(units_at).parse().unwrap_or_else(|_| {
                panic!("{heading:?}: the units of the row {line:?} are not a number");
            });
            rows.push((
                cell(0).trim_matches('`').to_owned(),
                cell(1).trim_matches('`').to_owned(),
                ulps,
            ));
        }
    }
    rows
}

#[test]
fn tolerance_rows_are_documented() -> Result<(), Box<dyn std::error::Error>> {
    let document = fs::read_to_string(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../docs/numeric-exceptions.md"
    ))?;
    // The column of the tolerance that the row says: the last one of the approved table.
    for (heading, standing, units_at) in [
        ("Approved tolerances", Standing::Approved, 5),
        ("Approved cases", Standing::Case, 2),
        ("Approved exceptions", Standing::Exception, 2),
        ("Open defects", Standing::Open, 2),
    ] {
        let mut expected: Vec<(String, String, u64)> = rows()
            .iter()
            .filter(|row| row.kind == standing)
            .map(|row| (row.function.clone(), row.case.clone(), row.ulps))
            .collect();
        let mut found = documented(&document, heading, units_at);
        expected.sort();
        found.sort();
        assert_eq!(
            found, expected,
            "the table {heading:?} of docs/numeric-exceptions.md is not the rows of numeric_tolerances.tsv"
        );
    }
    Ok(())
}
