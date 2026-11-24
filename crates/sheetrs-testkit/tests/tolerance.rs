//! The table of approved numeric exceptions is well formed.

use std::fs;

use sheetrs_testkit::tolerance::{self, EXCEPTION_LIMIT, Standing, rows};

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
            tolerance::allowed(&row.case) == row.ulps || row.kind == Standing::Approved,
            "{}: the cap of the case is not the one of its row",
            row.function
        );
        assert!(
            row.kind != Standing::Approved || tolerance::allowed(&row.case) >= row.ulps,
            "{}: the case does not call the function",
            row.function
        );
        assert!(
            row.kind != Standing::Exception || (2..EXCEPTION_LIMIT).contains(&row.ulps),
            "{}: an exception is from 2 units to under {EXCEPTION_LIMIT}, and the case {:?} has {}",
            row.function,
            row.case,
            row.ulps
        );
        assert!(
            row.kind != Standing::Case || row.ulps == 1,
            "{}: an approved case is of one unit, and the case {:?} has {}",
            row.function,
            row.case,
            row.ulps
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

/// The cells of the rows of one table of the document.
fn table_cells(document: &str, heading: &str) -> Vec<Vec<String>> {
    let mut in_section = false;
    let mut rows = Vec::new();
    for line in document.lines() {
        if let Some(title) = line.strip_prefix("## ") {
            in_section = title == heading;
        } else if in_section && line.starts_with("| `") {
            rows.push(
                line.trim_matches('|')
                    .split(" | ")
                    .map(|cell| cell.trim().to_owned())
                    .collect(),
            );
        }
    }
    rows
}

/// The functions that call no function of the library of mathematics: no tolerance of one unit is
/// approved for them, and the cases that they have are of the order of their operations.
const WITHOUT_LIBM: &[&str] = &["MINVERSE", "TREND", "LINEST"];

/// The table of inputs that each test of the evaluator reads, in the order in which a case is looked up.
const TABLES: &[(&str, &str)] = &[
    ("operators_calculate", "eval_inputs.txt"),
    ("mathematical_functions_calculate", "math_inputs.txt"),
    ("bessel_calculate", "bessel_inputs.txt"),
    ("bonds_calculate", "bonds_inputs.txt"),
    ("convert_calculate", "convert_inputs.txt"),
    (
        "distributions_functions_calculate",
        "distributions_inputs.txt",
    ),
    ("engineering_functions_calculate", "engineering_inputs.txt"),
    ("financial_functions_calculate", "financial_inputs.txt"),
    ("fourier_calculate", "fourier_inputs.txt"),
    ("aggregates_rest_calculate", "math_misc_inputs.txt"),
    ("matrix_functions_calculate", "matrix_inputs.txt"),
    ("options_calculate", "options_inputs.txt"),
    ("statistical_functions_calculate", "stats_inputs.txt"),
];

/// The number after `marker` in `text`.
fn number_after(text: &str, marker: &str) -> Option<u64> {
    let rest = text.split_once(marker)?.1;
    let digits: String = rest.chars().take_while(char::is_ascii_digit).collect();
    digits.parse().ok()
}

/// The `Test` cell of every row of the document names a test that reads a table with the case of the row.
#[test]
fn tolerance_tests_read_their_cases() -> Result<(), Box<dyn std::error::Error>> {
    let document = fs::read_to_string(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../docs/numeric-exceptions.md"
    ))?;
    for heading in [
        "Approved tolerances",
        "Approved cases",
        "Approved exceptions",
        "Open defects",
    ] {
        for cells in table_cells(&document, heading) {
            let case = cells[1].trim_matches('`');
            let test = cells[4].trim_matches('`');
            let (_, file) = TABLES
                .iter()
                .find(|(name, _)| *name == test)
                .unwrap_or_else(|| panic!("{heading}: {test:?} is no test of the tables"));
            let inputs = fs::read_to_string(format!("{}/data/{file}", env!("CARGO_MANIFEST_DIR")))?;
            assert!(
                inputs.lines().any(|line| line == case),
                "{heading}: {test} reads {file}, which does not have {case:?}"
            );
        }
    }
    Ok(())
}

/// Every approved row says its cause, and the cause is the one of its class: the library of mathematics for
/// an approved tolerance, an approved case and an exception that glibc explains, the family of the
/// distributions for the exceptions that it does not (with the units that glibc leaves not over the cap and
/// under the ceiling), and, for an open defect, that the cause is not the library. A function with a
/// tolerance or a case calls the library, a tolerance has no open row, and a case has one.
#[test]
fn tolerance_causes_match_their_class() -> Result<(), Box<dyn std::error::Error>> {
    let document = fs::read_to_string(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../docs/numeric-exceptions.md"
    ))?;
    let libm = "`libm`: ";
    for heading in [
        "Approved tolerances",
        "Approved cases",
        "Approved exceptions",
    ] {
        for cells in table_cells(&document, heading) {
            let cause = cells[3].as_str();
            let units: u64 = cells[2].parse()?;
            if let Some(left) = number_after(cause, "stays at ") {
                assert!(
                    heading == "Approved exceptions"
                        && cause.starts_with("distributions family, derived from `libm`")
                        && left <= units
                        && left < EXCEPTION_LIMIT,
                    "{heading}: the cause of {:?} leaves {left} units for a cap of {units}",
                    cells[1]
                );
            } else if heading == "Approved cases"
                && WITHOUT_LIBM.contains(&cells[0].trim_matches('`'))
            {
                assert!(
                    cause.starts_with("order of operations: "),
                    "{heading}: the cause of {:?} is {cause:?}",
                    cells[1]
                );
            } else {
                assert!(
                    cause.starts_with(libm),
                    "{heading}: the cause of {:?} is {cause:?}",
                    cells[1]
                );
            }
        }
    }
    for cells in table_cells(&document, "Open defects") {
        let reason = cells[5].as_str();
        assert!(
            reason.starts_with("not libm: ") || reason.starts_with("libm over the ceiling: "),
            "Open defects: the reason of {:?} is {reason:?}",
            cells[1]
        );
    }
    for row in rows() {
        let function = row.function.as_str();
        let open = rows()
            .iter()
            .any(|other| other.kind == Standing::Open && other.function == function);
        match row.kind {
            Standing::Approved | Standing::Case => {
                let without_libm = WITHOUT_LIBM.contains(&function);
                assert!(
                    !without_libm || row.kind == Standing::Case,
                    "{function} calls no function of the library and has a tolerance"
                );
                // The open defect of a function without the library is its measured cap on matrices
                // that the tables do not hold (`oracle_matrices`), not a row.
                assert!(
                    without_libm || open == (row.kind == Standing::Case),
                    "{function}: a tolerance has no open row and a case has one"
                );
            }
            Standing::Exception | Standing::Open => {}
        }
    }
    Ok(())
}
