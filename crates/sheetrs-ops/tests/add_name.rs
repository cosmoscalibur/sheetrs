//! `AddName` stores the text of the expression it is given, and accepts the names that
//! `docs/specs/ops/add-name.md` lists.

use sheetrs_calc::Clock;
use sheetrs_core::Workbook;
use sheetrs_ops::{Clipboard, NameRef, Operation, execute_with};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn add_name(name: &str, expression: &str) -> Operation {
    Operation::AddName {
        target: NameRef {
            name: name.to_owned(),
            sheet: None,
        },
        expression: expression.to_owned(),
    }
}

fn book() -> Workbook {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    workbook
}

#[test]
fn an_expression_is_stored_without_validation() -> TestResult {
    for (index, expression) in ["SUM(", "1+", "#REF!", ""].into_iter().enumerate() {
        let mut workbook = book();
        let name = format!("expr_{index}");
        execute_with(
            &mut workbook,
            &[add_name(&name, expression)],
            Clock::Fixed(45_000.5),
            &Clipboard::new(),
        )?;
        let stored = workbook
            .names()
            .iter()
            .find(|found| found.name == name)
            .ok_or("name defined")?;
        assert_eq!(stored.expression, expression);
    }
    Ok(())
}

#[test]
fn names_starting_with_r1c1_refused() {
    for name in [
        "R",
        "rc",
        "Rc",
        "RC1",
        "R1C",
        "R1x",
        "R1Cx",
        "RC1x",
        "C2abc",
        "R1C2x",
        "C1R1",
        "R1R",
        "R01x",
        "R1048576x",
        "C16384x",
        "A01",
        "?x",
    ] {
        let mut workbook = book();
        let result = execute_with(
            &mut workbook,
            &[add_name(name, "1")],
            Clock::Fixed(45_000.5),
            &Clipboard::new(),
        );
        assert!(
            matches!(
                &result,
                Err(sheetrs_ops::Error::Operation(_, cause))
                    if matches!(**cause, sheetrs_ops::Error::InvalidName { .. })
            ),
            "{name}: {result:?}"
        );
    }
}

#[test]
fn names_that_read_as_a_cell_or_hold_characters_the_office_refuses_are_refused() {
    for name in [
        "",
        "A1",
        "a1",
        "R1C1",
        "c",
        "R1",
        "C2",
        "XFD1",
        "AB1000000",
        "1abc",
        "a b",
        "a.b",
        "a-b",
        "a\\b",
        "a!b",
        "a,b",
        "a/b",
        "a(b",
        "n\u{303}andu",
    ] {
        let mut workbook = book();
        let result = execute_with(
            &mut workbook,
            &[add_name(name, "1")],
            Clock::Fixed(45_000.5),
            &Clipboard::new(),
        );
        assert!(
            matches!(
                &result,
                Err(sheetrs_ops::Error::Operation(_, cause))
                    if matches!(**cause, sheetrs_ops::Error::InvalidName { .. })
            ),
            "{name}: {result:?}"
        );
    }
}

#[test]
fn names_that_look_like_other_things_accepted() -> TestResult {
    for name in [
        "_x", "ZZZ1", "TRUE", "SUM", "ñandú", "a?b", "A1048577", "XFE1", "RCx", "CR", "cR1x",
        "R_1", "R0", "C0x", "R1C0x", "R0C1", "RC0x", "C16385x", "R1048577", "R1C16385", "A1x",
        "٣abc", "²a",
    ] {
        let mut workbook = book();
        execute_with(
            &mut workbook,
            &[add_name(name, "1")],
            Clock::Fixed(45_000.5),
            &Clipboard::new(),
        )?;
        assert!(
            workbook.names().iter().any(|found| found.name == name),
            "{name}"
        );
    }
    Ok(())
}
