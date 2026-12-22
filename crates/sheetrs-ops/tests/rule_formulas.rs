//! The formulas of the validations follow the cells that operations move and the sheets that they
//! rename.

use std::error::Error as StdError;

use sheetrs_core::{CellPos, FormulaGrammar, Validation, ValidationKind, Workbook};
use sheetrs_ops::{Operation, apply};

/// The first limit of the list validation of `Report` after `operation`, the list being `formula`
/// in the grammar `grammar`.
fn after(
    grammar: FormulaGrammar,
    formula: &str,
    operation: &Operation,
) -> Result<String, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("Data").finish();
    let mut report = workbook.sheet_builder("Report");
    let cell = CellPos { row: 0, col: 0 };
    report.add_validation(Validation {
        first: formula.to_owned(),
        ..Validation::new(vec![(cell, cell)], ValidationKind::List)
    });
    report.finish();
    workbook.set_formula_grammar(grammar);
    apply(&mut workbook, operation)?;
    let report = workbook.sheet("Report").ok_or("no sheet")?;
    let rule = report.validations().first().ok_or("no validation")?;
    Ok(rule.first.clone())
}

#[test]
fn a_list_follows_the_rows_deleted_above_it() -> Result<(), Box<dyn StdError>> {
    let delete = Operation::delete_rows("Data", 0, 1);
    let found = after(FormulaGrammar::Ooxml, "Data!$B$5:$B$9", &delete)?;
    assert_eq!(found, "Data!$B$4:$B$8");
    Ok(())
}

#[test]
fn a_list_of_ods_follows_the_rows_deleted_above_it() -> Result<(), Box<dyn StdError>> {
    let delete = Operation::delete_rows("Data", 0, 1);
    let found = after(FormulaGrammar::OpenFormula, "[$Data.$B$5:.$B$9]", &delete)?;
    assert_eq!(found, "[$Data.$B$4:.$B$8]");
    Ok(())
}

#[test]
fn a_list_names_a_renamed_sheet_by_its_new_name() -> Result<(), Box<dyn StdError>> {
    let rename = Operation::RenameSheet {
        sheet: "Data".to_owned(),
        name: "Source".to_owned(),
    };
    let found = after(FormulaGrammar::Ooxml, "Data!$B$5:$B$9", &rename)?;
    assert_eq!(found, "Source!$B$5:$B$9");
    Ok(())
}

const OBSERVED: &str = include_str!("../../sheetrs-testkit/data/rule_formulas_observations.tsv");

/// The first cell and the formula of each validation of `observe_rule_formulas.py` after
/// `operation`.
fn moved(operation: Option<&Operation>) -> Result<Vec<String>, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (column, formula) in [(0, "A2>0"), (2, "B1+$E$2+B$2+$E3>0")] {
        let area = (
            CellPos {
                row: 1,
                col: column,
            },
            CellPos {
                row: 9,
                col: column,
            },
        );
        sheet.add_validation(Validation {
            first: formula.to_owned(),
            ..Validation::new(vec![area], ValidationKind::Custom)
        });
    }
    sheet.finish();
    if let Some(operation) = operation {
        apply(&mut workbook, operation)?;
    }
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    Ok(sheet
        .validations()
        .iter()
        .filter_map(|rule| {
            let first = rule.areas.first()?.0;
            let column = char::from(b'A' + u8::try_from(first.col).ok()?);
            Some(format!("{column}{}\t{}", first.row + 1, rule.first))
        })
        .collect())
}

#[test]
fn the_formulas_of_validations_move_as_the_oracle_moves_them() -> Result<(), Box<dyn StdError>> {
    let changes = [
        ("load", None),
        ("row1", Some(Operation::delete_rows("S1", 0, 1))),
        ("row2", Some(Operation::delete_rows("S1", 1, 1))),
        ("rows23", Some(Operation::delete_rows("S1", 1, 2))),
        ("colA", Some(Operation::delete_columns("S1", 0, 1))),
        ("insert2", Some(Operation::add_rows("S1", 1, 1))),
        ("insert5", Some(Operation::add_rows("S1", 4, 1))),
    ];
    for (label, operation) in changes {
        let observed: Vec<&str> = OBSERVED
            .lines()
            .filter_map(|line| line.strip_prefix(label)?.strip_prefix('\t'))
            .collect();
        assert_eq!(moved(operation.as_ref())?, observed, "{label}");
    }
    Ok(())
}
