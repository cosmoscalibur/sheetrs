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
