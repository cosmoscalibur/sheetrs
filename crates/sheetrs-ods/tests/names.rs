//! The base cell that the relative references of a name are written from.

use std::error::Error as StdError;
use std::io::Cursor;

use sheetrs_core::{CellPos, FormulaGrammar, NamedExpression, Workbook};

#[test]
fn the_base_cell_of_a_name_is_written_and_read() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S 1").finish();
    workbook.set_formula_grammar(FormulaGrammar::OpenFormula);
    let name = NamedExpression {
        name: "here".to_owned(),
        scope: None,
        expression: "$'S 1'.$A2".to_owned(),
        base: CellPos { row: 4, col: 27 },
        hidden: false,
    };
    workbook.define_name(name.clone());
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let read = sheetrs_ods::read(bytes)?;
    assert_eq!(read.names(), [name]);
    Ok(())
}
