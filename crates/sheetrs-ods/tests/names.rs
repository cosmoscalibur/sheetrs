//! The base cell that the relative references of a name are written from.

use std::error::Error as StdError;
use std::io::Cursor;

use sheetrs_core::{Cell, CellPos, Formula, FormulaGrammar, NamedExpression, Value, Workbook};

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

/// The oracle saves what a text of ODS leaves open with its parentheses closed.
#[test]
fn a_parenthesis_left_open_in_ods_is_closed_when_saved() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(
        CellPos { row: 0, col: 1 },
        &Cell {
            value: Value::Number(0.0),
            formula: Some(Formula::Text("of:=SUM([.A1]".to_owned())),
            stale: false,
        },
    )?;
    sheet.finish();
    workbook.set_formula_grammar(FormulaGrammar::OpenFormula);
    workbook.define_name(NamedExpression {
        name: "open".to_owned(),
        scope: None,
        expression: "SUM([$S1.$A$1]".to_owned(),
        base: CellPos { row: 0, col: 0 },
        hidden: false,
    });
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let read = sheetrs_ods::read(bytes)?;
    let formula = read
        .sheet("S1")
        .and_then(|view| view.get(CellPos { row: 0, col: 1 }))
        .and_then(|cell| cell.to_cell().formula);
    assert_eq!(formula, Some(Formula::Text("of:=SUM([.A1])".to_owned())));
    assert_eq!(read.names()[0].expression, "SUM([$S1.$A$1])");
    Ok(())
}
