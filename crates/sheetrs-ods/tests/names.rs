//! The base cell that the relative references of a name are written from.

use std::error::Error as StdError;
use std::io::Cursor;

use sheetrs_core::{
    Cell, CellPos, Formula, FormulaGrammar, FormulaRef, NamedExpression, SharedMember, Value,
    ValueRef, Workbook,
};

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

/// The oracle moves the references of a shared formula that it cannot read to each cell of its
/// group, and writes each text in ODS.
#[test]
fn a_shared_formula_that_cannot_be_read_is_written_for_each_cell() -> Result<(), Box<dyn StdError>>
{
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    let anchor = CellPos { row: 0, col: 3 };
    builder.load_view(
        anchor,
        &ValueRef::Number(0.0),
        Some(FormulaRef::Text("SUM(A1+$B$1+")),
        false,
        Some(SharedMember {
            group: 0,
            anchor_covers_itself: Some(true),
        }),
    )?;
    builder.set_shared_anchor(0, anchor);
    builder.load_view(
        CellPos { row: 2, col: 3 },
        &ValueRef::Number(0.0),
        Some(FormulaRef::Shared { index: 0 }),
        false,
        Some(SharedMember {
            group: 0,
            anchor_covers_itself: None,
        }),
    )?;
    builder.finish_loaded();
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let read = sheetrs_ods::read(bytes)?;
    let written = |row| {
        read.sheet("S1")
            .and_then(|view| view.get(CellPos { row, col: 3 }))
            .and_then(|cell| cell.to_cell().formula)
    };
    assert_eq!(
        written(0),
        Some(Formula::Text("of:=SUM([.A1]+[.$B$1]+)".to_owned()))
    );
    assert_eq!(
        written(2),
        Some(Formula::Text("of:=SUM([.A3]+[.$B$1]+)".to_owned()))
    );
    Ok(())
}
