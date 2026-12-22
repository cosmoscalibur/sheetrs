//! The tables that keep the cells of other documents are read as that, not as sheets, and are
//! written back; the formulas that refer to them calculate from them.

use std::error::Error as StdError;
use std::io::Cursor;

use sheetrs_core::{CachedValue, CellPos, ExternalCache, NamedExpression, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

/// A workbook with the link `[1]`, whose sheet `My Data` keeps 5 in `B3` and `x` in `A1`, read
/// back from the ODS package it is written as.
fn written() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.add_numbered_external_link(1, "file:///nowhere/other.ods");
    workbook.set_external_cache(1, cache());
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(
        CellPos { row: 0, col: 0 },
        &sheetrs_core::Cell {
            value: Value::Number(5.0),
            formula: Some(sheetrs_core::Formula::Text(
                "of:=['file:///nowhere/other.ods'#$'My Data'.B3]".to_owned(),
            )),
            stale: false,
        },
    )?;
    sheet.finish();
    workbook.set_formula_grammar(sheetrs_core::FormulaGrammar::OpenFormula);
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    Ok(sheetrs_ods::read(Cursor::new(bytes.into_inner()))?)
}

fn cache() -> ExternalCache {
    ExternalCache {
        sheets: vec![(
            "My Data".to_owned(),
            [
                (
                    CellPos { row: 0, col: 0 },
                    CachedValue::Text("x".to_owned()),
                ),
                (CellPos { row: 2, col: 1 }, CachedValue::Number(5.0)),
            ]
            .into(),
        )],
    }
}

#[test]
fn a_table_that_keeps_another_document_is_no_sheet() -> Result<(), Box<dyn StdError>> {
    let workbook = written()?;
    let sheets: Vec<&str> = workbook.sheets().map(|sheet| sheet.name()).collect();
    assert_eq!(sheets, ["S1"]);
    assert_eq!(workbook.external_cache(1), Some(&cache()));
    Ok(())
}

#[test]
fn a_reference_by_address_reads_the_table_that_keeps_it() -> Result<(), Box<dyn StdError>> {
    let workbook = written()?;
    let context = Context {
        names: &[],
        sheets: Some(&["S1"]),
    };
    let expression = parse(
        "SUM(['file:///nowhere/other.ods'#$'My Data'.A1:.B3])",
        Dialect::OpenFormula,
        context,
    )?;
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 0, col: 0 },
        now: 0.0,
        resolver: None,
    };
    assert_eq!(evaluate(&expression, &site), Value::Number(5.0));
    Ok(())
}

#[test]
fn a_document_that_only_a_name_reads_keeps_its_cells() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.add_numbered_external_link(1, "file:///nowhere/other.ods");
    workbook.set_external_cache(1, cache());
    workbook.sheet_builder("S1").finish();
    workbook.define_name(NamedExpression {
        name: "ext".to_owned(),
        scope: None,
        expression: "'[1]My Data'!$B$3".to_owned(),
        base: CellPos { row: 0, col: 0 },
        hidden: false,
    });
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let read = sheetrs_ods::read(Cursor::new(bytes.into_inner()))?;
    assert_eq!(read.external_cache(1), Some(&cache()));
    let name = read.names().first().ok_or("no name")?;
    assert_eq!(
        name.expression,
        "['file:///nowhere/other.ods'#$'My Data'.$B$3]"
    );
    Ok(())
}
