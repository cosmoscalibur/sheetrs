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
        base_sheet: 0,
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

/// What is kept of a table of another document whose first row is `cells`.
fn kept_cells(cells: &str) -> Result<Vec<(u32, CachedValue)>, Box<dyn StdError>> {
    let namespace = "urn:oasis:names:tc:opendocument:xmlns";
    let content = format!(
        r#"<office:document-content xmlns:office="{namespace}:office:1.0" xmlns:table="{namespace}:table:1.0" xmlns:text="{namespace}:text:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"><office:body><office:spreadsheet><table:table table:name="S1"/><table:table table:name="'file:///nowhere/other.ods'#D"><table:table-source xlink:href="../other.ods" table:table-name="D" table:mode="copy-results-only"/><table:table-row>{cells}</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
    );
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    writer.start_file("mimetype", options)?;
    std::io::Write::write_all(
        &mut writer,
        b"application/vnd.oasis.opendocument.spreadsheet",
    )?;
    writer.start_file("content.xml", options)?;
    std::io::Write::write_all(&mut writer, content.as_bytes())?;
    let workbook = sheetrs_ods::read(Cursor::new(writer.finish()?.into_inner()))?;
    let cache = workbook.external_cache(1).ok_or("no cache")?;
    Ok(cache.sheets[0]
        .1
        .iter()
        .map(|(pos, value)| (pos.col, value.clone()))
        .collect())
}

#[test]
fn a_cell_of_a_kept_table_without_a_value_nor_text_is_empty() -> Result<(), Box<dyn StdError>> {
    let cells = concat!(
        r#"<table:table-cell office:value-type="float"/>"#,
        r#"<table:table-cell office:value-type="boolean"/>"#,
        r#"<table:table-cell office:value-type="string"><text:p/></table:table-cell>"#,
        // As the office writes an error.
        r#"<table:table-cell><text:p/></table:table-cell>"#,
    );
    assert_eq!(kept_cells(cells)?, []);
    Ok(())
}

#[test]
fn a_cell_of_a_kept_table_with_a_value_or_text_keeps_it() -> Result<(), Box<dyn StdError>> {
    let cells = concat!(
        r#"<table:table-cell office:value-type="float" office:value="7"><text:p/></table:table-cell>"#,
        r#"<table:table-cell office:value-type="boolean" office:boolean-value="true"/>"#,
        r#"<table:table-cell><text:p>x</text:p></table:table-cell>"#,
    );
    assert_eq!(
        kept_cells(cells)?,
        [
            (0, CachedValue::Number(7.0)),
            (1, CachedValue::Number(1.0)),
            (2, CachedValue::Text("x".to_owned())),
        ]
    );
    Ok(())
}
