//! The values that the reader takes from the cells of a table: the typed ones, the text with its
//! spaces, tabs and line breaks, and the cells and rows that stand for several.

use std::error::Error as StdError;

use sheetrs_core::{CellPos, Value, Workbook};
use sheetrs_ods::read;

mod common;
use common::{content_xml, document, package_with};

type TestResult = Result<(), Box<dyn StdError>>;

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

fn table(rows: &str) -> Result<Workbook, Box<dyn StdError>> {
    Ok(read(package_with(&content_xml(rows, "", ""), &[])?)?)
}

fn value_at(workbook: &Workbook, row: u32, col: u32) -> Option<Value> {
    workbook
        .sheet("S1")
        .and_then(|sheet| sheet.get(at(row, col)))
        .map(|view| view.to_cell().value)
}

/// The values of the cells of a row, each given as the XML of a cell.
fn row_of(cells: &[&str]) -> Result<Vec<Option<Value>>, Box<dyn StdError>> {
    let workbook = table(&format!(
        "<table:table-row>{}</table:table-row>",
        cells.concat()
    ))?;
    Ok((0..u32::try_from(cells.len())?)
        .map(|col| value_at(&workbook, 0, col))
        .collect())
}

/// The value of a text cell.
macro_rules! text {
    ($text:expr) => {
        Some(Value::Text($text.into()))
    };
}

#[test]
fn typed_cells_give_their_value() -> TestResult {
    let found = row_of(&[
        r#"<table:table-cell office:value-type="float" office:value="1.5"/>"#,
        r#"<table:table-cell office:value-type="percentage" office:value="0.25"/>"#,
        r#"<table:table-cell office:value-type="currency" office:value="3" office:currency="USD"/>"#,
        r#"<table:table-cell office:value-type="boolean" office:boolean-value="true"/>"#,
        r#"<table:table-cell office:value-type="boolean" office:boolean-value="false"/>"#,
        r#"<table:table-cell office:value-type="string" office:string-value="a"/>"#,
        r#"<table:table-cell office:value-type="string"><text:p>b</text:p></table:table-cell>"#,
        r#"<table:table-cell office:value-type="date" office:date-value="2020-01-02"/>"#,
        r#"<table:table-cell office:value-type="date" office:date-value="2020-01-02T12:00:00"/>"#,
        r#"<table:table-cell office:value-type="time" office:time-value="PT12H"/>"#,
        r#"<table:table-cell office:value-type="time" office:time-value="PT36H"/>"#,
    ])?;
    assert_eq!(
        found,
        [
            Some(Value::Number(1.5)),
            Some(Value::Number(0.25)),
            Some(Value::Number(3.0)),
            Some(Value::Bool(true)),
            Some(Value::Bool(false)),
            text!("a"),
            text!("b"),
            Some(Value::Number(43_832.0)),
            Some(Value::Number(43_832.5)),
            Some(Value::Number(0.5)),
            Some(Value::Number(1.5)),
        ]
    );
    Ok(())
}

#[test]
fn a_cell_without_a_value_is_empty() -> TestResult {
    let found = row_of(&[
        "<table:table-cell/>",
        r#"<table:table-cell office:value-type="float"/>"#,
        r#"<table:table-cell table:style-name="ce1"/>"#,
        r#"<table:table-cell office:value-type="float" office:value="2"/>"#,
    ])?;
    assert_eq!(found[0], None);
    assert_eq!(found[2], None);
    assert_eq!(found[3], Some(Value::Number(2.0)));
    Ok(())
}

#[test]
fn the_error_of_a_formula_is_left_to_be_calculated_again() -> TestResult {
    let rows = r#"<table:table-row><table:table-cell table:formula="of:=1/0" office:value-type="string" office:string-value="" calcext:value-type="error"><text:p>#DIV/0!</text:p></table:table-cell></table:table-row>"#;
    let content = document(
        "",
        &format!(r#"<table:table table:name="S1">{rows}</table:table>"#),
    );
    let workbook = read(package_with(&content, &[])?)?;
    let cell = workbook
        .sheet("S1")
        .and_then(|sheet| sheet.get(at(0, 0)))
        .ok_or("cell")?;
    assert!(cell.formula.is_some() && cell.stale);
    Ok(())
}

#[test]
fn spaces_tabs_and_line_breaks_of_a_paragraph() -> TestResult {
    let paragraph = |inner: &str| {
        format!(
            r#"<table:table-cell office:value-type="string"><text:p>{inner}</text:p></table:table-cell>"#
        )
    };
    let found = row_of(&[
        &paragraph(r#"a<text:s text:c="3"/>b"#),
        &paragraph("a<text:s/>b"),
        &paragraph("a<text:tab/>b"),
        &paragraph("a<text:line-break/>b"),
        &paragraph("  a  "),
        &paragraph("a&amp;b&lt;&#65;"),
        &paragraph("a<text:span>b<text:span>c</text:span></text:span>d"),
        &paragraph(r#"a<text:a xlink:href="x">b</text:a>"#),
        r#"<table:table-cell office:value-type="string"><text:p>hi</text:p><text:p>there</text:p></table:table-cell>"#,
        r#"<table:table-cell office:value-type="string"><office:annotation><text:p>note</text:p></office:annotation><text:p>x</text:p></table:table-cell>"#,
    ])?;
    assert_eq!(
        found,
        [
            text!("a   b"),
            text!("a b"),
            text!("a\tb"),
            text!("a\nb"),
            text!("  a  "),
            text!("a&b<A"),
            text!("abd"),
            text!("ab"),
            text!("hi\nthere"),
            text!("x"),
        ]
    );
    Ok(())
}

#[test]
fn repeated_cells_fill_their_columns() -> TestResult {
    let found = row_of(&[
        r#"<table:table-cell office:value-type="float" office:value="2" table:number-columns-repeated="3"/>"#,
        r#"<table:table-cell table:number-columns-repeated="2"/>"#,
        r#"<table:table-cell office:value-type="string" table:number-columns-repeated="2"><text:p>t</text:p></table:table-cell>"#,
    ])?;
    let workbook = table(concat!(
        r#"<table:table-row><table:table-cell office:value-type="float" office:value="2" table:number-columns-repeated="3"/>"#,
        r#"<table:table-cell table:number-columns-repeated="2"/>"#,
        r#"<table:table-cell office:value-type="string" table:number-columns-repeated="2"><text:p>t</text:p></table:table-cell></table:table-row>"#,
    ))?;
    assert_eq!(found.len(), 3);
    let row: Vec<_> = (0..8).map(|col| value_at(&workbook, 0, col)).collect();
    let two = Some(Value::Number(2.0));
    assert_eq!(
        row,
        [
            two.clone(),
            two.clone(),
            two,
            None,
            None,
            text!("t"),
            text!("t"),
            None
        ]
    );
    Ok(())
}

#[test]
fn repeated_rows_fill_their_rows() -> TestResult {
    let workbook = table(concat!(
        r#"<table:table-row table:number-rows-repeated="2"><table:table-cell office:value-type="float" office:value="1"/></table:table-row>"#,
        r#"<table:table-row table:number-rows-repeated="3"><table:table-cell/></table:table-row>"#,
        r#"<table:table-row><table:table-cell office:value-type="float" office:value="9"/></table:table-row>"#,
    ))?;
    let column: Vec<_> = (0..7).map(|row| value_at(&workbook, row, 0)).collect();
    let one = Some(Value::Number(1.0));
    assert_eq!(
        column,
        [
            one.clone(),
            one,
            None,
            None,
            None,
            Some(Value::Number(9.0)),
            None
        ]
    );
    Ok(())
}

#[test]
fn a_repeat_count_that_is_not_a_positive_number_counts_one() -> TestResult {
    for count in ["0", "-1", "x", ""] {
        let found = row_of(&[
            &format!(
                r#"<table:table-cell office:value-type="float" office:value="2" table:number-columns-repeated="{count}"/>"#
            ),
            r#"<table:table-cell office:value-type="float" office:value="3"/>"#,
        ])?;
        assert_eq!(
            found,
            [Some(Value::Number(2.0)), Some(Value::Number(3.0))],
            "{count:?}"
        );
    }
    Ok(())
}
