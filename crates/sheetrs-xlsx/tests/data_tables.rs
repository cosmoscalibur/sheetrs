//! Data tables of XLSX as the formulas that the office makes of them.

use std::error::Error as StdError;
use std::io::{Cursor, Write as _};

use sheetrs_core::{CellPos, CellRef, Formula, Value, Workbook};
use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// The rows of a sheet, named as the variant of `datatable_observations.tsv` that holds what the
/// office made of the cells of the area of its table.
struct Variant {
    name: &'static str,
    rows: String,
}

fn number(address: &str, value: f64) -> String {
    format!(r#"<c r="{address}"><v>{value}</v></c>"#)
}

fn formula(address: &str, text: &str, value: f64) -> String {
    format!(r#"<c r="{address}"><f>{text}</f><v>{value}</v></c>"#)
}

fn table(address: &str, attributes: &str) -> String {
    format!(r#"<c r="{address}"><f t="dataTable" {attributes}/><v>2</v></c>"#)
}

fn by_column() -> Variant {
    Variant {
        name: "column",
        rows: format!(
            r#"<row r="1">{}</row><row r="2">{}</row><row r="3">{}{}</row><row r="4">{}{}</row><row r="5">{}{}</row>"#,
            number("A1", 10.0),
            formula("B2", "A1*2", 20.0),
            number("A3", 1.0),
            table("B3", r#"ref="B3:B5" dt2D="0" dtr="0" r1="A1""#),
            number("A4", 2.0),
            number("B4", 4.0),
            number("A5", 3.0),
            number("B5", 6.0)
        ),
    }
}

fn by_row() -> Variant {
    Variant {
        name: "row",
        rows: format!(
            r#"<row r="1">{}</row><row r="2">{}{}{}</row><row r="3">{}{}{}{}</row>"#,
            number("A1", 10.0),
            number("C2", 1.0),
            number("D2", 2.0),
            number("E2", 3.0),
            formula("B3", "A1*2", 20.0),
            table("C3", r#"ref="C3:E3" dt2D="0" dtr="1" r1="A1""#),
            number("D3", 4.0),
            number("E3", 6.0)
        ),
    }
}

fn two_dimensions() -> Variant {
    Variant {
        name: "two_dimensions",
        rows: format!(
            r#"<row r="1">{}</row><row r="2">{}</row><row r="4">{}{}{}</row><row r="5">{}{}{}</row><row r="6">{}{}{}</row>"#,
            number("A1", 1.0),
            number("A2", 1.0),
            formula("B4", "A1+A2", 2.0),
            number("C4", 1.0),
            number("D4", 2.0),
            number("B5", 10.0),
            table("C5", r#"ref="C5:D6" dt2D="1" dtr="1" r1="A1" r2="A2""#),
            number("D5", 12.0),
            number("B6", 20.0),
            number("C6", 21.0),
            number("D6", 22.0)
        ),
    }
}

fn read(rows: &str) -> Result<Workbook, Box<dyn StdError>> {
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)),
        ("xl/workbook.xml", format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#)),
        ("xl/_rels/workbook.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#)),
        ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#)),
    ];
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    for (name, content) in &parts {
        writer.start_file(*name, options)?;
        writer.write_all(content.as_bytes())?;
    }
    Ok(sheetrs_xlsx::read(Cursor::new(
        writer.finish()?.into_inner(),
    ))?)
}

fn position(address: &str) -> Result<CellPos, Box<dyn StdError>> {
    let reference = CellRef::from_a1(address)?;
    Ok(CellPos {
        row: reference.row.index,
        col: reference.col.index,
    })
}

const OBSERVATIONS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/datatable_observations.tsv"
);

/// A line of the observations: the cell, the kind and the text.
type Observed = (String, String, String);

/// The lines of the variant `name` in the observations: the cell, the kind of what the office holds
/// there (`FORMULA`, `VALUE` or `EMPTY`) and its text.
fn observed(name: &str) -> Result<Vec<Observed>, Box<dyn StdError>> {
    let text = std::fs::read_to_string(OBSERVATIONS)?;
    Ok(text
        .lines()
        .filter_map(|line| {
            let mut fields = line.split('\t');
            let (variant, cell, kind, text) = (
                fields.next()?,
                fields.next()?,
                fields.next()?,
                fields.next()?,
            );
            (variant == name && matches!(kind, "FORMULA" | "VALUE" | "EMPTY"))
                .then(|| (cell.to_owned(), kind.to_owned(), text.to_owned()))
        })
        .collect())
}

/// The cells of the area of a data table are the formulas that the office makes of them, which the
/// observations write in the grammar of ODS (`=TABLE(B$2;$A$1;$A3)`) and the model holds in the one
/// of XLSX.
#[test]
fn data_tables_become_table_formulas() -> Result<(), Box<dyn StdError>> {
    for variant in [by_column(), by_row(), two_dimensions()] {
        let workbook = read(&variant.rows)?;
        let view = workbook.sheet("S1").ok_or("a sheet")?;
        let lines = observed(variant.name)?;
        assert!(lines.len() >= 3, "{}", variant.name);
        for (address, kind, text) in lines {
            assert_eq!(kind, "FORMULA", "{} {address}", variant.name);
            let cell = view.get(position(&address)?).ok_or("a cell")?.to_cell();
            let office = text.trim_start_matches('=').replace(';', ",");
            assert_eq!(
                cell.formula,
                Some(Formula::Text(office)),
                "{} {address}",
                variant.name
            );
        }
    }
    Ok(())
}

/// A data table over `A1:B3` whose attributes are `attributes` makes no formula in its cells, which
/// the oracle observes as `name`.
fn assert_data_table_makes_no_formula(
    name: &str,
    attributes: &str,
) -> Result<(), Box<dyn StdError>> {
    let rows = format!(
        r#"<row r="1">{}</row><row r="2">{}</row><row r="3">{}</row>"#,
        number("A1", 10.0),
        table("B2", attributes),
        number("B3", 8.0)
    );
    let workbook = read(&rows)?;
    let view = workbook.sheet("S1").ok_or("a sheet")?;
    let lines = observed(name)?;
    assert_eq!(lines.len(), 2, "{name}");
    for (address, kind, text) in lines {
        let cell = view.get(position(&address)?).map(|cell| cell.to_cell());
        if kind == "EMPTY" {
            assert!(
                cell.is_none_or(|cell| cell.formula.is_none()),
                "{name} {address}"
            );
        } else {
            let cell = cell.ok_or("a cell")?;
            assert_eq!(cell.formula, None, "{name} {address}");
            assert_eq!(cell.value, Value::Number(text.parse()?), "{name} {address}");
        }
    }
    Ok(())
}

/// No input cell, an input that is not a cell and a deleted input: the first cell is empty and the
/// others stay constants.
#[test]
fn a_data_table_without_inputs_makes_no_formula() -> Result<(), Box<dyn StdError>> {
    assert_data_table_makes_no_formula("no_inputs", r#"ref="B2:B3""#)
}

#[test]
fn a_data_table_with_an_input_that_is_not_an_address_makes_no_formula()
-> Result<(), Box<dyn StdError>> {
    assert_data_table_makes_no_formula("bad_input", r#"ref="B2:B3" r1="ZZZZ99999""#)
}

#[test]
fn a_data_table_with_a_deleted_input_makes_no_formula() -> Result<(), Box<dyn StdError>> {
    assert_data_table_makes_no_formula(
        "deleted_input",
        r#"ref="B2:B3" dt2D="0" dtr="0" r1="A1" del1="1""#,
    )
}
