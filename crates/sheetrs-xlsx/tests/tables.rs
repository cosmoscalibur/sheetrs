//! The table parts of a sheet: what is read of them, what stays when the workbook is written back
//! and how their references are written in ODS.

#[path = "common/parts.rs"]
mod parts;

use std::error::Error as StdError;
use std::io::{Cursor, Read};

use parts::{REL_NS, package, rels_xml, workbook_xml, worksheet_xml};
use sheetrs_core::{CellPos, Table, Workbook};

type TestResult = Result<(), Box<dyn StdError>>;

/// A sheet with the table `Table1` over `A1:B3` and, in `D2`, a formula that reads it by the
/// names of its columns.
fn workbook() -> Result<Workbook, Box<dyn StdError>> {
    let text = |value: &str| format!(r#"t="inlineStr"><is><t>{value}</t></is></c>"#);
    let rows = format!(
        r#"<row r="1"><c r="A1" {}<c r="B1" {}</row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>10</v></c><c r="D2"><f>Table1[[#This Row],[Col2]]+SUM(Table1[Col])</f></c></row><row r="3"><c r="A3"><v>2</v></c><c r="B3"><v>20</v></c></row>"#,
        text("Col"),
        text("Col2"),
    );
    let sheet = worksheet_xml(&rows).replace(
        "</worksheet>",
        r#"<tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></tableParts></worksheet>"#,
    );
    let table = r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:B3"><tableColumns count="2"><tableColumn id="1" name="Col"/><tableColumn id="2" name="Col2"/></tableColumns></table>"#;
    let parts = [
        (
            "xl/workbook.xml",
            workbook_xml(r#"<sheet name="S1" sheetId="1" r:id="rId1"/>"#, ""),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>"#
            )),
        ),
        ("xl/worksheets/sheet1.xml", sheet),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{REL_NS}/table" Target="../tables/table1.xml"/>"#
            )),
        ),
        ("xl/tables/table1.xml", table.to_owned()),
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="xl/workbook.xml"/>"#
            )),
        ),
    ];
    Ok(sheetrs_xlsx::read(package(&parts)?)?)
}

fn expected() -> Table {
    Table {
        name: "Table1".to_owned(),
        area: (CellPos { row: 0, col: 0 }, CellPos { row: 2, col: 1 }),
        header: true,
        totals: false,
        columns: vec!["Col".to_owned(), "Col2".to_owned()],
    }
}

#[test]
fn a_table_part_is_read_and_stays_when_the_workbook_is_written() -> TestResult {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook()?, &mut bytes)?;
    let read = sheetrs_xlsx::read(bytes)?;
    let sheet = read.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.named_tables(), [expected()]);
    Ok(())
}

#[test]
fn a_structured_reference_is_written_in_ods_as_the_cells_it_reads() -> TestResult {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook()?, &mut bytes)?;
    let mut content = String::new();
    zip::ZipArchive::new(bytes)?
        .by_name("content.xml")?
        .read_to_string(&mut content)?;
    assert!(
        content.contains("of:=[$'S1'.$B2]+SUM([$'S1'.$A$2:.$A$3])"),
        "{content}"
    );
    Ok(())
}
