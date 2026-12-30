//! The merged cells, the validations and the hyperlinks of an XLSX sheet follow the lines that are deleted or inserted
//! through `apply`, as the package is read and written.

use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;
use std::fmt::Write as _;
use std::io::{Cursor, Read, Write};

use sheetrs_ops::Operation;

type TestResult = Result<(), Box<dyn std::error::Error>>;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

/// The elements of the sheet that hold references: the merged cells of `A5:C5` and `B7:B8`, a list validation of
/// `C2:C9` over `$A$1:$A$3`, and a hyperlink on `B2`.
const FRAME: &str = r#"<mergeCells count="2"><mergeCell ref="A5:C5"/><mergeCell ref="B7:B8"/></mergeCells><dataValidations count="1"><dataValidation type="list" sqref="C2:C9"><formula1>$A$1:$A$3</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="B2" display="x"/></hyperlinks>"#;

fn package() -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let types = "application/vnd.openxmlformats-officedocument.spreadsheetml";
    let mut rows = String::new();
    for row in 1..=9 {
        write!(
            rows,
            "<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c></row>"
        )?;
    }
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Types \
                 xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default \
                 Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.\
                 relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>\
                 <Override PartName=\"/xl/workbook.xml\" ContentType=\"{types}.sheet.main+xml\"/>\
                 <Override PartName=\"/xl/worksheets/sheet1.xml\" \
                 ContentType=\"{types}.worksheet+xml\"/></Types>"
            ),
        ),
        (
            "_rels/.rels",
            format!(
                "<Relationships xmlns=\"{PACKAGE_RELATIONSHIPS}\"><Relationship Id=\"rId1\" \
                 Type=\"{RELATIONSHIPS}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"
            ),
        ),
        (
            "xl/workbook.xml",
            format!(
                "<workbook xmlns=\"{MAIN}\" xmlns:r=\"{RELATIONSHIPS}\"><sheets><sheet name=\"S1\" \
                 sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                "<Relationships xmlns=\"{PACKAGE_RELATIONSHIPS}\"><Relationship Id=\"rId1\" \
                 Type=\"{RELATIONSHIPS}/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>"
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet xmlns=\"{MAIN}\" \
                 xmlns:r=\"{RELATIONSHIPS}\"><sheetData>{rows}</sheetData>{FRAME}</worksheet>"
            ),
        ),
    ];
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, text) in parts {
        writer.start_file(name, zip::write::SimpleFileOptions::default())?;
        writer.write_all(text.as_bytes())?;
    }
    Ok(writer.finish()?.into_inner())
}

/// The elements of the sheet that hold references, as the package written after `operation` has them.
fn frame_after(operation: &Operation) -> Result<String, Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_xlsx::read(Cursor::new(package()?))?;
    apply(&mut workbook, operation)?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let mut archive = zip::ZipArchive::new(Cursor::new(written.into_inner()))?;
    let mut text = String::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")?
        .read_to_string(&mut text)?;
    let start = text.find("<mergeCells").ok_or("no merged cells")?;
    let end = text.find("</hyperlinks>").ok_or("no hyperlinks")? + "</hyperlinks>".len();
    Ok(text[start..end].to_owned())
}

#[test]
fn a_deletion_moves_and_shrinks_what_the_sheet_holds_by_reference() -> TestResult {
    assert_eq!(
        frame_after(&ops::delete_rows("S1", 0..1))?,
        FRAME
            .replace("A5:C5", "A4:C4")
            .replace("B7:B8", "B6:B7")
            .replace("C2:C9", "C1:C8")
            .replace("$A$1:$A$3", "$A$1:$A$2")
            .replace("ref=\"B2\"", "ref=\"B1\"")
    );
    Ok(())
}

#[test]
fn a_deletion_of_the_lines_of_a_merged_area_takes_it_away() -> TestResult {
    let text = frame_after(&ops::delete_rows("S1", 6..8))?;
    assert!(text.starts_with("<mergeCells count=\"1\"><mergeCell ref=\"A5:C5\"/></mergeCells>"));
    Ok(())
}

#[test]
fn an_insertion_moves_what_is_after_it_and_grows_what_it_cuts() -> TestResult {
    assert_eq!(
        frame_after(&ops::insert_rows("S1", 4..5))?,
        FRAME
            .replace("A5:C5", "A6:C6")
            .replace("B7:B8", "B8:B9")
            .replace("C2:C9", "C2:C10")
    );
    Ok(())
}
