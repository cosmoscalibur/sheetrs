//! The conditional formats that the ODS writer writes.

use std::error::Error as StdError;
use std::io::{Cursor, Read as _, Write as _};

use sheetrs_core::{ConditionalEntry, Workbook};

const CONTENT: &str = r##"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"><office:body><office:spreadsheet><table:table table:name="S 1"><table:table-row><table:table-cell/></table:table-row><calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="'S 1'.A1:'S 1'.A5 'S 1'.C1:'S 1'.C5"><calcext:condition calcext:apply-style-name="ConditionalStyle_1" calcext:value="between(1,3)" calcext:base-cell-address="'S 1'.A1"/><calcext:condition calcext:apply-style-name="Good" calcext:value="formula-is([.A1]&gt;[.$B$1])" calcext:base-cell-address="'S 1'.A1"/><calcext:date-is calcext:style="Bad" calcext:date="last-week"/></calcext:conditional-format><calcext:conditional-format calcext:target-range-address="'S 1'.B1:'S 1'.B5"><calcext:color-scale><calcext:color-scale-entry calcext:value="0" calcext:type="minimum" calcext:color="#f8696b"/><calcext:color-scale-entry calcext:value="=[.$D$1]" calcext:type="formula" calcext:color="#63be7b"/></calcext:color-scale><calcext:data-bar calcext:positive-color="#638ec6"><calcext:formatting-entry calcext:value="0" calcext:type="auto-minimum"/><calcext:formatting-entry calcext:value="0" calcext:type="auto-maximum"/></calcext:data-bar><calcext:icon-set calcext:icon-set-type="3Arrows"><calcext:formatting-entry calcext:show-value="false" calcext:value="0" calcext:type="percent"/><calcext:formatting-entry calcext:value="33" calcext:type="percent"/><calcext:formatting-entry calcext:value="7" calcext:greater_equal="false" calcext:type="number"/></calcext:icon-set></calcext:conditional-format></calcext:conditional-formats></table:table></office:spreadsheet></office:body></office:document-content>"##;

fn package(content: &str) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut package = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    package.start_file("mimetype", options)?;
    package.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    package.start_file("content.xml", options)?;
    package.write_all(content.as_bytes())?;
    Ok(package.finish()?)
}

fn formats(workbook: &Workbook) -> Vec<Vec<ConditionalEntry>> {
    workbook
        .sheets()
        .flat_map(|sheet| sheet.conditional_formats())
        .map(|format| format.entries.clone())
        .collect()
}

/// A workbook with a change, whose `content.xml` the writer makes again.
#[test]
fn the_conditional_formats_of_a_changed_workbook_are_written_and_read_back()
-> Result<(), Box<dyn StdError>> {
    let mut read = sheetrs_ods::read(package(CONTENT)?)?;
    let written = formats(&read);
    read.define_name_replacing(sheetrs_core::NamedExpression {
        name: "added".to_owned(),
        scope: None,
        expression: "1".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        hidden: false,
    });
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&read, &mut bytes)?;
    let mut content = String::new();
    zip::ZipArchive::new(&mut bytes)?
        .by_name("content.xml")?
        .read_to_string(&mut content)?;
    assert_ne!(content, CONTENT);
    for kept in [
        r#"calcext:value="=[.$D$1]" calcext:type="formula""#,
        r#"calcext:type="auto-minimum""#,
        r#"calcext:type="auto-maximum""#,
    ] {
        assert!(content.contains(kept), "{kept}: {content}");
    }
    bytes.set_position(0);
    assert_eq!(formats(&sheetrs_ods::read(bytes)?), written);
    Ok(())
}

/// What `LibreOffice` writes for the same rules of an XLSX file.
#[test]
fn the_rules_of_an_xlsx_workbook_are_written_with_their_styles() -> Result<(), Box<dyn StdError>> {
    let mut xlsx = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    for (name, text) in [
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S 1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><conditionalFormatting sqref="D3:D5 B5:B9"><cfRule type="expression" dxfId="0" priority="1"><formula>A3&gt;$A$1</formula></cfRule><cfRule type="timePeriod" dxfId="0" priority="2" timePeriod="last7Days"/><cfRule type="cellIs" operator="lessThan" priority="3"><formula>0</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="G1:G9"><cfRule type="iconSet" priority="4"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="num" val="$A$3"/><cfvo type="num" val="5"/></iconSet></cfRule></conditionalFormatting></worksheet>"#,
        ),
    ] {
        xlsx.start_file(name, options)?;
        xlsx.write_all(text.as_bytes())?;
    }
    let read = sheetrs_xlsx::read(xlsx.finish()?)?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&read, &mut bytes)?;
    let mut package = zip::ZipArchive::new(&mut bytes)?;
    let mut part = |name: &str| -> Result<String, Box<dyn StdError>> {
        let mut text = String::new();
        package.by_name(name)?.read_to_string(&mut text)?;
        Ok(text)
    };
    let content = part("content.xml")?;
    assert!(
        content.contains(concat!(
            r#"<calcext:conditional-format calcext:target-range-address="'S 1'.D3:'S 1'.D5 'S 1'.B5:'S 1'.B9">"#,
            r#"<calcext:condition calcext:apply-style-name="ConditionalStyle_1" calcext:value="formula-is([.A3]&gt;[.$A$1])" calcext:base-cell-address="'S 1'.B5"/>"#,
            r#"<calcext:date-is calcext:style="ConditionalStyle_1" calcext:date="last-7-days"/>"#,
            r#"<calcext:condition calcext:apply-style-name="Default" calcext:value="&lt;0" calcext:base-cell-address="'S 1'.B5"/>"#,
        )),
        "{content}"
    );
    assert!(
        content.contains(r#"calcext:value="=[.$A$3]" calcext:type="formula""#),
        "{content}"
    );
    let styles = part("styles.xml")?;
    assert!(
        styles.contains(r##"<style:style style:name="ConditionalStyle_5f_1" style:display-name="ConditionalStyle_1" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#ffc7ce"/><style:text-properties fo:color="#9c0006"/></style:style>"##),
        "{styles}"
    );
    assert!(part("META-INF/manifest.xml")?.contains("styles.xml"));
    Ok(())
}
