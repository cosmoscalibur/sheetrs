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
        base_sheet: 0,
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

/// An ODS package whose rules are of every form that a `cfRule` says in its own way, with a style
/// that extends another, and rules that XLSX cannot say.
fn styled_package() -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let styles = r##"<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><office:styles><style:style style:name="Default" style:family="table-cell"><style:text-properties fo:color="#112233"/></style:style><number:number-style style:name="N1"><number:number number:decimal-places="3" number:min-decimal-places="3" number:min-integer-digits="1"/></number:number-style><style:style style:name="Base" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N1"><style:table-cell-properties fo:background-color="#ffc7ce"/></style:style><style:style style:name="My_20_rule" style:display-name="My rule" style:family="table-cell" style:parent-style-name="Base"/></office:styles></office:document-styles>"##;
    let content = r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"><office:body><office:spreadsheet><table:table table:name="S 1"><table:table-row><table:table-cell/></table:table-row><calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="'S 1'.B1:'S 1'.B5"><calcext:condition calcext:apply-style-name="My rule" calcext:value="begins-with(&quot;a&quot;)"/><calcext:condition calcext:apply-style-name="Default" calcext:value="not-contains-text([.$A$1])"/><calcext:condition calcext:apply-style-name="Default" calcext:value="below-equal-average"/><calcext:condition calcext:apply-style-name="Default" calcext:value="bottom-percent(10)"/><calcext:condition calcext:apply-style-name="Default" calcext:value="is-error"/><calcext:condition calcext:apply-style-name="Default" calcext:value=""/><calcext:date-is calcext:style="Default" calcext:date="this-year"/><calcext:icon-set calcext:icon-set-type="3Stars"><calcext:formatting-entry calcext:value="0" calcext:type="percent"/></calcext:icon-set></calcext:conditional-format></calcext:conditional-formats></table:table></office:spreadsheet></office:body></office:document-content>"#;
    let mut package = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    package.start_file("styles.xml", options)?;
    package.write_all(styles.as_bytes())?;
    package.start_file("content.xml", options)?;
    package.write_all(content.as_bytes())?;
    Ok(package.finish()?)
}

/// The forms of rules and of `dxfs` that `LibreOffice` writes.
#[test]
fn the_conditional_formats_of_an_ods_workbook_are_written_as_xlsx_rules()
-> Result<(), Box<dyn StdError>> {
    let read = sheetrs_ods::read(styled_package()?)?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&read, &mut bytes)?;
    let mut package = zip::ZipArchive::new(&mut bytes)?;
    let mut part = |name: &str| -> Result<String, Box<dyn StdError>> {
        let mut text = String::new();
        package.by_name(name)?.read_to_string(&mut text)?;
        Ok(text)
    };
    let sheet = part("xl/worksheets/sheet1.xml")?;
    assert!(
        sheet.contains(concat!(
            r#"<conditionalFormatting sqref="B1:B5">"#,
            r#"<cfRule type="beginsWith" priority="1" operator="beginsWith" text="a" dxfId="0"><formula>LEFT(B1,LEN(&quot;a&quot;))=&quot;a&quot;</formula></cfRule>"#,
            r#"<cfRule type="notContainsText" priority="2" operator="notContains" text=""><formula>ISERROR(SEARCH(&quot;&quot;,B1))</formula></cfRule>"#,
            r#"<cfRule type="aboveAverage" priority="3" aboveAverage="0" equalAverage="1"></cfRule>"#,
            r#"<cfRule type="top10" priority="4" rank="10" bottom="1" percent="1"></cfRule>"#,
            r#"<cfRule type="containsErrors" priority="5"><formula>ISERROR(B1)</formula></cfRule>"#,
            r#"<cfRule type="cellIs" priority="6" operator="equal"><formula>0</formula></cfRule>"#,
            r"</conditionalFormatting>",
        )),
        "{sheet}"
    );
    let styles = part("xl/styles.xml")?;
    assert!(
        styles.contains(concat!(
            r#"<dxfs count="1"><dxf><font><color rgb="FF112233"/></font>"#,
            r#"<numFmt numFmtId="164" formatCode="0.000"/>"#,
            r#"<fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>"#,
        )),
        "{styles}"
    );
    Ok(())
}

/// A condition written `[.B4]` from `B4` over `A1:A5` and `C1:C5` is `[.A1]` from their first
/// cell, `A1`: each cell reads the one as far from it.
#[test]
fn a_condition_written_from_another_cell_is_read_from_the_first_of_its_areas()
-> Result<(), Box<dyn StdError>> {
    let content = CONTENT.replace(
        r#"calcext:value="formula-is([.A1]&gt;[.$B$1])" calcext:base-cell-address="'S 1'.A1""#,
        r#"calcext:value="formula-is([.B4]&gt;[.$B$1])" calcext:base-cell-address="'S 1'.B4""#,
    );
    let read = sheetrs_ods::read(package(&content)?)?;
    let formula = match &formats(&read)[0][1] {
        ConditionalEntry::Condition { first, .. } => first.clone(),
        other => return Err(format!("{other:?}").into()),
    };
    assert_eq!(formula, "[.A1]>[.$B$1]");
    Ok(())
}
