mod parts;
pub use parts::*;

use std::error::Error as StdError;
use std::io::Cursor;

/// A one-sheet package with an optional shared strings part and extra children for the
/// `<workbook>` element (such as `<workbookPr date1904="1"/>`).
pub fn single_sheet_package_with(
    rows: &str,
    shared_strings: Option<&str>,
    workbook_properties: &str,
) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    package_of_one_sheet(rows, shared_strings, workbook_properties, None, "")
}

/// A package of one sheet that names `application`, when given, as the program that saved it, and
/// holds `after_sheets` in its workbook part after the sheets.
pub fn package_of_one_sheet(
    rows: &str,
    shared_strings: Option<&str>,
    workbook_properties: &str,
    application: Option<&str>,
    after_sheets: &str,
) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut workbook_relationships = format!(
        r#"<Relationship Id="rId1" Type="{REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>"#
    );
    let mut content_types = String::from(
        r#"<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
    );
    let mut parts = vec![
        (
            "xl/workbook.xml",
            workbook_xml(
                r#"<sheet name="S1" sheetId="1" r:id="rId1"/>"#,
                workbook_properties,
            )
            .replace("</workbook>", &format!("{after_sheets}</workbook>")),
        ),
        ("xl/worksheets/sheet1.xml", worksheet_xml(rows)),
    ];
    if let Some(strings) = shared_strings {
        workbook_relationships = format!(
            r#"{workbook_relationships}<Relationship Id="rId2" Type="{REL_NS}/sharedStrings" Target="sharedStrings.xml"/>"#
        );
        content_types.push_str(
            r#"<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>"#,
        );
        parts.push((
            "xl/sharedStrings.xml",
            format!(r#"<sst xmlns="{MAIN_NS}">{strings}</sst>"#),
        ));
    }
    parts.push((
        "xl/_rels/workbook.xml.rels",
        rels_xml(&workbook_relationships),
    ));
    if let Some(name) = application {
        content_types.push_str(
            r#"<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>"#,
        );
        parts.push((
            "docProps/app.xml",
            format!(
                r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>{name}</Application></Properties>"#
            ),
        ));
    }
    // The two package-level parts make the file loadable by other consumers.
    parts.push((
        "[Content_Types].xml",
        format!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{content_types}</Types>"#
        ),
    ));
    parts.push((
        "_rels/.rels",
        rels_xml(&format!(
            r#"<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="xl/workbook.xml"/>{}"#,
            if application.is_some() {
                format!(
                    r#"<Relationship Id="rId2" Type="{REL_NS}/extended-properties" Target="docProps/app.xml"/>"#
                )
            } else {
                String::new()
            }
        )),
    ));
    package(&parts)
}
