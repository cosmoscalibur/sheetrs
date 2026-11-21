//! The sheets of a package that was read and then changed: added, copied and moved sheets are
//! written with a part of their own, and what the package says about the position of a sheet
//! follows the sheet.

use std::collections::BTreeMap;
use std::error::Error as StdError;
use std::io::{Cursor, Read, Write};

use sheetrs_core::{Cell, CellPos, LineAttrs, Size, Value, Workbook};
use zip::write::{SimpleFileOptions, ZipWriter};
use zip::{CompressionMethod, ZipArchive};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn package(parts: &[(&str, String)]) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    for (name, content) in parts {
        writer.start_file(*name, options)?;
        writer.write_all(content.as_bytes())?;
    }
    Ok(writer.finish()?)
}

fn entries(bytes: Vec<u8>) -> Result<BTreeMap<String, String>, Box<dyn StdError>> {
    let mut archive = ZipArchive::new(Cursor::new(bytes))?;
    let mut found = BTreeMap::new();
    for index in 0..archive.len() {
        let mut file = archive.by_index(index)?;
        let mut text = String::new();
        file.read_to_string(&mut text)?;
        found.insert(file.name()?.into_owned(), text);
    }
    Ok(found)
}

/// A package of two sheets, the second of which is the active one and has an automatic filter.
fn two_sheets() -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    two_sheets_with(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="x/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
    )
}

/// The package of `two_sheets` with `relationships` as the relationships of the workbook part.
fn two_sheets_with(relationships: &str) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let sheet = |value: u32| {
        format!(
            r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1" ht="20" customHeight="1" hidden="1" x14ac:dyDescent="0.25"><c r="A1"><v>{value}</v></c></row></sheetData></worksheet>"#
        )
    };
    package(&[
        ("[Content_Types].xml", "<Types><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"w\"/><Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"w\"/></Types>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><bookViews><workbookView activeTab="1"/></bookViews><sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="5" r:id="rId2"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">S2!$A$1:$A$2</definedName></definedNames></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships.to_owned(),
        ),
        ("xl/styles.xml", "<styleSheet/>".to_owned()),
        ("xl/worksheets/sheet1.xml", sheet(1)),
        ("xl/worksheets/sheet2.xml", sheet(2)),
        ("xl/worksheets/_rels/sheet1.xml.rels", "<Relationships><Relationship Id=\"rId1\" Target=\"../x.xml\"/></Relationships>".to_owned()),
    ])
}

fn written(workbook: &Workbook) -> Result<BTreeMap<String, String>, Box<dyn StdError>> {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut bytes)?;
    entries(bytes.into_inner())
}

#[test]
fn an_added_sheet_gets_a_part_a_relationship_a_content_type_and_an_entry()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.add_sheet("N", 1);
    let parts = written(&workbook)?;
    let book = &parts["xl/workbook.xml"];
    assert!(
        book.contains(
            r#"<sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="N" sheetId="6" r:id="rId3"/><sheet name="S2" sheetId="5" r:id="rId2"/></sheets>"#
        ),
        "{book}"
    );
    assert!(parts["xl/_rels/workbook.xml.rels"].contains(
        r#"<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/></Relationships>"#
    ));
    assert!(parts["[Content_Types].xml"].contains(
        r#"<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#
    ));
    assert!(parts.contains_key("xl/worksheets/sheet3.xml"));
    let again = sheetrs_xlsx::read(Cursor::new({
        let mut bytes = Cursor::new(Vec::new());
        sheetrs_xlsx::write(&workbook, &mut bytes)?;
        bytes.into_inner()
    }))?;
    let names: Vec<_> = again.sheets().map(|view| view.name().to_owned()).collect();
    assert_eq!(names, ["S1", "N", "S2"]);
    Ok(())
}

#[test]
fn a_copy_keeps_the_cells_and_the_attributes_of_the_rows_of_its_sheet()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.duplicate_sheet(0, "C", 2)?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    let again = sheetrs_xlsx::read(Cursor::new(bytes.into_inner()))?;
    let copy = again.sheet("C").ok_or("no copy")?;
    assert_eq!(
        copy.get(CellPos { row: 0, col: 0 })
            .map(|cell| cell.to_cell().value),
        Some(Value::Number(1.0))
    );
    let rows: Vec<_> = copy
        .row_attrs()
        .map(|(first, _, attrs)| (first, attrs.hidden))
        .collect();
    assert_eq!(rows, [(0, true)]);
    Ok(())
}

#[test]
fn the_names_and_the_active_tab_follow_their_sheet_when_sheets_move_or_are_added()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.move_sheet(1, 0)?;
    let parts = written(&workbook)?;
    let book = &parts["xl/workbook.xml"];
    assert!(book.contains(r#"<workbookView activeTab="0"/>"#), "{book}");
    assert!(book.contains(r#"localSheetId="0""#), "{book}");
    workbook.add_sheet("N", 0);
    let parts = written(&workbook)?;
    let book = &parts["xl/workbook.xml"];
    assert!(book.contains(r#"<workbookView activeTab="1"/>"#), "{book}");
    assert!(book.contains(r#"localSheetId="1""#), "{book}");
    Ok(())
}

#[test]
fn the_attributes_of_rows_and_columns_are_written_whatever_the_package()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        },
    )?;
    builder.set_row_attrs(
        2,
        &LineAttrs {
            hidden: true,
            size: Some(Size::Points(30.0)),
            custom: true,
            extra: "s=\"3\"".to_owned(),
        },
    );
    builder.set_column_attrs(
        1,
        2,
        &LineAttrs {
            hidden: true,
            size: Some(Size::Characters(12.5)),
            custom: true,
            extra: "style=\"3\"".to_owned(),
        },
    );
    builder.finish();
    let parts = written(&workbook)?;
    let sheet = &parts["xl/worksheets/sheet1.xml"];
    assert!(
        sheet.contains(r#"<cols><col min="2" max="3" width="12.5" hidden="1" customWidth="1"/></cols><sheetData>"#),
        "{sheet}"
    );
    assert!(
        sheet.contains(r#"<row r="3" ht="30" customHeight="1" hidden="1"></row>"#),
        "{sheet}"
    );
    Ok(())
}

#[test]
fn the_columns_of_a_part_are_read_and_written_with_their_other_attributes()
-> Result<(), Box<dyn StdError>> {
    let cols = r#"<sheetFormatPr defaultColWidth="11"/><cols><col min="1" max="4" width="20" customWidth="1" style="2"/><col min="9" max="9" width="5"/><col min="0" max="2"/></cols>"#;
    let part = format!(
        r#"<worksheet xmlns="{MAIN}">{cols}<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
    );
    let source = package(&[
        ("[Content_Types].xml", "<Types/>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        (
            "xl/workbook.xml",
            format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#.to_owned(),
        ),
        ("xl/worksheets/sheet1.xml", part),
    ])?;
    let mut workbook = sheetrs_xlsx::read(source)?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let columns: Vec<_> = view
        .column_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.size, attrs.custom, attrs.extra.clone()))
        .collect();
    assert_eq!(
        columns,
        [
            (
                0,
                3,
                Some(Size::Characters(20.0)),
                true,
                "style=\"2\"".to_owned()
            ),
            (8, 8, Some(Size::Characters(5.0)), false, String::new()),
        ],
        "an element that is not a span of columns of the sheet is dropped"
    );
    // A hidden column with no width of its own takes the default width of the part.
    workbook.replace_column_attrs(
        0,
        10,
        10,
        &LineAttrs {
            hidden: true,
            ..LineAttrs::default()
        },
    )?;
    let sheet = &written(&workbook)?["xl/worksheets/sheet1.xml"].clone();
    assert!(
        sheet.contains(
            r#"<sheetFormatPr defaultColWidth="11"/><cols><col min="1" max="4" width="20" style="2" customWidth="1"/><col min="9" max="9" width="5"/><col min="11" max="11" width="11" hidden="1"/></cols><sheetData>"#
        ),
        "{sheet}"
    );
    Ok(())
}

#[test]
fn a_sheet_added_after_one_was_deleted_does_not_take_over_its_part() -> Result<(), Box<dyn StdError>>
{
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.remove_sheet(0)?;
    workbook.add_sheet("N", 1);
    let parts = written(&workbook)?;
    assert!(parts.contains_key("xl/worksheets/sheet3.xml"));
    assert!(!parts.contains_key("xl/worksheets/_rels/sheet1.xml.rels"));
    let types = &parts["[Content_Types].xml"];
    assert_eq!(types.matches("sheet1.xml").count(), 0, "{types}");
    assert_eq!(types.matches("sheet3.xml").count(), 1, "{types}");
    assert_eq!(types.matches("sheet2.xml").count(), 1, "{types}");
    let rels = &parts["xl/_rels/workbook.xml.rels"];
    assert!(!rels.contains("sheet1.xml"), "{rels}");
    assert!(rels.contains("sheet3.xml"), "{rels}");
    let again = sheetrs_xlsx::read(Cursor::new({
        let mut bytes = Cursor::new(Vec::new());
        sheetrs_xlsx::write(&workbook, &mut bytes)?;
        bytes.into_inner()
    }))?;
    let names: Vec<_> = again.sheets().map(|view| view.name().to_owned()).collect();
    assert_eq!(names, ["S2", "N"]);
    Ok(())
}

#[test]
fn the_names_and_the_active_tab_of_a_deleted_sheet_do_not_pass_to_another()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.remove_sheet(1)?;
    let parts = written(&workbook)?;
    let book = &parts["xl/workbook.xml"];
    assert!(!book.contains("_FilterDatabase"), "{book}");
    assert!(book.contains(r#"<workbookView activeTab="0"/>"#), "{book}");
    Ok(())
}

#[test]
fn a_negative_zero_width_is_the_same_as_zero() -> Result<(), Box<dyn StdError>> {
    let part = format!(
        r#"<worksheet xmlns="{MAIN}"><cols><col min="1" max="1" width="-0" hidden="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
    );
    let source = package(&[
        ("[Content_Types].xml", "<Types/>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        (
            "xl/workbook.xml",
            format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#.to_owned(),
        ),
        ("xl/worksheets/sheet1.xml", part),
    ])?;
    let workbook = sheetrs_xlsx::read(source)?;
    let sheet = &written(&workbook)?["xl/worksheets/sheet1.xml"].clone();
    assert!(
        sheet.contains(r#"<col min="1" max="1" width="0" hidden="1"/>"#),
        "{sheet}"
    );
    Ok(())
}

#[test]
fn the_relationship_of_a_deleted_sheet_goes_whatever_its_target_and_attributes_look_like()
-> Result<(), Box<dyn StdError>> {
    let relationships = concat!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        r#"<Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/>"#,
        r#"<Relationship Target="/xl/worksheets/sheet2.xml" Type="x/worksheet" Id="rId2"></Relationship>"#,
        r#"</Relationships>"#
    );
    let mut workbook = sheetrs_xlsx::read(two_sheets_with(relationships)?)?;
    workbook.remove_sheet(1)?;
    let parts = written(&workbook)?;
    let rels = &parts["xl/_rels/workbook.xml.rels"];
    assert!(!rels.contains("sheet2.xml"), "{rels}");
    assert!(rels.contains("sheet1.xml"), "{rels}");
    assert!(!parts["[Content_Types].xml"].contains("sheet2.xml"));
    Ok(())
}

#[test]
fn where_columns_overlap_the_first_element_that_has_attributes_keeps_them()
-> Result<(), Box<dyn StdError>> {
    let part = format!(
        r#"<worksheet xmlns="{MAIN}"><cols><col min="1" max="2" customWidth="1"/><col min="2" max="3" width="7"/><col min="3" max="4" width="9"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
    );
    let source = package(&[
        ("[Content_Types].xml", "<Types/>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        (
            "xl/workbook.xml",
            format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#.to_owned(),
        ),
        ("xl/worksheets/sheet1.xml", part),
    ])?;
    let workbook = sheetrs_xlsx::read(source)?;
    let columns: Vec<_> = workbook
        .sheet("S1")
        .ok_or("no sheet")?
        .column_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.size))
        .collect();
    assert_eq!(
        columns,
        [
            (1, 2, Some(Size::Characters(7.0))),
            (3, 3, Some(Size::Characters(9.0)))
        ]
    );
    Ok(())
}
