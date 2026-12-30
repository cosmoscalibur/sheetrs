//! The sheets of a package that was read and then changed: added, copied and moved sheets are
//! written with a part of their own, and what the package says about the position of a sheet
//! follows the sheet.

use std::collections::BTreeMap;
use std::error::Error as StdError;
use std::fmt::Write as _;
use std::io::{Cursor, Read, Write};

use sheetrs_core::{Cell, CellPos, LineAttrs, LineVisibility, Size, Value, Workbook};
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

/// The package of `parts` with a styles part of Calibri 11 that its workbook names, so that the widths of the
/// elements `<col>` count in digits of that font.
fn package_with_styles(parts: &[(&str, String)]) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut styled: Vec<(&str, String)> = parts
        .iter()
        .map(|(name, content)| {
            let content = if *name == "xl/_rels/workbook.xml.rels" {
                content.replace(
                    "</Relationships>",
                    r#"<Relationship Id="rId9" Type="x/styles" Target="styles.xml"/></Relationships>"#,
                )
            } else {
                content.clone()
            };
            (*name, content)
        })
        .collect();
    styled.push((
        "xl/styles.xml",
        format!(r#"<styleSheet xmlns="{MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts></styleSheet>"#),
    ));
    package(&styled)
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
        // The second sheet has an automatic filter, whose range the package names.
        let filter = if value == 2 {
            r#"<autoFilter ref="A1:A2"/>"#
        } else {
            ""
        };
        format!(
            r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1" ht="20" customHeight="1" hidden="1" x14ac:dyDescent="0.25"><c r="A1"><v>{value}</v></c></row></sheetData>{filter}</worksheet>"#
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

/// The workbook of `two_sheets` with the sheet `N` added in the second place, written.
fn two_sheets_with_an_added_one() -> Result<(Workbook, BTreeMap<String, String>), Box<dyn StdError>>
{
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.add_sheet("N", 1);
    let parts = written(&workbook)?;
    Ok((workbook, parts))
}

#[test]
fn an_added_sheet_is_listed_in_its_place_with_a_new_sheet_id() -> Result<(), Box<dyn StdError>> {
    let (_, parts) = two_sheets_with_an_added_one()?;
    let book = &parts["xl/workbook.xml"];
    assert!(
        book.contains(
            r#"<sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="N" sheetId="6" r:id="rId3"/><sheet name="S2" sheetId="5" r:id="rId2"/></sheets>"#
        ),
        "{book}"
    );
    Ok(())
}

/// `N` is the second and `S2` moves to the third part.
#[test]
fn the_relationship_of_a_sheet_that_moves_names_its_new_part() -> Result<(), Box<dyn StdError>> {
    let (_, parts) = two_sheets_with_an_added_one()?;
    let rels = &parts["xl/_rels/workbook.xml.rels"];
    assert!(
        rels.contains(r#"Id="rId2" Type="x/worksheet" Target="worksheets/sheet3.xml""#),
        "{rels}"
    );
    Ok(())
}

#[test]
fn the_relationship_of_an_added_sheet_names_the_part_of_its_place() -> Result<(), Box<dyn StdError>>
{
    let (_, parts) = two_sheets_with_an_added_one()?;
    let rels = &parts["xl/_rels/workbook.xml.rels"];
    assert!(rels.contains(
        r#"<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#
    ));
    Ok(())
}

#[test]
fn the_content_type_of_a_sheet_that_moves_names_its_new_part() -> Result<(), Box<dyn StdError>> {
    let (_, parts) = two_sheets_with_an_added_one()?;
    let types = &parts["[Content_Types].xml"];
    assert!(
        types.contains(r#"<Override PartName="/xl/worksheets/sheet3.xml" ContentType="w"/>"#),
        "{types}"
    );
    Ok(())
}

#[test]
fn the_content_type_of_an_added_sheet_names_the_part_of_its_place() -> Result<(), Box<dyn StdError>>
{
    let (_, parts) = two_sheets_with_an_added_one()?;
    let types = &parts["[Content_Types].xml"];
    assert!(types.contains(
        r#"<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#
    ));
    Ok(())
}

#[test]
fn an_added_sheet_has_no_values() -> Result<(), Box<dyn StdError>> {
    let (_, parts) = two_sheets_with_an_added_one()?;
    assert_eq!(parts["xl/worksheets/sheet2.xml"].matches("<v>").count(), 0);
    Ok(())
}

#[test]
fn the_sheet_that_moves_keeps_its_parts() -> Result<(), Box<dyn StdError>> {
    let (_, parts) = two_sheets_with_an_added_one()?;
    assert!(parts["xl/worksheets/sheet3.xml"].contains("<v>2</v>"));
    assert!(parts["xl/worksheets/_rels/sheet1.xml.rels"].contains("../x.xml"));
    Ok(())
}

#[test]
fn an_added_sheet_is_read_back_in_its_place() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = two_sheets_with_an_added_one()?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    let again = sheetrs_xlsx::read(Cursor::new(bytes.into_inner()))?;
    let names: Vec<_> = again.sheets().map(|view| view.name().to_owned()).collect();
    assert_eq!(names, ["S1", "N", "S2"]);
    Ok(())
}

#[test]
fn sheet_copy_keeps_cells() -> Result<(), Box<dyn StdError>> {
    let again = first_sheet_copied_and_read_again()?;
    let copy = again.sheet("C").ok_or("no copy")?;
    assert_eq!(
        copy.get(CellPos { row: 0, col: 0 })
            .map(|cell| cell.to_cell().value),
        Some(Value::Number(1.0))
    );
    Ok(())
}

/// The workbook of `two_sheets` with a copy of its first sheet, written and read again.
fn first_sheet_copied_and_read_again() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.duplicate_sheet(0, "C", 2)?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    Ok(sheetrs_xlsx::read(Cursor::new(bytes.into_inner()))?)
}

#[test]
fn sheet_copy_keeps_row_attributes() -> Result<(), Box<dyn StdError>> {
    let again = first_sheet_copied_and_read_again()?;
    let copy = again.sheet("C").ok_or("no copy")?;
    let rows: Vec<_> = copy
        .row_attrs()
        .map(|(first, _, attrs)| (first, attrs.visibility))
        .collect();
    assert_eq!(rows, [(0, LineVisibility::Hidden)]);
    Ok(())
}

#[test]
fn the_active_tab_follows_a_sheet_that_moves() -> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.move_sheet(1, 0)?;
    let parts = written(&workbook)?;
    let book = &parts["xl/workbook.xml"];
    assert!(book.contains(r#"<workbookView activeTab="0"/>"#), "{book}");
    Ok(())
}

#[test]
fn the_scope_of_a_name_follows_a_sheet_that_moves() -> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.move_sheet(1, 0)?;
    let parts = written(&workbook)?;
    let book = &parts["xl/workbook.xml"];
    assert!(book.contains(r#"localSheetId="0""#), "{book}");
    Ok(())
}

#[test]
fn the_active_tab_follows_a_sheet_that_has_one_added_before() -> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.move_sheet(1, 0)?;
    workbook.add_sheet("N", 0);
    let parts = written(&workbook)?;
    let book = &parts["xl/workbook.xml"];
    assert!(book.contains(r#"<workbookView activeTab="1"/>"#), "{book}");
    Ok(())
}

#[test]
fn the_scope_of_a_name_follows_a_sheet_that_has_one_added_before() -> Result<(), Box<dyn StdError>>
{
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.move_sheet(1, 0)?;
    workbook.add_sheet("N", 0);
    let parts = written(&workbook)?;
    let book = &parts["xl/workbook.xml"];
    assert!(book.contains(r#"localSheetId="1""#), "{book}");
    Ok(())
}

/// The part of the sheet that a new workbook with the cell `A1`, a row with attributes and a column
/// with attributes is written as.
fn sheet_part_with_line_attributes() -> Result<String, Box<dyn StdError>> {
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
            visibility: LineVisibility::Hidden,
            size: Some(Size::Points(30.0)),
            custom: true,
            style: None,
            extra: "x=\"3\"".to_owned(),
        },
    );
    builder.set_column_attrs(
        1,
        2,
        &LineAttrs {
            visibility: LineVisibility::Hidden,
            size: Some(Size::Characters(12.5)),
            custom: true,
            style: None,
            extra: "x=\"3\"".to_owned(),
        },
    );
    builder.finish();
    Ok(written(&workbook)?["xl/worksheets/sheet1.xml"].clone())
}

#[test]
fn column_attributes_are_written_to_any_package() -> Result<(), Box<dyn StdError>> {
    let sheet = sheet_part_with_line_attributes()?;
    assert!(
        sheet.contains(r#"<cols><col min="2" max="3" width="12.5" hidden="1" customWidth="1"/></cols><sheetData>"#),
        "{sheet}"
    );
    Ok(())
}

#[test]
fn row_attributes_are_written_to_any_package() -> Result<(), Box<dyn StdError>> {
    let sheet = sheet_part_with_line_attributes()?;
    assert!(
        sheet.contains(r#"<row r="3" ht="30" customHeight="1" hidden="1"></row>"#),
        "{sheet}"
    );
    Ok(())
}

/// A package whose sheet has columns that carry other attributes, one span that is not valid and a
/// default width.
fn package_with_columns() -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let cols = r#"<sheetFormatPr defaultColWidth="11"/><cols><col min="1" max="4" width="20" customWidth="1" style="2"/><col min="9" max="9" width="5"/><col min="0" max="2"/></cols>"#;
    let part = format!(
        r#"<worksheet xmlns="{MAIN}">{cols}<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
    );
    package_with_styles(&[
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
    ])
}

#[test]
fn columns_are_read_with_their_attributes_and_an_element_that_is_not_a_span_is_dropped()
-> Result<(), Box<dyn StdError>> {
    let workbook = sheetrs_xlsx::read(package_with_columns()?)?;
    let view = workbook.sheet("S1").ok_or("no sheet")?;
    let columns: Vec<_> = view
        .column_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.size, attrs.custom, attrs.extra.clone()))
        .collect();
    assert_eq!(
        columns,
        [
            (0, 3, Some(Size::Characters(20.0)), true, String::new()),
            (8, 8, Some(Size::Characters(5.0)), false, String::new()),
        ],
        "an element that is not a span of columns of the sheet is dropped"
    );
    Ok(())
}

#[test]
fn columns_keep_other_attributes() -> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(package_with_columns()?)?;
    // A hidden column with no width of its own is written with the default width of the part, which
    // it has in the model.
    workbook.replace_column_attrs(
        0,
        10,
        10,
        &LineAttrs {
            visibility: LineVisibility::Hidden,
            ..LineAttrs::default()
        },
    )?;
    let sheet = &written(&workbook)?["xl/worksheets/sheet1.xml"].clone();
    assert!(
        sheet.contains(
            r#"<sheetFormatPr defaultColWidth="11"/><cols><col min="1" max="4" width="20" customWidth="1" style="2"/><col min="9" max="9" width="5"/><col min="11" max="11" width="11" hidden="1"/></cols><sheetData>"#
        ),
        "{sheet}"
    );
    Ok(())
}

#[test]
fn a_row_with_a_style_of_its_own_that_names_none_replaces_that_of_its_columns()
-> Result<(), Box<dyn StdError>> {
    let part = format!(
        r#"<worksheet xmlns="{MAIN}"><cols><col min="1" max="1" width="20" customWidth="1" style="1"/></cols><sheetData><row r="1" customFormat="1"/></sheetData></worksheet>"#
    );
    let workbook = sheetrs_xlsx::read(package(&[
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
    ])?)?;
    let sheet = &written(&workbook)?["xl/worksheets/sheet1.xml"].clone();
    assert!(
        sheet.contains(r#"<row r="1" s="0" customFormat="1">"#),
        "{sheet}"
    );
    Ok(())
}

/// A package of one sheet `S1` whose rows `hidden` (from one) are hidden and whose tail after the
/// cells is `tail`.
fn package_with_hidden_rows(
    hidden: &[u32],
    tail: &str,
) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let rows = (1..=12).fold(String::new(), |mut rows, row| {
        let hidden = if hidden.contains(&row) {
            r#" hidden="1""#
        } else {
            ""
        };
        let _ = write!(
            rows,
            r#"<row r="{row}"{hidden}><c r="A{row}"><v>{row}</v></c></row>"#
        );
        rows
    });
    package(&[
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
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData>{tail}</worksheet>"#),
        ),
    ])
}

/// The stretches of rows of `S1` with a visibility, as first row, last row and visibility.
type Stretches = Result<Vec<(u32, u32, LineVisibility)>, Box<dyn StdError>>;

fn visibilities(workbook: &Workbook) -> Stretches {
    Ok(workbook
        .sheet("S1")
        .ok_or("no sheet")?
        .row_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.visibility))
        .collect())
}

/// The filter covers the rows 2 to 8. The stretch of rows 7 to 10 starts inside them, so it is
/// filtered up to the row 8 where the filter ends; the row 1 is outside; the stretch of rows 3 and
/// 4 is inside.
fn filtered_package() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let filter = r#"<autoFilter ref="A2:B8"><filterColumn colId="0"/></autoFilter>"#;
    Ok(sheetrs_xlsx::read(package_with_hidden_rows(
        &[1, 3, 4, 7, 8, 9, 10],
        filter,
    )?)?)
}

const FILTERED_VISIBILITIES: [(u32, u32, LineVisibility); 4] = [
    (0, 0, LineVisibility::Hidden),
    (2, 3, LineVisibility::Filtered),
    (6, 7, LineVisibility::Filtered),
    (8, 9, LineVisibility::Hidden),
];

fn written_sheet_part(workbook: &sheetrs_core::Workbook) -> Result<String, Box<dyn StdError>> {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut bytes)?;
    let parts = entries(bytes.into_inner())?;
    Ok(parts["xl/worksheets/sheet1.xml"].clone())
}

fn written_and_read_again(
    workbook: &sheetrs_core::Workbook,
) -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut bytes)?;
    Ok(sheetrs_xlsx::read(Cursor::new(bytes.into_inner()))?)
}

#[test]
fn hidden_rows_inside_a_filter_are_read_as_filtered() -> Result<(), Box<dyn StdError>> {
    assert_eq!(visibilities(&filtered_package()?)?, FILTERED_VISIBILITIES);
    Ok(())
}

#[test]
fn the_autofilter_of_a_package_is_written_back() -> Result<(), Box<dyn StdError>> {
    let sheet = written_sheet_part(&filtered_package()?)?;
    assert!(sheet.contains(r#"<autoFilter ref="A2:B8">"#), "{sheet}");
    Ok(())
}

#[test]
fn filtered_rows_are_written_hidden() -> Result<(), Box<dyn StdError>> {
    let sheet = written_sheet_part(&filtered_package()?)?;
    assert_eq!(sheet.matches(r#" hidden="1""#).count(), 7, "{sheet}");
    Ok(())
}

#[test]
fn filtered_rows_are_read_again_as_they_were() -> Result<(), Box<dyn StdError>> {
    let reread = written_and_read_again(&filtered_package()?)?;
    assert_eq!(visibilities(&reread)?, FILTERED_VISIBILITIES);
    Ok(())
}

#[test]
fn a_filtered_row_that_is_shown_is_no_longer_hidden_in_the_file() -> Result<(), Box<dyn StdError>> {
    use LineVisibility::{Filtered, Hidden};
    let mut workbook = filtered_package()?;
    workbook.replace_row_attrs(0, 2, 2, &LineAttrs::default())?;
    let reread = written_and_read_again(&workbook)?;
    assert_eq!(
        visibilities(&reread)?,
        [
            (0, 0, Hidden),
            (3, 3, Filtered),
            (6, 7, Filtered),
            (8, 9, Hidden)
        ]
    );
    Ok(())
}

#[test]
fn hand_hidden_rows_without_automatic_filter() -> Result<(), Box<dyn StdError>> {
    let hidden = [3, 4];
    for tail in [
        "",
        r#"<tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#,
        r#"<extLst><ext><autoFilter ref="A1:B12"/></ext></extLst>"#,
        r#"<autoFilter ref="A9:B12"/>"#,
        r"<autoFilter/>",
    ] {
        let workbook = sheetrs_xlsx::read(package_with_hidden_rows(&hidden, tail)?)?;
        assert_eq!(
            visibilities(&workbook)?,
            [(2, 3, LineVisibility::Hidden)],
            "{tail}"
        );
    }
    Ok(())
}

/// The workbook of `two_sheets` without its first sheet and with the sheet `N` added in the second place, written.
fn two_sheets_without_the_first_and_with_an_added_one()
-> Result<(Workbook, BTreeMap<String, String>), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.remove_sheet(0)?;
    workbook.add_sheet("N", 1);
    let parts = written(&workbook)?;
    Ok((workbook, parts))
}

#[test]
fn the_sheets_take_the_parts_by_their_place_whichever_the_package_had()
-> Result<(), Box<dyn StdError>> {
    // `S2` takes the first part and `N` the second.
    let (_, parts) = two_sheets_without_the_first_and_with_an_added_one()?;
    assert!(parts["xl/worksheets/sheet1.xml"].contains("<v>2</v>"));
    assert!(parts.contains_key("xl/worksheets/sheet2.xml"));
    assert!(!parts.contains_key("xl/worksheets/sheet3.xml"));
    Ok(())
}

#[test]
fn the_relationships_of_a_sheet_that_is_gone_go_with_it() -> Result<(), Box<dyn StdError>> {
    let (_, parts) = two_sheets_without_the_first_and_with_an_added_one()?;
    assert!(!parts.contains_key("xl/worksheets/_rels/sheet1.xml.rels"));
    Ok(())
}

#[test]
fn the_content_types_list_one_part_for_each_sheet() -> Result<(), Box<dyn StdError>> {
    let (_, parts) = two_sheets_without_the_first_and_with_an_added_one()?;
    let types = &parts["[Content_Types].xml"];
    assert_eq!(types.matches("sheet1.xml").count(), 1, "{types}");
    assert_eq!(types.matches("sheet2.xml").count(), 1, "{types}");
    assert_eq!(types.matches("sheet3.xml").count(), 0, "{types}");
    Ok(())
}

#[test]
fn the_workbook_relationships_point_at_the_parts_by_place() -> Result<(), Box<dyn StdError>> {
    let (_, parts) = two_sheets_without_the_first_and_with_an_added_one()?;
    let rels = &parts["xl/_rels/workbook.xml.rels"];
    assert!(
        rels.contains(r#"Id="rId2" Type="x/worksheet" Target="worksheets/sheet1.xml""#),
        "{rels}"
    );
    assert!(!rels.contains("sheet3.xml"), "{rels}");
    Ok(())
}

#[test]
fn the_sheets_that_remain_are_read_back_in_their_place() -> Result<(), Box<dyn StdError>> {
    let (workbook, _) = two_sheets_without_the_first_and_with_an_added_one()?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    let again = sheetrs_xlsx::read(Cursor::new(bytes.into_inner()))?;
    let names: Vec<_> = again.sheets().map(|view| view.name().to_owned()).collect();
    assert_eq!(names, ["S2", "N"]);
    Ok(())
}

#[test]
fn deleted_sheet_names_stay_out() -> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.remove_sheet(1)?;
    let parts = written(&workbook)?;
    let book = &parts["xl/workbook.xml"];
    assert!(!book.contains("_FilterDatabase"), "{book}");
    Ok(())
}

#[test]
fn deleted_sheet_tab_stays() -> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.remove_sheet(1)?;
    let parts = written(&workbook)?;
    let book = &parts["xl/workbook.xml"];
    assert!(book.contains(r#"<workbookView activeTab="0"/>"#), "{book}");
    Ok(())
}

#[test]
fn negative_zero_width_equals_zero() -> Result<(), Box<dyn StdError>> {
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
fn deleted_sheet_relationship_goes_any_spelling() -> Result<(), Box<dyn StdError>> {
    let parts = written_without_the_second_sheet()?;
    let rels = &parts["xl/_rels/workbook.xml.rels"];
    assert!(!rels.contains("sheet2.xml"), "{rels}");
    assert!(rels.contains("sheet1.xml"), "{rels}");
    Ok(())
}

#[test]
fn deleted_sheet_content_type_goes_any_spelling() -> Result<(), Box<dyn StdError>> {
    let parts = written_without_the_second_sheet()?;
    assert!(!parts["[Content_Types].xml"].contains("sheet2.xml"));
    Ok(())
}

/// The parts written after the second sheet of a package whose relationships are spelled in two
/// ways is deleted.
fn written_without_the_second_sheet() -> Result<BTreeMap<String, String>, Box<dyn StdError>> {
    let relationships = concat!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        r#"<Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/>"#,
        r#"<Relationship Target="/xl/worksheets/sheet2.xml" Type="x/worksheet" Id="rId2"></Relationship>"#,
        r#"</Relationships>"#
    );
    let mut workbook = sheetrs_xlsx::read(two_sheets_with(relationships)?)?;
    workbook.remove_sheet(1)?;
    written(&workbook)
}

#[test]
fn overlapping_columns_keep_first_attributes() -> Result<(), Box<dyn StdError>> {
    let part = format!(
        r#"<worksheet xmlns="{MAIN}"><cols><col min="1" max="2" customWidth="1"/><col min="2" max="3" width="7"/><col min="3" max="4" width="9"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
    );
    let source = package_with_styles(&[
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
    // The first element has no `width`, so its columns have the standard width.
    assert_eq!(
        columns,
        [
            (0, 1, Some(Size::STANDARD_COLUMN)),
            (2, 2, Some(Size::Characters(7.0))),
            (3, 3, Some(Size::Characters(9.0)))
        ]
    );
    Ok(())
}

/// A package whose styles part has `font` as its first font and whose column has 10 characters.
fn with_font(font: &str) -> Result<Workbook, Box<dyn StdError>> {
    let source = package(&[
        ("[Content_Types].xml", "<Types/>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        (
            "xl/workbook.xml",
            format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="x/styles" Target="styles.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "xl/styles.xml",
            format!(r#"<styleSheet xmlns="{MAIN}"><fonts count="2">{font}<font><sz val="30"/><name val="Arial"/></font></fonts></styleSheet>"#),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN}"><cols><col min="1" max="1" width="10" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#),
        ),
    ])?;
    Ok(sheetrs_xlsx::read(source)?)
}

const DEFAULT_FONTS: [(&str, f64); 5] = [
    (r#"<font><sz val="12"/><name val="Arial"/></font>"#, 133.0),
    (r#"<font><name val="Calibri"/><sz val="14"/></font>"#, 142.0),
    // A font with no size is 11 points.
    (r#"<font><name val="Arial"/></font>"#, 122.0),
    // A font with no name leaves the digit of Arial 10 and Calibri 11.
    (r#"<font><sz val="20"/></font>"#, 111.0),
    // An empty first font names none.
    (r"<font/>", 111.0),
];

/// A size that was not measured, or is not a number, and a part that is not well-formed.
const UNREADABLE_FONTS: [(&str, &str); 4] = [
    (
        r#"<font><sz val="1e308"/><name val="Arial"/></font>"#,
        "points is not measured",
    ),
    (
        r#"<font><sz val="10.25"/><name val="Arial"/></font>"#,
        "the digit of Arial at 10.25 points is not measured",
    ),
    (
        r#"<font><sz val="x"/><name val="Arial"/></font>"#,
        "xl/styles.xml: the size of the first font is not a number",
    ),
    (r#"<font><name val="Arial"></sz></font>"#, "xl/styles.xml: "),
];

#[test]
fn the_default_font_gives_the_digit_width() -> Result<(), Box<dyn StdError>> {
    for (font, digit) in DEFAULT_FONTS {
        let workbook = with_font(font)?;
        assert_eq!(workbook.digit_twips(), digit, "{font}");
    }
    Ok(())
}

#[test]
fn a_default_font_that_is_read_has_no_issue() -> Result<(), Box<dyn StdError>> {
    for (font, _) in DEFAULT_FONTS {
        let workbook = with_font(font)?;
        assert_eq!(workbook.default_font_issue(), None, "{font}");
    }
    Ok(())
}

#[test]
fn an_unreadable_default_font_leaves_the_digit_as_it_was() -> Result<(), Box<dyn StdError>> {
    for (font, _) in UNREADABLE_FONTS {
        let workbook = with_font(font)?;
        assert_eq!(workbook.digit_twips(), 111.0, "{font}");
    }
    Ok(())
}

#[test]
fn an_unreadable_default_font_says_why() -> Result<(), Box<dyn StdError>> {
    for (font, reason) in UNREADABLE_FONTS {
        let workbook = with_font(font)?;
        let issue = workbook.default_font_issue().ok_or(font)?;
        assert!(issue.contains(reason), "{font}: {issue}");
    }
    Ok(())
}

#[test]
fn styles_relationship_with_smaller_id_read() -> Result<(), Box<dyn StdError>> {
    let styles = |size: u32| {
        format!(
            r#"<styleSheet xmlns="{MAIN}"><fonts count="1"><font><sz val="{size}"/><name val="Arial"/></font></fonts></styleSheet>"#
        )
    };
    let source = package(&[
        ("[Content_Types].xml", "<Types/>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        (
            "xl/workbook.xml",
            format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="x/styles" Target="other.xml"/><Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="x/styles" Target="styles.xml"/></Relationships>"#.to_owned(),
        ),
        ("xl/styles.xml", styles(12)),
        ("xl/other.xml", styles(14)),
        ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{MAIN}"><sheetData/></worksheet>"#)),
    ])?;
    assert_eq!(sheetrs_xlsx::read(source)?.digit_twips(), 133.0);
    Ok(())
}

#[test]
fn width_follows_default_font_digit_in_the_ods() -> Result<(), Box<dyn StdError>> {
    let workbook = with_font(r#"<font><sz val="12"/><name val="Arial"/></font>"#)?;
    // 10 characters of a digit of 133 twips are 66.5 points.
    let mut ods = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut ods)?;
    let again = sheetrs_ods::read(Cursor::new(ods.into_inner()))?;
    let sheet = again.sheet("S1").ok_or("no sheet")?;
    let size = sheet
        .column_attrs()
        .next()
        .and_then(|(_, _, attrs)| attrs.size);
    let points = size.map(Size::in_points).ok_or("no size")?;
    assert!((points - 66.5).abs() < 0.01, "{points}");
    Ok(())
}

#[test]
fn width_follows_default_font_digit_in_the_package() -> Result<(), Box<dyn StdError>> {
    let workbook = with_font(r#"<font><sz val="12"/><name val="Arial"/></font>"#)?;
    let sheet = &written(&workbook)?["xl/worksheets/sheet1.xml"].clone();
    assert!(
        sheet.contains(r#"<col min="1" max="1" width="10" customWidth="1"/>"#),
        "{sheet}"
    );
    Ok(())
}

/// `S1`, which had the first part and the relationships of its own, is the second sheet now.
#[test]
fn the_part_of_a_sheet_follows_it_when_one_is_added_before() -> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.add_sheet("N", 0);
    let parts = written(&workbook)?;
    assert!(parts["xl/worksheets/sheet2.xml"].contains("<v>1</v>"));
    Ok(())
}

#[test]
fn the_relationships_of_a_sheet_follow_its_part() -> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.add_sheet("N", 0);
    let parts = written(&workbook)?;
    assert!(parts["xl/worksheets/_rels/sheet2.xml.rels"].contains("../x.xml"));
    Ok(())
}

#[test]
fn the_old_part_name_of_a_sheet_that_moved_has_no_relationships() -> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.add_sheet("N", 0);
    let parts = written(&workbook)?;
    assert!(!parts.contains_key("xl/worksheets/_rels/sheet1.xml.rels"));
    Ok(())
}

#[test]
fn the_workbook_relationship_of_the_first_sheet_names_its_new_part() -> Result<(), Box<dyn StdError>>
{
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.add_sheet("N", 0);
    let parts = written(&workbook)?;
    let rels = &parts["xl/_rels/workbook.xml.rels"];
    assert!(
        rels.contains(r#"Id="rId1" Type="x/worksheet" Target="worksheets/sheet2.xml""#),
        "{rels}"
    );
    Ok(())
}

#[test]
fn the_workbook_relationship_of_the_second_sheet_names_its_new_part()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.add_sheet("N", 0);
    let parts = written(&workbook)?;
    let rels = &parts["xl/_rels/workbook.xml.rels"];
    assert!(
        rels.contains(r#"Id="rId2" Type="x/worksheet" Target="worksheets/sheet3.xml""#),
        "{rels}"
    );
    Ok(())
}

/// The runs of columns that a sheet part with `cols` gives, as first, last and width in characters.
type Runs = Vec<(u32, u32, f64)>;

fn column_runs(cols: &str) -> Result<Runs, Box<dyn StdError>> {
    let source = package_with_styles(&[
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
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN}">{cols}<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#),
        ),
    ])?;
    let workbook = sheetrs_xlsx::read(source)?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    Ok(sheet
        .column_attrs()
        .map(|(first, last, attrs)| {
            let width = attrs.size.map_or(f64::NAN, Size::in_characters);
            (first, last, width)
        })
        .collect())
}

/// As the oracle reads them (`columns_observations.tsv`): every `<cols>` of the part counts, and a
/// `max` past the last column stops at it; the first element keeps the columns where they overlap.
const DROPPED_COLS: [&str; 5] = [
    r#"<cols><col min="16385" max="16390" width="20" customWidth="1"/></cols>"#,
    r#"<cols><col width="20" customWidth="1"/></cols>"#,
    r#"<cols><col min="2" width="20" customWidth="1"/></cols>"#,
    r#"<cols><col min="0" max="2" width="20" customWidth="1"/></cols>"#,
    r#"<cols><col min="3" max="1" width="20" customWidth="1"/></cols>"#,
];

#[test]
fn every_cols_element_of_the_part_counts() -> Result<(), Box<dyn StdError>> {
    let two = r#"<cols><col min="1" max="1" width="20" customWidth="1"/></cols><cols><col min="2" max="2" width="30" customWidth="1"/></cols>"#;
    assert_eq!(column_runs(two)?, [(0, 0, 20.0), (1, 1, 30.0)]);
    Ok(())
}

#[test]
fn the_max_of_a_cols_element_stops_at_the_last_column() -> Result<(), Box<dyn StdError>> {
    let past = r#"<cols><col min="5" max="99999" width="20" customWidth="1"/></cols>"#;
    assert_eq!(column_runs(past)?, [(4, 16_383, 20.0)]);
    Ok(())
}

#[test]
fn the_first_cols_element_keeps_the_columns_where_they_overlap() -> Result<(), Box<dyn StdError>> {
    let overlap = r#"<cols><col min="1" max="3" width="20" customWidth="1"/><col min="2" max="4" width="40" customWidth="1"/></cols>"#;
    assert_eq!(column_runs(overlap)?, [(0, 2, 20.0), (3, 3, 40.0)]);
    Ok(())
}

#[test]
fn a_cols_element_without_a_valid_range_is_dropped() -> Result<(), Box<dyn StdError>> {
    for dropped in DROPPED_COLS {
        assert!(column_runs(dropped)?.is_empty(), "{dropped}");
    }
    Ok(())
}

#[test]
fn row_height_needs_custom_height() -> Result<(), Box<dyn StdError>> {
    // `LibreOffice` gives a row whose `ht` is not marked as set the height of its contents
    // (`columns_observations.tsv`): 452 hundredths of a millimeter with its default font, not 30
    // points.
    let heights = |row: &str| -> Result<Vec<Option<Size>>, Box<dyn StdError>> {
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
            (
                "xl/worksheets/sheet1.xml",
                format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{row}</sheetData></worksheet>"#),
            ),
        ])?;
        let workbook = sheetrs_xlsx::read(source)?;
        let sheet = workbook.sheet("S1").ok_or("no sheet")?;
        Ok(sheet.row_attrs().map(|(_, _, attrs)| attrs.size).collect())
    };
    assert_eq!(
        heights(r#"<row r="1" ht="30"><c r="A1"><v>1</v></c></row>"#)?,
        Vec::<Option<Size>>::new()
    );
    assert_eq!(
        heights(r#"<row r="1" ht="30" customHeight="1"><c r="A1"><v>1</v></c></row>"#)?,
        [Some(Size::Points(30.0))]
    );
    Ok(())
}

#[test]
fn single_quoted_relationships_renamed() -> Result<(), Box<dyn StdError>> {
    let rels = r"<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId1' Type='x/worksheet' Target='worksheets/sheet1.xml'/><Relationship Id='rId2' Type='x/worksheet' Target='worksheets/sheet2.xml'/></Relationships>";
    let mut workbook = sheetrs_xlsx::read(two_sheets_with(rels)?)?;
    workbook.add_sheet("N", 0);
    let parts = written(&workbook)?;
    let rels = &parts["xl/_rels/workbook.xml.rels"];
    assert!(
        rels.contains("Id='rId1' Type='x/worksheet' Target='worksheets/sheet2.xml'"),
        "{rels}"
    );
    assert!(
        rels.contains("Id='rId2' Type='x/worksheet' Target='worksheets/sheet3.xml'"),
        "{rels}"
    );
    Ok(())
}

#[test]
fn a_relationship_without_a_target_is_refused_when_parts_are_renamed()
-> Result<(), Box<dyn StdError>> {
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="x/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId8" Type="x/other"/></Relationships>"#;
    let mut workbook = sheetrs_xlsx::read(two_sheets_with(rels)?)?;
    workbook.add_sheet("N", 0);
    let mut bytes = Cursor::new(Vec::new());
    assert!(matches!(
        sheetrs_xlsx::write(&workbook, &mut bytes),
        Err(sheetrs_xlsx::Error::Unsupported(_))
    ));
    Ok(())
}

#[test]
fn numbered_part_skips_foreign_entry() -> Result<(), Box<dyn StdError>> {
    // An entry called like a part of a sheet, which no sheet names, is not overwritten.
    let mut parts = vec![
        ("[Content_Types].xml", "<Types><Default Extension=\"xml\" ContentType=\"application/xml\"/></Types>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        (
            "xl/workbook.xml",
            format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#.to_owned(),
        ),
        ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{MAIN}"><sheetData/></worksheet>"#)),
    ];
    parts.push(("xl/worksheets/sheet2.xml", "not a sheet".to_owned()));
    let mut workbook = sheetrs_xlsx::read(package(&parts)?)?;
    workbook.add_sheet("N", 1);
    let written = written(&workbook)?;
    assert_eq!(written["xl/worksheets/sheet2.xml"], "not a sheet");
    assert!(written.contains_key("xl/worksheets/sheet3.xml"));
    Ok(())
}

#[test]
fn unmeasured_font_refuses_conversion_of_widths() -> Result<(), Box<dyn StdError>> {
    // A size that was not measured leaves the digit unapplied; the widths in digits would be
    // converted with another one, so the writer that converts them refuses instead.
    let workbook = with_font(r#"<font><sz val="10.25"/><name val="Arial"/></font>"#)?;
    let mut ods = Cursor::new(Vec::new());
    assert!(matches!(
        sheetrs_ods::write(&workbook, &mut ods),
        Err(sheetrs_ods::Error::Unsupported(_))
    ));
    Ok(())
}

#[test]
fn unmeasured_font_is_reported_as_an_issue() -> Result<(), Box<dyn StdError>> {
    let workbook = with_font(r#"<font><sz val="10.25"/><name val="Arial"/></font>"#)?;
    assert_eq!(
        workbook.default_font_issue(),
        Some("the digit of Arial at 10.25 points is not measured")
    );
    Ok(())
}

#[test]
fn unmeasured_font_keeps_the_widths_in_digits_of_the_package() -> Result<(), Box<dyn StdError>> {
    let workbook = with_font(r#"<font><sz val="10.25"/><name val="Arial"/></font>"#)?;
    // The package written in its own format keeps the widths in digits as they were.
    assert!(written(&workbook)?["xl/worksheets/sheet1.xml"].contains(r#"width="10""#));
    Ok(())
}

#[test]
fn unmeasured_font_refuses_xlsx_sizes_in_points() -> Result<(), Box<dyn StdError>> {
    // A package that is carried writes the sizes in points of its columns as widths in digits of
    // the default font; with a font that was not measured that digit is not known.
    let points = LineAttrs {
        size: Some(Size::Points(40.0)),
        custom: true,
        ..LineAttrs::default()
    };
    let mut unmeasured = with_font(r#"<font><sz val="10.25"/><name val="Arial"/></font>"#)?;
    unmeasured.replace_column_attrs(0, 0, 0, &points)?;
    let mut bytes = Cursor::new(Vec::new());
    assert!(matches!(
        sheetrs_xlsx::write(&unmeasured, &mut bytes),
        Err(sheetrs_xlsx::Error::Unsupported(_))
    ));
    Ok(())
}

#[test]
fn measured_font_writes_xlsx_sizes_in_points() -> Result<(), Box<dyn StdError>> {
    let points = LineAttrs {
        size: Some(Size::Points(40.0)),
        custom: true,
        ..LineAttrs::default()
    };
    let mut measured = with_font(r#"<font><sz val="12"/><name val="Arial"/></font>"#)?;
    measured.replace_column_attrs(0, 0, 0, &points)?;
    assert!(written(&measured)?["xl/worksheets/sheet1.xml"].contains("<col "));
    Ok(())
}

#[test]
fn a_name_and_the_formulas_that_read_it_are_written_as_exported() -> Result<(), Box<dyn StdError>> {
    // A decomposed `é`, whose accent is not a letter.
    let name = "cafe\u{301}";
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(
        CellPos { row: 1, col: 0 },
        &Cell {
            value: Value::Number(10.0),
            formula: Some(sheetrs_core::Formula::Text(format!("{name}*10"))),
            stale: false,
        },
    )?;
    sheet.finish();
    workbook.define_name(sheetrs_core::NamedExpression {
        name: name.to_owned(),
        scope: None,
        expression: "1".to_owned(),
        base: CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    let mut out = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut out)?;
    let parts = entries(out.into_inner())?;
    assert!(parts["xl/workbook.xml"].contains(r#"<definedName name="cafe_">"#));
    assert!(parts["xl/worksheets/sheet1.xml"].contains("<f>cafe_*10</f>"));
    Ok(())
}

/// The names of the sheets and the formulas of the first sheet, as written for a workbook of the
/// sheets `names` after an empty one whose formulas read `A1` of each.
fn written_names(names: &[String]) -> Result<(String, String), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S");
    for (row, name) in names.iter().enumerate() {
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: 0,
            },
            &Cell {
                value: Value::Number(1.0),
                formula: Some(sheetrs_core::Formula::Text(format!("'{name}'!A1+1"))),
                stale: false,
            },
        )?;
    }
    sheet.finish();
    for name in names {
        workbook.sheet_builder(name.as_str()).finish();
    }
    let mut out = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut out)?;
    let mut parts = entries(out.into_inner())?;
    Ok((
        parts.remove("xl/workbook.xml").ok_or("no workbook")?,
        parts.remove("xl/worksheets/sheet1.xml").ok_or("no sheet")?,
    ))
}

#[test]
fn long_sheet_names_are_cut_and_numbered_in_the_file_and_its_formulas()
-> Result<(), Box<dyn StdError>> {
    let long = "a".repeat(31);
    let (workbook, sheet) =
        written_names(&[format!("{long}1"), format!("{long}2"), format!("{long}3")])?;
    let numbered = "a".repeat(29);
    for name in [&long, &format!("{numbered}-1"), &format!("{numbered}-2")] {
        assert!(
            workbook.contains(&format!(r#"<sheet name="{name}""#)),
            "{name}"
        );
        assert!(sheet.contains(name.as_str()), "{name}");
    }
    assert!(!sheet.contains(&format!("{long}1")));
    Ok(())
}

#[test]
fn a_long_sheet_name_is_numbered_when_another_sheet_has_its_cut() -> Result<(), Box<dyn StdError>> {
    let long = "a".repeat(31);
    let (workbook, _) = written_names(&[format!("{long}x"), long.clone()])?;
    let numbered = format!(r#"<sheet name="{}-1""#, "a".repeat(29));
    assert!(workbook.contains(&numbered));
    assert!(workbook.contains(&format!(r#"<sheet name="{long}""#)));
    Ok(())
}

#[test]
fn a_cut_sheet_name_does_not_split_a_pair_of_surrogates() -> Result<(), Box<dyn StdError>> {
    let start = "a".repeat(30);
    let (workbook, _) = written_names(&[format!("{start}\u{1f600}")])?;
    assert!(workbook.contains(&format!(r#"<sheet name="{start}""#)));
    Ok(())
}

#[test]
fn a_long_sheet_name_stays_when_its_cut_is_another_name_in_other_case()
-> Result<(), Box<dyn StdError>> {
    let second = format!("{}2", "A".repeat(31));
    let (workbook, _) = written_names(&[format!("{}1", "a".repeat(31)), second.clone()])?;
    assert!(workbook.contains(&format!(r#"<sheet name="{second}""#)));
    Ok(())
}

#[test]
fn a_long_sheet_name_of_a_package_is_cut_with_the_names_that_read_it()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    let rename = sheetrs_ops::Operation::RenameSheet {
        sheet: "S2".to_owned(),
        name: "b".repeat(32),
    };
    sheetrs_testkit::ops::apply(&mut workbook, &rename)?;
    let parts = written(&workbook)?;
    let book = &parts["xl/workbook.xml"];
    let cut = "b".repeat(31);
    assert!(
        book.contains(&format!(r#"<sheet name="{cut}" sheetId="5""#)),
        "{book}"
    );
    assert!(book.contains(&format!(">{cut}!$A$1:$A$2<")), "{book}");
    Ok(())
}

/// The workbook part that is written for the package of two sheets with `system` as its date
/// system, and the value of the first cell.
fn written_with_date_system(
    system: sheetrs_core::DateSystem,
) -> Result<(String, String), Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(two_sheets()?)?;
    workbook.set_date_system(system);
    let mut parts = written(&workbook)?;
    Ok((
        parts.remove("xl/workbook.xml").ok_or("no workbook")?,
        parts.remove("xl/worksheets/sheet1.xml").ok_or("no sheet")?,
    ))
}

#[test]
fn a_package_whose_date_system_changed_to_1904_says_so_and_keeps_its_numbers()
-> Result<(), Box<dyn StdError>> {
    let (workbook, sheet) = written_with_date_system(sheetrs_core::DateSystem::Date1904)?;
    assert!(
        workbook.contains(r#"<workbookPr date1904="true"/><bookViews>"#),
        "{workbook}"
    );
    assert!(sheet.contains("<v>1</v>"), "{sheet}");
    Ok(())
}

#[test]
fn a_package_given_a_date_system_of_its_own_is_written_as_from_1899()
-> Result<(), Box<dyn StdError>> {
    let (workbook, _) = written_with_date_system(sheetrs_core::DateSystem::Custom { zero: 0 })?;
    assert!(!workbook.contains("date1904=\"true\""), "{workbook}");
    Ok(())
}

#[test]
fn a_cell_with_the_style_0_in_a_styled_column_keeps_it() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_core::Workbook::new();
    let percent = workbook.style_for(sheetrs_core::CellStyle::with_format("0%"));
    let mut builder = workbook.sheet_builder("S1");
    let attrs = sheetrs_core::LineAttrs {
        style: Some(percent),
        ..sheetrs_core::LineAttrs::default()
    };
    builder.set_column_attrs(1, 3, &attrs);
    let pos = sheetrs_core::CellPos { row: 4, col: 1 };
    builder.set_cell_style(pos, 0);
    builder.finish();
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    bytes.set_position(0);
    let read = sheetrs_xlsx::read(bytes)?;
    assert_eq!(read.sheet("S1").ok_or("no sheet")?.style_at(pos), Some(0));
    Ok(())
}
