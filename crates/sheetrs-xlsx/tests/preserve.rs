//! A workbook written after it was read keeps what the model does not interpret.

use std::collections::BTreeMap;
use std::error::Error as StdError;
use std::io::{Cursor, Read, Write};

use sheetrs_core::{CellPos, Value};
use zip::write::{SimpleFileOptions, ZipWriter};
use zip::{CompressionMethod, ZipArchive};

fn package(parts: &[(&str, String)]) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    for (name, content) in parts {
        writer.start_file(*name, options)?;
        writer.write_all(content.as_bytes())?;
    }
    Ok(writer.finish()?)
}

const HEAD: &str = r#"<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"><sheetPr><tabColor rgb="FFFF0000"/></sheetPr><dimension ref="A1:B2"/><cols><col min="1" max="1" width="20" customWidth="1"/></cols>"#;
const TAIL: &str = r#"<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells><drawing r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></worksheet>"#;
const ROWS: &str = r#"<row r="1" spans="1:2" ht="30" customHeight="1" x14ac:dyDescent="0.25"><c r="A1" s="3" t="s"><v>0</v></c><c r="B1" s="4"><v>2</v></c></row><row r="2" hidden="1"/><row r="3"><c r="A3" s="5"/></row>"#;

fn archive() -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    package(&[
        ("[Content_Types].xml", "<Types/>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr/><definedNames><definedName name="N">S1!$A$1</definedName></definedNames><sheets><sheet name="S1" sheetId="7" r:id="rId1"/></sheets><calcPr calcId="1"/></workbook>"#.to_owned(),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>"#.to_owned(),
        ),
        ("xl/styles.xml", "<styleSheet/>".to_owned()),
        ("xl/drawings/drawing1.xml", "<drawing>\u{1F600}</drawing>".to_owned()),
        ("xl/sharedStrings.xml", r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>hola</t></si></sst>"#.to_owned()),
        ("xl/worksheets/sheet1.xml", format!("{HEAD}<sheetData>{ROWS}</sheetData>{TAIL}")),
    ])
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

type Parts = BTreeMap<String, String>;

/// The parts of the package of `archive` as they are written after reading it, and as they were.
fn written_and_original() -> Result<(Parts, Parts), Box<dyn StdError>> {
    let workbook = sheetrs_xlsx::read(archive()?)?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    Ok((
        entries(written.into_inner())?,
        entries(archive()?.into_inner())?,
    ))
}

#[test]
fn unmodelled_parts_are_written_back_as_they_were() -> Result<(), Box<dyn StdError>> {
    let (parts, original) = written_and_original()?;
    for name in [
        "[Content_Types].xml",
        "_rels/.rels",
        "xl/_rels/workbook.xml.rels",
        "xl/styles.xml",
        "xl/drawings/drawing1.xml",
    ] {
        assert_eq!(parts.get(name), original.get(name), "{name}");
    }
    Ok(())
}

fn written_workbook_part() -> Result<String, Box<dyn StdError>> {
    let (mut parts, _) = written_and_original()?;
    Ok(parts.remove("xl/workbook.xml").ok_or("workbook part")?)
}

#[test]
fn the_workbook_part_keeps_its_names() -> Result<(), Box<dyn StdError>> {
    assert!(written_workbook_part()?.contains(r#"<definedName name="N">S1!$A$1</definedName>"#));
    Ok(())
}

#[test]
fn the_workbook_part_keeps_its_sheet_ids() -> Result<(), Box<dyn StdError>> {
    assert!(written_workbook_part()?.contains(r#"<sheet name="S1" sheetId="7" r:id="rId1"/>"#));
    Ok(())
}

#[test]
fn the_workbook_part_keeps_its_calculation_properties() -> Result<(), Box<dyn StdError>> {
    assert!(written_workbook_part()?.contains(r#"<calcPr calcId="1"/>"#));
    Ok(())
}

#[test]
fn the_head_of_the_sheet_part_gives_the_width_in_digits_of_the_default_font()
-> Result<(), Box<dyn StdError>> {
    let (parts, _) = written_and_original()?;
    let sheet = parts.get("xl/worksheets/sheet1.xml").ok_or("sheet part")?;
    // The package names no styles part, so the 20 digits of the column count with the digit of 2 millimeters,
    // and the writer gives that width in digits of the default font.
    assert!(
        sheet.starts_with(
            &HEAD
                .replace("A1:B2", "A1:B3")
                .replace(r#"width="20""#, r#"width="20.43""#)
        )
    );
    Ok(())
}

#[test]
fn the_sheet_part_keeps_what_follows_the_cells() -> Result<(), Box<dyn StdError>> {
    let (parts, _) = written_and_original()?;
    let sheet = parts.get("xl/worksheets/sheet1.xml").ok_or("sheet part")?;
    assert!(sheet.ends_with(TAIL));
    Ok(())
}

#[test]
fn the_sheet_part_keeps_the_attributes_of_a_row() -> Result<(), Box<dyn StdError>> {
    let (parts, _) = written_and_original()?;
    let sheet = parts.get("xl/worksheets/sheet1.xml").ok_or("sheet part")?;
    assert!(sheet.contains(r#"<row r="1" ht="30" customHeight="1" x14ac:dyDescent="0.25">"#));
    Ok(())
}

#[test]
fn the_sheet_part_keeps_a_hidden_row() -> Result<(), Box<dyn StdError>> {
    let (parts, _) = written_and_original()?;
    let sheet = parts.get("xl/worksheets/sheet1.xml").ok_or("sheet part")?;
    assert!(sheet.contains(r#"<row r="2" hidden="1"></row>"#));
    Ok(())
}

#[test]
fn the_sheet_part_keeps_the_styles_of_the_cells_with_a_value() -> Result<(), Box<dyn StdError>> {
    let (parts, _) = written_and_original()?;
    let sheet = parts.get("xl/worksheets/sheet1.xml").ok_or("sheet part")?;
    assert!(sheet.contains(r#"<c r="A1" s="3" t="s"><v>0</v></c><c r="B1" s="4"><v>2</v></c>"#));
    Ok(())
}

#[test]
fn the_sheet_part_keeps_the_style_of_an_empty_cell() -> Result<(), Box<dyn StdError>> {
    let (parts, _) = written_and_original()?;
    let sheet = parts.get("xl/worksheets/sheet1.xml").ok_or("sheet part")?;
    assert!(sheet.contains(r#"<c r="A3" s="5"/>"#));
    Ok(())
}

fn sheet_part_after_setting_b1() -> Result<String, Box<dyn StdError>> {
    let mut workbook = sheetrs_xlsx::read(archive()?)?;
    assert!(workbook.set_result(0, CellPos { row: 0, col: 1 }, &Value::Number(9.0))?);
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let parts = entries(written.into_inner())?;
    Ok(parts
        .get("xl/worksheets/sheet1.xml")
        .ok_or("sheet part")?
        .clone())
}

#[test]
fn a_changed_cell_has_the_new_number_and_keeps_its_style() -> Result<(), Box<dyn StdError>> {
    let sheet = sheet_part_after_setting_b1()?;
    assert!(sheet.contains(r#"<c r="B1" s="4"><v>9</v></c>"#), "{sheet}");
    Ok(())
}

#[test]
fn a_changed_cell_leaves_the_style_of_its_neighbour_with_a_value() -> Result<(), Box<dyn StdError>>
{
    let sheet = sheet_part_after_setting_b1()?;
    assert!(
        sheet.contains(r#"<c r="A1" s="3" t="s"><v>0</v></c>"#),
        "{sheet}"
    );
    Ok(())
}

#[test]
fn a_changed_cell_leaves_the_style_of_an_empty_neighbour() -> Result<(), Box<dyn StdError>> {
    let sheet = sheet_part_after_setting_b1()?;
    assert!(sheet.contains(r#"<c r="A3" s="5"/>"#), "{sheet}");
    Ok(())
}

const RICH: &str = "<si><r><rPr><b/></rPr><t>ho</t></r><r><t>la</t></r></si>";

fn rich_and_plain_book() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let source = package(&[
        ("[Content_Types].xml", "<Types/>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_owned(),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "xl/sharedStrings.xml",
            format!(r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{RICH}<si><t>hola</t></si></sst>"#),
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2"><c r="A2" t="s"><v>1</v></c></row></sheetData></worksheet>"#.to_owned(),
        ),
    ])?;
    Ok(sheetrs_xlsx::read(source)?)
}

fn strings_part_of_the_rich_book() -> Result<String, Box<dyn StdError>> {
    let workbook = rich_and_plain_book()?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let parts = entries(written.into_inner())?;
    Ok(parts.get("xl/sharedStrings.xml").ok_or("strings")?.clone())
}

fn text_of_the_rich_book(row: u32) -> Result<Option<Value>, Box<dyn StdError>> {
    let workbook = rich_and_plain_book()?;
    let sheet = workbook.sheet("S1").ok_or("sheet")?;
    Ok(sheet
        .get(CellPos { row, col: 0 })
        .map(|cell| cell.to_cell().value))
}

#[test]
fn a_formatted_text_is_read_as_its_plain_text() -> Result<(), Box<dyn StdError>> {
    assert_eq!(text_of_the_rich_book(0)?, Some(Value::Text("hola".into())));
    Ok(())
}

#[test]
fn a_plain_text_is_read_as_its_text() -> Result<(), Box<dyn StdError>> {
    assert_eq!(text_of_the_rich_book(1)?, Some(Value::Text("hola".into())));
    Ok(())
}

#[test]
fn a_formatted_text_is_written_with_its_formatting() -> Result<(), Box<dyn StdError>> {
    let strings = strings_part_of_the_rich_book()?;
    assert!(strings.contains(RICH), "{strings}");
    Ok(())
}

#[test]
fn a_plain_text_is_written_with_its_spaces_preserved() -> Result<(), Box<dyn StdError>> {
    let strings = strings_part_of_the_rich_book()?;
    assert!(
        strings.contains(r#"<si><t xml:space="preserve">hola</t></si>"#),
        "{strings}"
    );
    Ok(())
}

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn small_package(
    workbook: &str,
    sheet: &str,
    extra: &[(&str, String)],
) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut parts = vec![
        ("[Content_Types].xml", "<Types/>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        ("xl/workbook.xml", workbook.to_owned()),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#
            ),
        ),
        ("xl/worksheets/sheet1.xml", sheet.to_owned()),
    ];
    parts.extend(extra.iter().map(|(name, text)| (*name, text.clone())));
    package(&parts)
}

fn plain_workbook() -> String {
    format!(
        r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
    )
}

fn written(
    workbook: &sheetrs_core::Workbook,
) -> Result<BTreeMap<String, String>, Box<dyn StdError>> {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut bytes)?;
    entries(bytes.into_inner())
}

#[test]
fn an_array_keeps_its_formula_in_the_first_cell_only() -> Result<(), Box<dyn StdError>> {
    let sheet = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><f t="array" ref="A1:B2">1+1</f><v>2</v></c></row></sheetData></worksheet>"#
    );
    let workbook = sheetrs_xlsx::read(small_package(&plain_workbook(), &sheet, &[])?)?;
    let parts = written(&workbook)?;
    let text = parts.get("xl/worksheets/sheet1.xml").ok_or("sheet")?;
    assert_eq!(text.matches("<f").count(), 1, "{text}");
    assert!(
        text.contains(r#"<f t="array" ref="A1:B2">1+1</f>"#),
        "{text}"
    );
    Ok(())
}

#[test]
fn a_part_without_cells_is_written_as_one_document() -> Result<(), Box<dyn StdError>> {
    let sheet = format!(r#"<worksheet xmlns="{MAIN}"><dimension ref="A1"/></worksheet>"#);
    let workbook = sheetrs_xlsx::read(small_package(&plain_workbook(), &sheet, &[])?)?;
    let parts = written(&workbook)?;
    let text = parts.get("xl/worksheets/sheet1.xml").ok_or("sheet")?;
    assert_eq!(text.matches("<worksheet").count(), 1, "{text}");
    sheetrs_xlsx::read(Cursor::new({
        let mut bytes = Cursor::new(Vec::new());
        sheetrs_xlsx::write(&workbook, &mut bytes)?;
        bytes.into_inner()
    }))?;
    Ok(())
}

#[test]
fn names_in_the_ods_grammar_are_translated() -> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_core::Workbook::new();
    workbook.set_formula_grammar(sheetrs_core::FormulaGrammar::OpenFormula);
    workbook.sheet_builder("S1").finish();
    workbook.define_name_replacing(sheetrs_core::NamedExpression {
        name: "N".to_owned(),
        scope: None,
        expression: "$S1.$A$1:.$B$2".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    let parts = written(&workbook)?;
    let text = parts.get("xl/workbook.xml").ok_or("workbook")?;
    assert!(
        text.contains("<definedName name=\"N\">&apos;S1&apos;!$A$1:$B$2</definedName>"),
        "{text}"
    );
    Ok(())
}

fn prefixed_book() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let workbook_part = format!(
        r#"<x:workbook xmlns:x="{MAIN}" xmlns:r="{RELS}"><x:sheets><x:sheet name="S1" sheetId="1" r:id="rId1"/></x:sheets><x:definedNames><x:definedName name="N">S1!$A$1</x:definedName></x:definedNames></x:workbook>"#
    );
    let sheet = format!(
        r#"<x:worksheet xmlns:x="{MAIN}"><x:sheetData><x:row r="1"><x:c r="A1"><x:v>3</x:v></x:c><x:c r="B1" t="inlineStr"><x:is><x:t>a</x:t></x:is></x:c></x:row></x:sheetData><x:extLst><x:ext uri="u"/></x:extLst></x:worksheet>"#
    );
    Ok(sheetrs_xlsx::read(small_package(
        &workbook_part,
        &sheet,
        &[],
    )?)?)
}

fn prefixed_book_written_and_read() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&prefixed_book()?, &mut bytes)?;
    Ok(sheetrs_xlsx::read(Cursor::new(bytes.into_inner()))?)
}

fn value_at_s1(book: &sheetrs_core::Workbook, col: u32) -> Option<Value> {
    book.sheet("S1")
        .and_then(|sheet| sheet.get(CellPos { row: 0, col }))
        .map(|cell| cell.to_cell().value)
}

#[test]
fn a_prefixed_package_leaves_no_part_uncarried() -> Result<(), Box<dyn StdError>> {
    assert_eq!(prefixed_book()?.uncarried(), None);
    Ok(())
}

#[test]
fn a_prefixed_number_is_read() -> Result<(), Box<dyn StdError>> {
    assert_eq!(value_at_s1(&prefixed_book()?, 0), Some(Value::Number(3.0)));
    Ok(())
}

#[test]
fn a_prefixed_number_is_written_and_read_again() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_at_s1(&prefixed_book_written_and_read()?, 0),
        Some(Value::Number(3.0))
    );
    Ok(())
}

#[test]
fn a_prefixed_inline_text_is_written_and_read_again() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_at_s1(&prefixed_book_written_and_read()?, 1),
        Some(Value::Text("a".into()))
    );
    Ok(())
}

#[test]
fn a_prefixed_name_is_written_and_read_again() -> Result<(), Box<dyn StdError>> {
    assert_eq!(prefixed_book_written_and_read()?.names().len(), 1);
    Ok(())
}

/// The parts of a package with a calculation chain, spelled in several ways, as they are written.
fn written_without_the_chain() -> Result<Parts, Box<dyn StdError>> {
    let sheet = format!(r#"<worksheet xmlns="{MAIN}"><sheetData/></worksheet>"#);
    let types = "<Types><Override\n PartName=\"/xl/calcChain.xml\" ContentType=\"x\"/><Default Extension=\"xml\" ContentType=\"y\"/></Types>";
    let mut parts = vec![
        ("[Content_Types].xml", types.to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        ("xl/workbook.xml", plain_workbook()),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id='rId9' Type='{RELS}/calcChain' Target='calcChain.xml'/></Relationships>"#
            ),
        ),
        ("xl/worksheets/sheet1.xml", sheet),
        ("xl/calcChain.xml", "<calcChain/>".to_owned()),
    ];
    let workbook = sheetrs_xlsx::read(package(&parts)?)?;
    parts.clear();
    written(&workbook)
}

#[test]
fn the_calculation_chain_part_is_dropped() -> Result<(), Box<dyn StdError>> {
    assert!(!written_without_the_chain()?.contains_key("xl/calcChain.xml"));
    Ok(())
}

#[test]
fn calculation_chain_dropped_any_spelling() -> Result<(), Box<dyn StdError>> {
    for text in written_without_the_chain()?.values() {
        assert!(!text.contains("calcChain"), "{text}");
    }
    Ok(())
}
