//! A workbook written after it was read keeps what the model does not interpret.

use std::collections::BTreeMap;
use std::error::Error as StdError;
use std::io::{Cursor, Read, Write};

use sheetrs_core::{Cell, CellPos, Value};
use zip::write::{SimpleFileOptions, ZipWriter};
use zip::{CompressionMethod, ZipArchive};

const CONTENT: &str = r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3"><office:automatic-styles><style:style style:name="ce1" style:family="table-cell"/></office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S1"><table:table-column table:number-columns-repeated="3"/><table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="1" table:number-columns-spanned="2"><text:p>1</text:p></table:table-cell><table:covered-table-cell/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#;

fn archive() -> Result<Vec<u8>, Box<dyn StdError>> {
    archive_with_manifest("<manifest:manifest/>")
}

fn archive_with_manifest(manifest: &str) -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    let deflated = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    writer.start_file("mimetype", stored)?;
    writer.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    writer.start_file("content.xml", deflated)?;
    writer.write_all(CONTENT.as_bytes())?;
    writer.start_file("styles.xml", deflated)?;
    writer.write_all(b"<office:document-styles/>")?;
    writer.start_file("Pictures/logo.bin", deflated)?;
    writer.write_all(&[0, 159, 146, 150, 255])?;
    writer.start_file("META-INF/manifest.xml", deflated)?;
    writer.write_all(manifest.as_bytes())?;
    Ok(writer.finish()?.into_inner())
}

fn entries(bytes: Vec<u8>) -> Result<BTreeMap<String, Vec<u8>>, Box<dyn StdError>> {
    let mut archive = ZipArchive::new(Cursor::new(bytes))?;
    let mut found = BTreeMap::new();
    for index in 0..archive.len() {
        let mut file = archive.by_index(index)?;
        let mut content = Vec::new();
        file.read_to_end(&mut content)?;
        found.insert(file.name()?.into_owned(), content);
    }
    Ok(found)
}

#[test]
fn unchanged_workbook_writes_identically() -> Result<(), Box<dyn StdError>> {
    let workbook = sheetrs_ods::read(Cursor::new(archive()?))?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    let written = written.into_inner();
    let (before, after) = (entries(archive()?)?, entries(written.clone())?);
    assert_eq!(before, after);
    Ok(())
}

#[test]
fn the_mimetype_stays_the_first_entry_of_the_package_written() -> Result<(), Box<dyn StdError>> {
    let workbook = sheetrs_ods::read(Cursor::new(archive()?))?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    let written = written.into_inner();
    let first = ZipArchive::new(Cursor::new(written))?
        .by_index(0)?
        .name()?
        .into_owned();
    assert_eq!(first, "mimetype");
    Ok(())
}

fn written_with_a_new_cell() -> Result<Vec<u8>, Box<dyn StdError>> {
    let workbook = sheetrs_ods::read(Cursor::new(archive()?))?;
    let sheet = workbook.sheet("S1").ok_or("sheet")?;
    let mut replacement = sheetrs_core::Workbook::new();
    let mut builder = replacement.sheet_builder("S1");
    builder.absorb(&sheet)?;
    builder.set(
        CellPos { row: 4, col: 0 },
        &Cell {
            value: Value::Number(9.0),
            formula: None,
            stale: false,
        },
    )?;
    builder.finish();
    // The package is read again with the new cell in a workbook that has the same package.
    let package = workbook.opaque().cloned().ok_or("package")?;
    replacement.set_opaque(package);
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(&replacement, &mut written)?;
    Ok(written.into_inner())
}

fn value_after_the_new_cell(row: u32) -> Result<Option<Value>, Box<dyn StdError>> {
    let reread = sheetrs_ods::read(Cursor::new(written_with_a_new_cell()?))?;
    let sheet = reread.sheet("S1").ok_or("sheet")?;
    Ok(sheet
        .get(CellPos { row, col: 0 })
        .map(|view| view.to_cell().value))
}

#[test]
fn the_styles_part_is_kept_when_the_workbook_changes() -> Result<(), Box<dyn StdError>> {
    let (before, after) = (entries(archive()?)?, entries(written_with_a_new_cell()?)?);
    assert_eq!(before.get("styles.xml"), after.get("styles.xml"));
    Ok(())
}

#[test]
fn the_picture_part_is_kept_when_the_workbook_changes() -> Result<(), Box<dyn StdError>> {
    let (before, after) = (entries(archive()?)?, entries(written_with_a_new_cell()?)?);
    assert_eq!(
        before.get("Pictures/logo.bin"),
        after.get("Pictures/logo.bin")
    );
    Ok(())
}

#[test]
fn the_manifest_part_is_kept_when_the_workbook_changes() -> Result<(), Box<dyn StdError>> {
    let (before, after) = (entries(archive()?)?, entries(written_with_a_new_cell()?)?);
    assert_eq!(
        before.get("META-INF/manifest.xml"),
        after.get("META-INF/manifest.xml")
    );
    Ok(())
}

#[test]
fn a_changed_workbook_keeps_the_cell_it_had() -> Result<(), Box<dyn StdError>> {
    assert_eq!(value_after_the_new_cell(0)?, Some(Value::Number(1.0)));
    Ok(())
}

#[test]
fn a_changed_workbook_has_the_cell_added_to_the_sheet() -> Result<(), Box<dyn StdError>> {
    assert_eq!(value_after_the_new_cell(4)?, Some(Value::Number(9.0)));
    Ok(())
}

/// The `office:version` of the `content.xml` written for a package whose manifest is `manifest`,
/// after a sheet is added.
fn written_version(manifest: &str) -> Result<String, Box<dyn StdError>> {
    let mut workbook = sheetrs_ods::read(Cursor::new(archive_with_manifest(manifest)?))?;
    workbook.add_sheet("S2", 1);
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    let content = entries(written.into_inner())?
        .remove("content.xml")
        .ok_or("content.xml")?;
    let content = String::from_utf8(content)?;
    let (_, rest) = content
        .split_once(r#"office:version=""#)
        .ok_or("office:version")?;
    Ok(rest.split('"').next().unwrap_or_default().to_owned())
}

#[test]
fn content_states_the_version_that_the_manifest_declares() -> Result<(), Box<dyn StdError>> {
    for version in ["1.2", "1.3", "1.4"] {
        let manifest = format!(
            r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="{version}"/>"#
        );
        assert_eq!(written_version(&manifest)?, version);
    }
    Ok(())
}

#[test]
fn the_version_of_the_writer_is_stated_for_a_manifest_without_version()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(written_version("<manifest:manifest/>")?, "1.4");
    Ok(())
}

#[test]
fn the_version_of_the_writer_is_stated_for_a_manifest_that_is_not_xml()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(written_version("not xml")?, "1.4");
    Ok(())
}

#[test]
fn the_version_of_the_writer_is_stated_for_a_manifest_with_a_version_that_is_not_one()
-> Result<(), Box<dyn StdError>> {
    for version in ["", ".", "1", "1.", ".3", "1.x", "1.3.1"] {
        let manifest = format!(
            r#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="{version}"/>"#
        );
        assert_eq!(written_version(&manifest)?, "1.4", "{version:?}");
    }
    Ok(())
}
