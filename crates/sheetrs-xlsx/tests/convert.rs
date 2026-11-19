//! Formulas go from one format to the other as the oracle saved them.

use std::error::Error as StdError;
use std::fmt::Write as _;
use std::fs;
use std::io::{Cursor, Read as _, Write as _};

use zip::write::{SimpleFileOptions, ZipWriter};
use zip::{CompressionMethod, ZipArchive};

const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/formula_observations.tsv"
);

/// The inputs the oracle saves as formulas, with the text it saved them as in XLSX and in ODS.
/// An input, and the text the oracle saved it as in XLSX and in ODS.
type Row = (String, String, String);

fn rows() -> Result<Vec<Row>, Box<dyn StdError>> {
    let known = ["MIN()", "SUM(1;2)", "A1:", "SUM(S1:'Hoja 2'!A1:A1)"];
    let mut found = Vec::new();
    for line in fs::read_to_string(TABLE)?.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [input, xlsx, ods, _] = fields.as_slice() else {
            continue;
        };
        // What the oracle could not read is not a formula in the other format.
        let readable = ods.starts_with("of:=") && !known.contains(input);
        let plain = !input.contains("rng") && !input.contains("N1") && !input.contains('\\');
        if readable && plain && !xlsx.is_empty() && !input.starts_with(['=', ' ']) {
            found.push(((*input).to_owned(), (*xlsx).to_owned(), (*ods).to_owned()));
        }
    }
    Ok(found)
}

fn part(bytes: Vec<u8>, name: &str) -> Result<String, Box<dyn StdError>> {
    let mut archive = ZipArchive::new(Cursor::new(bytes))?;
    let mut text = String::new();
    archive.by_name(name)?.read_to_string(&mut text)?;
    Ok(text)
}

fn unescape(text: &str) -> String {
    text.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&amp;", "&")
}

/// A package of ODS with one formula in each row of the fourth column.
fn ods_package(formulas: &[&str]) -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut rows = String::new();
    for formula in formulas {
        let escaped = formula
            .replace('&', "&amp;")
            .replace('"', "&quot;")
            .replace('<', "&lt;")
            .replace('>', "&gt;");
        let _ = write!(
            rows,
            r#"<table:table-row><table:table-cell/><table:table-cell/><table:table-cell/><table:table-cell table:formula="{escaped}"/></table:table-row>"#
        );
    }
    let content = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3"><office:body><office:spreadsheet><table:table table:name="S1">{rows}</table:table></office:spreadsheet></office:body></office:document-content>"#
    );
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    writer.start_file("mimetype", stored)?;
    writer.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    writer.start_file("content.xml", stored)?;
    writer.write_all(content.as_bytes())?;
    Ok(writer.finish()?.into_inner())
}

#[test]
fn formulas_read_from_xlsx_are_written_to_ods_as_the_oracle_saved_them()
-> Result<(), Box<dyn StdError>> {
    let rows = rows()?;
    let inputs: Vec<String> = rows.iter().map(|(input, ..)| input.clone()).collect();
    let workbook = sheetrs_xlsx::read(Cursor::new(sheetrs_testkit::formulas::package(
        &inputs,
        &[],
    )?))?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    let content = part(written.into_inner(), "content.xml")?;
    let mut saved: Vec<String> = content
        .split("table:formula=\"")
        .skip(1)
        .filter_map(|rest| rest.split('"').next())
        .map(unescape)
        .collect();
    // The workbook of the oracle has an error in `G1` and a boolean in `F3`, which the writer
    // saves as formulas after those of the first three rows.
    assert_eq!(saved.get(1).map(String::as_str), Some("of:=#DIV/0!"));
    saved.remove(1);
    assert_eq!(saved.get(3).map(String::as_str), Some("of:=TRUE()"));
    saved.remove(3);
    let differences: Vec<String> = rows
        .iter()
        .zip(&saved)
        .filter(|((_, _, ods), written)| ods != *written)
        .map(|((input, _, ods), written)| format!("{input:?}: oracle {ods:?}, written {written:?}"))
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    assert_eq!(saved.len(), rows.len());
    Ok(())
}

#[test]
fn formulas_read_from_ods_are_written_to_xlsx_as_the_oracle_saved_them()
-> Result<(), Box<dyn StdError>> {
    let rows = rows()?;
    let formulas: Vec<&str> = rows.iter().map(|(_, _, ods)| ods.as_str()).collect();
    let workbook = sheetrs_ods::read(Cursor::new(ods_package(&formulas)?))?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let sheet = part(written.into_inner(), "xl/worksheets/sheet1.xml")?;
    let saved: Vec<String> = sheet
        .split("<f>")
        .skip(1)
        .filter_map(|rest| rest.split("</f>").next())
        .map(unescape)
        .collect();
    let differences: Vec<String> = rows
        .iter()
        .zip(&saved)
        .filter(|((_, xlsx, _), written)| xlsx != *written)
        .map(|((_, xlsx, ods), written)| format!("{ods:?}: oracle {xlsx:?}, written {written:?}"))
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    assert_eq!(saved.len(), rows.len());
    Ok(())
}

const NAME_TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/name_observations.tsv"
);

/// An expression, and the text the oracle saved it as in XLSX and in ODS.
fn name_rows() -> Result<Vec<Row>, Box<dyn StdError>> {
    let mut rows = Vec::new();
    for line in fs::read_to_string(NAME_TABLE)?.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [input, xlsx, ods] = fields.as_slice() else {
            continue;
        };
        rows.push(((*input).to_owned(), (*xlsx).to_owned(), (*ods).to_owned()));
    }
    Ok(rows)
}

#[test]
fn names_read_from_xlsx_are_written_to_ods_as_the_oracle_saved_them()
-> Result<(), Box<dyn StdError>> {
    let rows = name_rows()?;
    let names: Vec<(String, String)> = rows
        .iter()
        .enumerate()
        .map(|(index, (input, ..))| (format!("Nm_{index}"), input.clone()))
        .collect();
    let defined: Vec<(&str, &str)> = names
        .iter()
        .map(|(n, e)| (n.as_str(), e.as_str()))
        .collect();
    let workbook = sheetrs_xlsx::read(Cursor::new(sheetrs_testkit::formulas::package(
        &[],
        &defined,
    )?))?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    let content = part(written.into_inner(), "content.xml")?;
    let mut saved = std::collections::BTreeMap::new();
    for element in content.split("<table:named-").skip(1) {
        let attributes = element.split("/>").next().unwrap_or_default();
        let value = |name: &str| {
            attributes
                .split(&format!("{name}=\""))
                .nth(1)
                .and_then(|rest| rest.split('"').next())
                .map(unescape)
        };
        let (Some(name), range, expression) = (
            value("table:name"),
            value("table:cell-range-address"),
            value("table:expression"),
        ) else {
            continue;
        };
        saved.insert(
            name,
            range.map_or_else(
                || format!("expression:{}", expression.unwrap_or_default()),
                |range| format!("range:{range}"),
            ),
        );
    }
    let differences: Vec<String> = rows
        .iter()
        .enumerate()
        .filter(|(index, (_, _, ods))| saved.get(&format!("Nm_{index}")) != Some(ods))
        .map(|(index, (input, _, ods))| {
            format!(
                "{input:?}: oracle {ods:?}, written {:?}",
                saved.get(&format!("Nm_{index}"))
            )
        })
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}
