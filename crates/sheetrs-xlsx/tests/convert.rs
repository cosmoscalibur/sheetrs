//! Formulas go from one format to the other as the oracle saved them.

use std::error::Error as StdError;
use std::fmt::Write as _;
use std::fs;
use std::io::{Cursor, Read as _, Write as _};

use zip::write::{SimpleFileOptions, ZipWriter};
use zip::{CompressionMethod, ZipArchive};

mod common;

const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/formula_observations.tsv"
);

/// The inputs the oracle saves as formulas, with the text it saved them as in XLSX and in ODS.
/// An input, and the text the oracle saved it as in XLSX and in ODS.
type Row = (String, String, String);

fn rows() -> Result<Vec<Row>, Box<dyn StdError>> {
    // The functions that the oracle did not know, which it saved as they were written and
    // lowercased in ODS (`multiple.operations`): ODS reads them as the function they name, so they are
    // no formula that goes back to what XLSX held.
    let known = [
        "SUM(1;2)",
        "A1:",
        "SUM(S1:'Hoja 2'!A1:A1)",
        "MULTIPLE.OPERATIONS(A1,B1,C1)",
        "multiple.operations(A1,B1,C1)",
        "COM.MICROSOFT.CONCAT(A1)",
    ];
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
    // The other sheets of the workbook of the oracle, which the formulas name.
    let mut others = String::new();
    for name in std::iter::once(&"Hoja 2").chain(sheetrs_testkit::formulas::EXTRA_SHEETS) {
        let escaped = name
            .replace('&', "&amp;")
            .replace('"', "&quot;")
            .replace('<', "&lt;");
        let _ = write!(others, r#"<table:table table:name="{escaped}"/>"#);
    }
    let content = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3"><office:body><office:spreadsheet><table:table table:name="S1">{rows}</table:table>{others}</office:spreadsheet></office:body></office:document-content>"#
    );
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    writer.start_file("mimetype", stored)?;
    writer.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    writer.start_file("content.xml", stored)?;
    writer.write_all(content.as_bytes())?;
    Ok(writer.finish()?.into_inner())
}

/// A run of sheets followed by a range: the oracle writes in ODS the second sheet of the run without the
/// `$` that the first one has (`docs/specs/formulas/text.md`).
const SHEET_RUN_FOLLOWED_BY_A_RANGE_IN_ODS: &[&str] = &["S1:'Hoja 2'!A1:B2", "Sheet1:Hoja1!A1:B2"];

/// A run of sheets followed by a column or a row: the oracle reads the run as the range from its first
/// end to the reference of the last sheet (`docs/specs/formulas/text.md`).
const SHEET_RUN_FOLLOWED_BY_A_COLUMN_OR_ROW_IN_ODS: &[&str] = &[
    "S1:'Hoja 2'!A:A",
    "Sheet1:Hoja1!A:A",
    "Sheet1:Hoja1!1:1",
    "SUM(Sheet1:Hoja1!A:A)",
    "Sheet1:Hoja1!#REF!",
    "Sheet1:Hoja1!A:B",
];

/// The same run of sheets followed by a whole column, written in XLSX.
const SHEET_RUN_FOLLOWED_BY_A_COLUMN_IN_XLSX: &[&str] = &["S1:'Hoja 2'!A:A"];

/// The inputs that the engine does not write as the oracle does in ODS.
fn written_otherwise_in_ods() -> Vec<&'static str> {
    [
        SHEET_RUN_FOLLOWED_BY_A_RANGE_IN_ODS,
        SHEET_RUN_FOLLOWED_BY_A_COLUMN_OR_ROW_IN_ODS,
    ]
    .concat()
}

type OdsRows = Vec<(String, String, String)>;

/// The rows of the table of the oracle, and the formulas that the ODS writer saves for the same
/// inputs. The workbook of the oracle has an error in `G1` and a boolean in `F3`, which the writer
/// saves as formulas after those of the first three rows, so they are taken out.
fn rows_and_saved_formulas() -> Result<(OdsRows, Vec<String>), Box<dyn StdError>> {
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
    assert_eq!(saved.get(1).map(String::as_str), Some("of:=#DIV/0!"));
    saved.remove(1);
    assert_eq!(saved.get(3).map(String::as_str), Some("of:=TRUE()"));
    saved.remove(3);
    Ok((rows, saved))
}

#[test]
fn xlsx_formulas_are_written_to_ods_as_the_oracle_writes_them() -> Result<(), Box<dyn StdError>> {
    let (rows, saved) = rows_and_saved_formulas()?;
    let differences: Vec<String> = rows
        .iter()
        .zip(&saved)
        .filter(|((input, _, ods), written)| {
            ods != *written && !written_otherwise_in_ods().contains(&input.as_str())
        })
        .map(|((input, _, ods), written)| format!("{input:?}: oracle {ods:?}, written {written:?}"))
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

#[test]
fn every_input_of_the_table_is_written_as_a_formula_to_ods() -> Result<(), Box<dyn StdError>> {
    let (rows, saved) = rows_and_saved_formulas()?;
    assert_eq!(saved.len(), rows.len());
    Ok(())
}

#[test]
fn an_input_held_out_of_the_comparison_is_still_written_otherwise_than_the_oracle_writes_it()
-> Result<(), Box<dyn StdError>> {
    let (rows, saved) = rows_and_saved_formulas()?;
    let fixed: Vec<&str> = rows
        .iter()
        .zip(&saved)
        .filter(|((input, _, ods), written)| {
            ods == *written && written_otherwise_in_ods().contains(&input.as_str())
        })
        .map(|((input, ..), _)| input.as_str())
        .collect();
    assert!(
        fixed.is_empty(),
        "{fixed:?} is written as the oracle writes it"
    );
    Ok(())
}

#[test]
fn ods_formulas_are_written_to_xlsx_as_the_oracle_writes_them() -> Result<(), Box<dyn StdError>> {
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
        .filter(|((input, xlsx, _), written)| {
            xlsx != *written && !SHEET_RUN_FOLLOWED_BY_A_COLUMN_IN_XLSX.contains(&input.as_str())
        })
        .map(|((_, xlsx, ods), written)| format!("{ods:?}: oracle {xlsx:?}, written {written:?}"))
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    assert_eq!(saved.len(), rows.len());
    let fixed: Vec<&str> = rows
        .iter()
        .zip(&saved)
        .filter(|((input, xlsx, _), written)| {
            xlsx == *written && SHEET_RUN_FOLLOWED_BY_A_COLUMN_IN_XLSX.contains(&input.as_str())
        })
        .map(|((input, ..), _)| input.as_str())
        .collect();
    assert!(
        fixed.is_empty(),
        "{fixed:?} is written as the oracle writes it"
    );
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
fn xlsx_names_are_written_to_ods_as_the_oracle_writes_them() -> Result<(), Box<dyn StdError>> {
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

/// A `#REF!` that no sheet goes before is a name that is not found when it is read, the error
/// of a reference that `LibreOffice` writes without the sheet is read with it, and a text or a
/// sheet name with the same letters is left as it is. Each case is the formula of the file, the
/// formula that is read and the formula that is written.
const REFERENCE_ERRORS: [(&str, &str, &str); 5] = [
    ("#REF!", "#ref!", "#ref!"),
    ("S1!#REF!+1", "S1!#REF!+1", "#REF!+1"),
    ("S1!#ref!", "S1!#ref!", "#REF!"),
    (
        "IF(1,\"#REF!\",#REF!)",
        "IF(1,\"#REF!\",#ref!)",
        "IF(1,\"#REF!\",#ref!)",
    ),
    ("#Ref!&\"x\"", "#Ref!&\"x\"", "#Ref!&\"x\""),
];

/// The workbook that is read from a column with the formulas of `REFERENCE_ERRORS`.
fn read_reference_errors() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let mut rows = String::new();
    for (index, (input, _, _)) in REFERENCE_ERRORS.iter().enumerate() {
        let row = index + 1;
        let input = input.replace('&', "&amp;").replace('"', "&quot;");
        write!(
            rows,
            r#"<row r="{row}"><c r="A{row}"><f>{input}</f></c></row>"#
        )?;
    }
    Ok(sheetrs_xlsx::read(common::single_sheet_package_with(
        &rows, None, "",
    )?)?)
}

#[test]
fn reference_errors_are_read_as_libreoffice_reads_them() -> Result<(), Box<dyn StdError>> {
    let workbook = read_reference_errors()?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let mut loaded = Vec::new();
    for row in 0..u32::try_from(REFERENCE_ERRORS.len())? {
        let cell = sheet.get(sheetrs_core::CellPos { row, col: 0 });
        loaded.push(match cell.and_then(|cell| cell.formula) {
            Some(sheetrs_core::FormulaRef::Text(text)) => text.to_owned(),
            _ => String::new(),
        });
    }
    let expected: Vec<&str> = REFERENCE_ERRORS
        .iter()
        .map(|(_, loaded, _)| *loaded)
        .collect();
    assert_eq!(loaded, expected);
    Ok(())
}

#[test]
fn reference_errors_are_written_as_libreoffice_writes_them() -> Result<(), Box<dyn StdError>> {
    let workbook = read_reference_errors()?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let sheet = part(written.into_inner(), "xl/worksheets/sheet1.xml")?;
    let saved: Vec<String> = sheet
        .split("<f>")
        .skip(1)
        .filter_map(|rest| rest.split("</f>").next())
        .map(unescape)
        .collect();
    let expected: Vec<&str> = REFERENCE_ERRORS
        .iter()
        .map(|(_, _, saved)| *saved)
        .collect();
    assert_eq!(saved, expected);
    Ok(())
}
