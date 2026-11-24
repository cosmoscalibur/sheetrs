//! The validations that the writers give a package, loaded in the oracle: the oracle has to read the
//! same validations from what is written as from the source.

use std::collections::BTreeMap;
use std::error::Error as StdError;
use std::fmt::Write as _;
use std::fs;
use std::io::{Cursor, Write as _};
use std::path::{Path, PathBuf};
use std::process::Command;

use sheetrs_core::{
    CellPos, ListDisplay, Validation, ValidationKind, ValidationOperator, Workbook,
};
use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

mod common;
use common::{
    package, package_of_one_sheet, rels_xml, single_sheet_package_with, workbook_xml, worksheet_xml,
};

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");
const ORACLE_DIR: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/oracle");
const WORK: &str = env!("CARGO_TARGET_TMPDIR");

type Dump = BTreeMap<(u32, u32, u32), String>;

/// What the oracle has as the validation of each cell of the first `rows` rows of `file`.
fn dump(file: &Path, rows: u32) -> Result<Dump, Box<dyn StdError>> {
    assert_eq!(
        std::env::var("SHEETRS_ORACLE_RUNNER").as_deref(),
        Ok("local"),
        "the oracle runs in the container of the project: start this with scripts/run.sh"
    );
    let output = file.with_extension("validations.tsv");
    let result = Command::new("python3")
        .arg(format!("{ORACLE_DIR}/dump_validations.py"))
        .arg(file)
        .arg(&output)
        .arg(rows.to_string())
        .output()?;
    assert!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    let mut found = Dump::new();
    for line in fs::read_to_string(&output)?.lines() {
        let mut fields = line.splitn(4, '\t');
        let mut number =
            || -> Result<u32, Box<dyn StdError>> { Ok(fields.next().ok_or("a field")?.parse()?) };
        let key = (number()?, number()?, number()?);
        found.insert(key, fields.next().unwrap_or_default().to_owned());
    }
    Ok(found)
}

fn xlsx_with(fragment: &str) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let sheet = worksheet_xml(r#"<row r="1"><c r="A1"><v>5</v></c></row>"#)
        .replace("</worksheet>", &format!("{fragment}</worksheet>"));
    package(&[
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{}/officeDocument" Target="xl/workbook.xml"/>"#,
                common::REL_NS
            )),
        ),
        (
            "xl/workbook.xml",
            workbook_xml(r#"<sheet name="S1" sheetId="1" r:id="rId1"/>"#, ""),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{}/worksheet" Target="worksheets/sheet1.xml"/>"#,
                common::REL_NS
            )),
        ),
        ("xl/worksheets/sheet1.xml", sheet),
    ])
}

fn to_ods(workbook: &Workbook, path: &Path) -> Result<(), Box<dyn StdError>> {
    sheetrs_ods::write(workbook, fs::File::create(path)?)?;
    Ok(())
}

fn to_xlsx(workbook: &Workbook, path: &Path) -> Result<(), Box<dyn StdError>> {
    sheetrs_xlsx::write(workbook, fs::File::create(path)?)?;
    Ok(())
}

fn directory(name: &str) -> Result<PathBuf, Box<dyn StdError>> {
    let path = Path::new(WORK).join(name);
    fs::create_dir_all(&path)?;
    Ok(path)
}

/// The properties of a line of the dump, without the operator of the validations that have none:
/// the oracle gives a list the operator it was loaded with.
fn properties(line: &str) -> Vec<&str> {
    let fields: Vec<&str> = line.split('\t').collect();
    let plain = fields
        .first()
        .is_some_and(|kind| ["type=LIST", "type=CUSTOM", "type=ANY"].contains(kind));
    fields
        .into_iter()
        .filter(|field| !(plain && field.starts_with("operator=")))
        .collect()
}

fn assert_same(what: &str, expected: &Dump, found: &Dump) {
    assert!(!expected.is_empty(), "{what}: the source has no validation");
    let mut differences = Vec::new();
    for key in expected.keys().chain(found.keys()) {
        let (left, right) = (expected.get(key), found.get(key));
        let (left, right) = (
            left.map(|line| properties(line)),
            right.map(|line| properties(line)),
        );
        if left != right {
            differences.push(format!("{key:?}\n  source {left:?}\n  written {right:?}"));
        }
    }
    differences.dedup();
    assert!(
        differences.is_empty(),
        "{what}: {} cells differ, the first ones:\n{}",
        differences.len(),
        differences
            .iter()
            .take(4)
            .cloned()
            .collect::<Vec<_>>()
            .join("\n")
    );
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn written_validations_read_as_the_source() -> Result<(), Box<dyn StdError>> {
    let dir = directory("validation_oracle")?;
    let fragment = fs::read_to_string(format!("{DATA}/validation_sheet.xml"))?;
    let source = dir.join("source.xlsx");
    fs::write(&source, xlsx_with(&fragment)?.into_inner())?;
    let expected = dump(&source, 30)?;

    let workbook = sheetrs_xlsx::read(fs::File::open(&source)?)?;
    // XLSX to ODS: the sheet has no part of ODS, so the writer builds the validations.
    let ods = dir.join("written.ods");
    to_ods(&workbook, &ods)?;
    assert_same("xlsx to ods", &expected, &dump(&ods, 30)?);
    // ODS to XLSX: the model of the file just written.
    let from_ods = sheetrs_ods::read(fs::File::open(&ods)?)?;
    let xlsx = dir.join("through_ods.xlsx");
    to_xlsx(&from_ods, &xlsx)?;
    assert_same("ods to xlsx", &expected, &dump(&xlsx, 30)?);
    // The package that was read keeps what it had.
    let again = dir.join("again.xlsx");
    to_xlsx(&workbook, &again)?;
    assert_same("xlsx to xlsx", &expected, &dump(&again, 30)?);
    Ok(())
}

fn validation(areas: Vec<(CellPos, CellPos)>, kind: ValidationKind) -> Validation {
    let mut validation = Validation::new(areas, kind);
    "1".clone_into(&mut validation.first);
    "9".clone_into(&mut validation.second);
    validation.allow_blank = true;
    validation.error.shown = true;
    "Title".clone_into(&mut validation.error.title);
    "first\nsecond".clone_into(&mut validation.error.message);
    validation
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn empty_validated_cells_and_big_areas_are_written() -> Result<(), Box<dyn StdError>> {
    let dir = directory("validation_oracle_areas")?;
    let at = |row, col| CellPos { row, col };
    let mut workbook = Workbook::new();
    for name in ["First", "Second"] {
        let mut builder = workbook.sheet_builder(name);
        builder.set(
            at(2, 1),
            &sheetrs_core::Cell {
                value: sheetrs_core::Value::Number(3.0),
                formula: None,
                stale: false,
            },
        )?;
        let wide = if name == "First" {
            // A whole column, a block across cells that hold values and empty ones, and a
            // block that overlaps the column, where the later validation applies.
            vec![
                validation(vec![(at(0, 0), at(1_048_575, 0))], ValidationKind::Whole),
                validation(vec![(at(1, 0), at(4, 3))], ValidationKind::Decimal),
                validation(vec![(at(100, 2), at(100, 5)), (at(110, 0), at(112, 0))], {
                    ValidationKind::TextLength
                }),
            ]
        } else {
            let mut list = validation(vec![(at(0, 3), at(3, 3))], ValidationKind::List);
            list.items = vec!["a".to_owned(), "b \"q\"".to_owned()];
            list.first = String::new();
            list.second = String::new();
            list.show_list = ListDisplay::Sorted;
            let mut hidden = validation(vec![(at(5, 5), at(5, 5))], ValidationKind::List);
            hidden.first = "$A$1:$A$3".to_owned();
            hidden.second = String::new();
            hidden.show_list = ListDisplay::Hidden;
            hidden.input.shown = true;
            hidden.input.title = "In".to_owned();
            hidden.input.message = "Pick".to_owned();
            let mut custom = validation(vec![(at(7, 1), at(9, 2))], ValidationKind::Custom);
            custom.first = "B8>2".to_owned();
            custom.second = String::new();
            let mut between = validation(vec![(at(12, 0), at(12, 0))], ValidationKind::Date);
            between.operator = ValidationOperator::NotBetween;
            vec![list, hidden, custom, between]
        };
        for validation in wide {
            builder.add_validation(validation);
        }
        builder.finish();
    }
    let reference = dir.join("model.xlsx");
    to_xlsx(&workbook, &reference)?;
    let expected = dump(&reference, 130)?;
    let ods = dir.join("model.ods");
    to_ods(&workbook, &ods)?;
    let found = dump(&ods, 130)?;
    // XLSX has no sorted list: the oracle reads it as unsorted there.
    let unsorted = |dump: &Dump| -> Dump {
        dump.iter()
            .map(|(key, line)| (*key, line.replace("show_list=2", "show_list=1")))
            .collect()
    };
    assert_same("model to ods", &unsorted(&expected), &unsorted(&found));
    assert!(found.values().any(|line| line.ends_with("show_list=2")));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn display_list_values_read_as_the_oracle() -> Result<(), Box<dyn StdError>> {
    let dir = directory("validation_oracle_display")?;
    let values = [
        None,
        Some("none"),
        Some("no"),
        Some("unsorted"),
        Some("sort-ascending"),
        Some("bogus"),
    ];
    let mut definitions = String::new();
    let mut rows = String::new();
    for (index, value) in values.iter().enumerate() {
        let attribute = value
            .map(|text| format!(r#" table:display-list="{text}""#))
            .unwrap_or_default();
        let _ = write!(
            definitions,
            r#"<table:content-validation table:name="v{index}" table:condition="of:cell-content-is-in-list(&quot;a&quot;;&quot;b&quot;)"{attribute} table:base-cell-address="S1.A1"/>"#
        );
        let _ = write!(
            rows,
            r#"<table:table-row><table:table-cell table:content-validation-name="v{index}"/></table:table-row>"#
        );
    }
    let content = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.3"><office:body><office:spreadsheet><table:content-validations>{definitions}</table:content-validations><table:table table:name="S1">{rows}</table:table></office:spreadsheet></office:body></office:document-content>"#
    );
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    writer.start_file("mimetype", stored)?;
    writer.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    writer.start_file("content.xml", stored)?;
    writer.write_all(content.as_bytes())?;
    writer.start_file("META-INF/manifest.xml", stored)?;
    writer.write_all(br#"<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#)?;
    let bytes = writer.finish()?.into_inner();
    let path = dir.join("display.ods");
    fs::write(&path, &bytes)?;
    let oracle = dump(&path, 10)?;
    let workbook = sheetrs_ods::read(Cursor::new(bytes))?;
    let read = workbook
        .sheets()
        .next()
        .ok_or("a sheet")?
        .validations()
        .to_vec();
    for (index, _) in values.iter().enumerate() {
        let row = u32::try_from(index)?;
        let line = oracle.get(&(0, row, 0)).ok_or("a line")?;
        let expected = if line.ends_with("show_list=0") {
            ListDisplay::Hidden
        } else if line.ends_with("show_list=2") {
            ListDisplay::Sorted
        } else {
            ListDisplay::Unsorted
        };
        let found = read
            .iter()
            .find(|validation| validation.covers(CellPos { row, col: 0 }))
            .ok_or("a validation")?;
        assert_eq!(found.show_list, expected, "{:?}", values[index]);
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn ext_validations_cover_the_cells_the_oracle_reads() -> Result<(), Box<dyn StdError>> {
    let dir = directory("validation_oracle_ext")?;
    let source = dir.join("ext.xlsx");
    let ext = fs::read_to_string(format!("{DATA}/validation_ext.xml"))?;
    fs::write(&source, xlsx_with(&ext)?.into_inner())?;
    let oracle = dump(&source, 30)?;
    let workbook = sheetrs_xlsx::read(fs::File::open(&source)?)?;
    let validations = workbook.sheets().next().ok_or("a sheet")?.validations();
    let mut cells = Vec::new();
    for row in 0..30 {
        for col in 0..12 {
            let pos = CellPos { row, col };
            if let Some(validation) = validations.iter().find(|v| v.covers(pos)) {
                let kind = match validation.kind {
                    ValidationKind::List => "type=LIST",
                    ValidationKind::Whole => "type=WHOLE",
                    _ => "other",
                };
                cells.push(((0, row, col), kind));
            }
        }
    }
    let seen: Vec<_> = oracle
        .iter()
        .map(|(key, line)| (*key, line.split('\t').next().unwrap_or_default()))
        .collect();
    assert_eq!(
        cells.iter().map(|(key, _)| *key).collect::<Vec<_>>(),
        seen.iter().map(|(key, _)| *key).collect::<Vec<_>>()
    );
    for ((_, ours), (_, theirs)) in cells.iter().zip(&seen) {
        assert_eq!(ours, theirs);
    }
    assert_eq!(cells.len(), 4);
    Ok(())
}

#[test]
fn written_ods_reads_back_the_validations() -> Result<(), Box<dyn StdError>> {
    // The shared helpers of the tests that this file does not use.
    let _ = (single_sheet_package_with, package_of_one_sheet);
    let fragment = fs::read_to_string(format!("{DATA}/validation_sheet.xml"))?;
    let workbook = sheetrs_xlsx::read(xlsx_with(&fragment)?)?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let again = sheetrs_ods::read(Cursor::new(bytes.into_inner()))?;
    let validations = |book: &Workbook| {
        book.sheets()
            .next()
            .map(|sheet| sheet.validations().to_vec())
            .unwrap_or_default()
    };
    let (written, source) = (validations(&again), validations(&workbook));
    assert_eq!(written.len(), source.len());
    for (found, expected) in written.iter().zip(&source) {
        // The limits are in the grammar of each file, and a validation of any value has no use
        // for the empty cells that its default differs on.
        let plain = |validation: &Validation| Validation {
            first: String::new(),
            second: String::new(),
            allow_blank: validation.allow_blank || validation.kind == ValidationKind::Any,
            ..validation.clone()
        };
        assert_eq!(plain(found), plain(expected), "{:?}", expected.areas);
    }
    Ok(())
}
