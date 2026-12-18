//! Data validations read from XLSX and from ODS as the oracle reads them, and written back.

use std::error::Error as StdError;
use std::fmt::Write as _;
use std::fs;
use std::io::{Cursor, Write as _};

use sheetrs_core::{
    AlertStyle, CellPos, ListDisplay, Validation, ValidationKind, ValidationOperator, Workbook,
};
use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

mod common;
use common::{
    package, package_of_one_sheet, rels_xml, single_sheet_package_with, workbook_xml, worksheet_xml,
};

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

fn at(name: &str) -> CellPos {
    let letters: String = name.chars().take_while(char::is_ascii_alphabetic).collect();
    let row: u32 = name[letters.len()..].parse().expect("a row");
    let col = letters
        .bytes()
        .fold(0, |col, letter| col * 26 + u32::from(letter - b'A') + 1);
    CellPos {
        row: row - 1,
        col: col - 1,
    }
}

fn xlsx(fragment: &str) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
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

/// The cell of each validation of the oracle's file and what it reported for it.
/// What the oracle reported for a cell, as pairs of the property and its value.
type Reported = Vec<(String, String)>;

fn observations() -> Result<Vec<(String, Reported)>, Box<dyn StdError>> {
    let text = fs::read_to_string(format!("{DATA}/validation_observations.tsv"))?;
    Ok(text
        .lines()
        .filter_map(|line| line.strip_prefix("read "))
        .map(|line| {
            let mut fields = line.split('\t');
            let cell = fields.next().unwrap_or_default().to_owned();
            let pairs = fields
                .filter_map(|field| field.split_once('='))
                .map(|(key, value)| (key.to_owned(), value.to_owned()))
                .collect();
            (cell, pairs)
        })
        .collect())
}

fn quoted(text: &str) -> String {
    format!("{text:?}").replace('"', "'")
}

/// What the oracle reports for a validation of this model, in the oracle's words.
fn as_reported(validation: &Validation) -> Vec<(String, String)> {
    let kind = match validation.kind {
        ValidationKind::Any => "ANY",
        ValidationKind::Whole => "WHOLE",
        ValidationKind::Decimal => "DECIMAL",
        ValidationKind::Date => "DATE",
        ValidationKind::Time => "TIME",
        ValidationKind::TextLength => "TEXT_LEN",
        ValidationKind::List => "LIST",
        ValidationKind::Custom => "CUSTOM",
    };
    let operator = match validation.operator {
        ValidationOperator::Between => "BETWEEN",
        ValidationOperator::NotBetween => "NOT_BETWEEN",
        ValidationOperator::Equal => "EQUAL",
        ValidationOperator::NotEqual => "NOT_EQUAL",
        ValidationOperator::Less => "LESS",
        ValidationOperator::LessEqual => "LESS_EQUAL",
        ValidationOperator::Greater => "GREATER",
        ValidationOperator::GreaterEqual => "GREATER_EQUAL",
    };
    let first = if validation.items.is_empty() {
        validation.first.clone()
    } else {
        validation
            .items
            .iter()
            .map(|item| format!("\"{item}\""))
            .collect::<Vec<_>>()
            .join(";")
    };
    let alert = match validation.error.style {
        AlertStyle::Stop => "STOP",
        AlertStyle::Warning => "WARNING",
        AlertStyle::Information => "INFO",
    };
    let flag = |value: bool| if value { "True" } else { "False" }.to_owned();
    let mut found = vec![
        ("type".to_owned(), kind.to_owned()),
        ("f1".to_owned(), first),
        ("f2".to_owned(), validation.second.clone()),
        ("alert".to_owned(), alert.to_owned()),
        ("show_error".to_owned(), flag(validation.error.shown)),
        ("title".to_owned(), quoted(&validation.error.title)),
        ("message".to_owned(), quoted(&validation.error.message)),
        ("ignore_blank".to_owned(), flag(validation.allow_blank)),
        ("show_input".to_owned(), flag(validation.input.shown)),
        ("input_title".to_owned(), quoted(&validation.input.title)),
        (
            "input_message".to_owned(),
            quoted(&validation.input.message),
        ),
        (
            "show_list".to_owned(),
            match validation.show_list {
                ListDisplay::Hidden => "0",
                ListDisplay::Unsorted => "1",
                ListDisplay::Sorted => "2",
            }
            .to_owned(),
        ),
    ];
    if !matches!(
        validation.kind,
        ValidationKind::Any | ValidationKind::List | ValidationKind::Custom
    ) {
        found.push(("operator".to_owned(), operator.to_owned()));
    }
    found
}

/// Whether the model agrees with the oracle on everything the oracle reported for the cell.
/// A limit the oracle shows as `0` is one the file does not have; the operators that have a
/// single limit have no second one.
fn agree(model: &[(String, String)], oracle: &[(String, String)]) -> Vec<String> {
    let mut differences = Vec::new();
    for (key, expected) in oracle {
        let found = model.iter().find(|(name, _)| name == key).map(|(_, v)| v);
        let ok = match (key.as_str(), found) {
            ("f1" | "f2", Some(found)) => {
                found == expected || (found.is_empty() && expected == "0")
            }
            // The oracle reports an operator for the types that have none.
            ("operator", None) => true,
            (_, Some(found)) => found == expected,
            (_, None) => false,
        };
        if !ok {
            differences.push(format!("{key}: oracle {expected:?}, model {found:?}"));
        }
    }
    differences
}

fn validations_of(workbook: &Workbook) -> Vec<Validation> {
    workbook
        .sheets()
        .next()
        .map(|sheet| sheet.validations().to_vec())
        .unwrap_or_default()
}

fn is_any_without_a_prompt(reported: &[(String, String)]) -> bool {
    reported
        .iter()
        .any(|(key, value)| key == "type" && value == "ANY")
        && !reported
            .iter()
            .any(|(key, value)| key == "show_input" && value == "True")
}

fn validations_of_the_sheet() -> Result<Vec<Validation>, Box<dyn StdError>> {
    let fragment = fs::read_to_string(format!("{DATA}/validation_sheet.xml"))?;
    let workbook = sheetrs_xlsx::read(xlsx(&fragment)?)?;
    Ok(validations_of(&workbook))
}

#[test]
fn a_validation_of_any_value_without_a_prompt_is_not_kept() -> Result<(), Box<dyn StdError>> {
    let validations = validations_of_the_sheet()?;
    for (cell, reported) in observations()? {
        if is_any_without_a_prompt(&reported) {
            let covering = validations
                .iter()
                .find(|validation| validation.covers(at(&cell)));
            assert!(covering.is_none(), "{cell}");
        }
    }
    Ok(())
}

#[test]
fn the_validations_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    let validations = validations_of_the_sheet()?;
    for (cell, reported) in observations()? {
        if is_any_without_a_prompt(&reported) {
            continue;
        }
        let covering = validations
            .iter()
            .find(|validation| validation.covers(at(&cell)));
        let found = covering.unwrap_or_else(|| panic!("{cell} has no validation"));
        let differences = agree(&as_reported(found), &reported);
        assert!(differences.is_empty(), "{cell}: {differences:?}");
    }
    Ok(())
}

#[test]
fn the_observations_check_at_least_twenty_validations() -> Result<(), Box<dyn StdError>> {
    let checked = observations()?
        .iter()
        .filter(|(_, reported)| !is_any_without_a_prompt(reported))
        .count();
    assert!(checked >= 20, "{checked}");
    Ok(())
}

/// One of the validations covers three cells in two areas.
#[test]
fn a_validation_reads_all_its_areas() -> Result<(), Box<dyn StdError>> {
    let fragment = fs::read_to_string(format!("{DATA}/validation_sheet.xml"))?;
    let validations = validations_of(&sheetrs_xlsx::read(xlsx(&fragment)?)?);
    let wide = validations
        .iter()
        .find(|validation| validation.covers(at("C12")))
        .expect("C12");
    assert_eq!(
        wide.areas,
        vec![(at("A12"), at("A13")), (at("C12"), at("C12"))]
    );
    Ok(())
}

#[test]
fn validations_survive_writing_the_package() -> Result<(), Box<dyn StdError>> {
    let fragment = fs::read_to_string(format!("{DATA}/validation_sheet.xml"))?;
    let workbook = sheetrs_xlsx::read(xlsx(&fragment)?)?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    written.set_position(0);
    let again = sheetrs_xlsx::read(written.clone())?;
    assert_eq!(validations_of(&again), validations_of(&workbook));
    Ok(())
}

#[test]
fn the_written_package_carries_the_validations_once() -> Result<(), Box<dyn StdError>> {
    let fragment = fs::read_to_string(format!("{DATA}/validation_sheet.xml"))?;
    let workbook = sheetrs_xlsx::read(xlsx(&fragment)?)?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    written.set_position(0);
    let mut archive = zip::ZipArchive::new(written)?;
    let mut sheet = String::new();
    std::io::Read::read_to_string(
        &mut archive.by_name("xl/worksheets/sheet1.xml")?,
        &mut sheet,
    )?;
    assert_eq!(sheet.matches("<dataValidations").count(), 1);
    Ok(())
}

/// The `table:content-validations` element and the cells of the file that the oracle saved in ODS.
fn ods(definitions: &str) -> Result<Vec<u8>, Box<dyn StdError>> {
    // The cell that each definition covers, in the layout of the oracle's file.
    let cells = [
        ("val1", "A1"),
        ("val2", "A2"),
        ("val3", "A3"),
        ("val4", "A4"),
        ("val5", "A5"),
        ("val6", "A6"),
        ("val7", "A7"),
        ("val8", "A8"),
        ("val9", "A9"),
        ("val10", "A10"),
        ("val11", "A11"),
        ("val12", "A12"),
        ("val12", "A13"),
        ("val12", "C12"),
        ("val13", "A14"),
        ("val14", "A15"),
        ("val15", "A16"),
        ("val16", "A17"),
        ("val17", "A18"),
        ("val18", "A19"),
        ("val19", "A20"),
        ("val20", "A21"),
    ];
    let mut rows = String::new();
    for row in 1..=21 {
        rows.push_str("<table:table-row>");
        let in_row: Vec<_> = cells
            .iter()
            .filter(|(_, cell)| at(cell).row + 1 == row)
            .collect();
        let mut next = 0;
        for (name, cell) in in_row {
            let col = at(cell).col;
            if col > next {
                let _ = write!(
                    rows,
                    r#"<table:table-cell table:number-columns-repeated="{}"/>"#,
                    col - next
                );
            }
            let _ = write!(
                rows,
                r#"<table:table-cell table:content-validation-name="{name}"/>"#
            );
            next = col + 1;
        }
        rows.push_str("</table:table-row>");
    }
    let content = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3"><office:body><office:spreadsheet>{definitions}<table:table table:name="S1">{rows}</table:table></office:spreadsheet></office:body></office:document-content>"#
    );
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    writer.start_file("mimetype", stored)?;
    writer.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    writer.start_file("content.xml", stored)?;
    writer.write_all(content.as_bytes())?;
    Ok(writer.finish()?.into_inner())
}

/// What the oracle saved in ODS for the validations of the file it read from XLSX.
fn saved_definitions() -> Result<String, Box<dyn StdError>> {
    let text = fs::read_to_string(format!("{DATA}/validation_observations.tsv"))?;
    text.lines()
        .find_map(|line| line.strip_prefix("saved ods\t<table:content-validations>"))
        .map(|rest| format!("<table:content-validations>{rest}"))
        .ok_or_else(|| "no definitions saved".into())
}

/// The validation without what the two files do not say alike: the limits are in the grammar of
/// each file, and a validation of any value has no use for the empty cells that its default
/// differs on (`false` in XLSX, `true` in ODS).
fn normalized(validation: &Validation) -> Validation {
    Validation {
        first: String::new(),
        second: String::new(),
        allow_blank: validation.allow_blank || validation.kind == ValidationKind::Any,
        ..validation.clone()
    }
}

fn xlsx_and_ods_validations() -> Result<(Vec<Validation>, Vec<Validation>), Box<dyn StdError>> {
    let fragment = fs::read_to_string(format!("{DATA}/validation_sheet.xml"))?;
    let from_xlsx = validations_of(&sheetrs_xlsx::read(xlsx(&fragment)?)?);
    let from_ods = validations_of(&sheetrs_ods::read(Cursor::new(
        ods(&saved_definitions()?)?,
    ))?);
    Ok((from_xlsx, from_ods))
}

#[test]
fn the_xlsx_validations_are_at_least_twenty() -> Result<(), Box<dyn StdError>> {
    let (from_xlsx, _) = xlsx_and_ods_validations()?;
    assert!(from_xlsx.len() >= 20, "{}", from_xlsx.len());
    Ok(())
}

#[test]
fn the_ods_file_has_as_many_validations_as_the_xlsx_one() -> Result<(), Box<dyn StdError>> {
    let (from_xlsx, from_ods) = xlsx_and_ods_validations()?;
    assert_eq!(from_ods.len(), from_xlsx.len());
    Ok(())
}

#[test]
fn ods_validations_equal_xlsx_ones() -> Result<(), Box<dyn StdError>> {
    // The limits are in the grammar of each file: `ods_validations_written_to_xlsx` compares them.
    let (from_xlsx, from_ods) = xlsx_and_ods_validations()?;
    for (ods, xlsx) in from_ods.iter().zip(&from_xlsx) {
        assert_eq!(normalized(ods), normalized(xlsx), "{:?}", xlsx.areas);
    }
    Ok(())
}

fn written_and_saved_validations() -> Result<(Vec<Validation>, Vec<Validation>), Box<dyn StdError>>
{
    let fragment = fs::read_to_string(format!("{DATA}/validation_sheet.xml"))?;
    let workbook = sheetrs_xlsx::read(xlsx(&fragment)?)?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let written = validations_of(&sheetrs_ods::read(Cursor::new(bytes.into_inner()))?);
    let saved = validations_of(&sheetrs_ods::read(Cursor::new(
        ods(&saved_definitions()?)?,
    ))?);
    Ok((written, saved))
}

/// What the writer of ODS makes of the validations of a workbook read from XLSX is what the office
/// saved in ODS for the same validations, limits included: both are read by the reader of ODS.
#[test]
fn the_ods_that_the_office_saved_holds_at_least_twenty_validations() -> Result<(), Box<dyn StdError>>
{
    let (_, saved) = written_and_saved_validations()?;
    assert!(saved.len() >= 20, "{}", saved.len());
    Ok(())
}

#[test]
fn the_written_ods_holds_as_many_validations_as_the_one_the_office_saved()
-> Result<(), Box<dyn StdError>> {
    let (written, saved) = written_and_saved_validations()?;
    assert_eq!(written.len(), saved.len());
    Ok(())
}

#[test]
fn written_ods_reads_as_the_ods_that_the_office_saved() -> Result<(), Box<dyn StdError>> {
    let (written, saved) = written_and_saved_validations()?;
    // A validation of any value has no use for the empty cells, which its default differs on.
    let blank = |validation: &Validation| Validation {
        allow_blank: validation.allow_blank || validation.kind == ValidationKind::Any,
        ..validation.clone()
    };
    for (found, expected) in written.iter().zip(&saved) {
        assert_eq!(blank(found), blank(expected), "{:?}", expected.areas);
    }
    Ok(())
}

#[test]
fn ods_validations_written_to_xlsx() -> Result<(), Box<dyn StdError>> {
    let workbook = sheetrs_ods::read(Cursor::new(ods(&saved_definitions()?)?))?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    written.set_position(0);
    let again = sheetrs_xlsx::read(written)?;
    let fragment = fs::read_to_string(format!("{DATA}/validation_sheet.xml"))?;
    let reference = validations_of(&sheetrs_xlsx::read(xlsx(&fragment)?)?);
    // Through ODS and back, the validations are those of the file that was read from XLSX, with the
    // formulas in the grammar of XLSX.
    let normal = |validations: &[Validation]| -> Vec<Validation> {
        validations
            .iter()
            .map(|validation| Validation {
                first: validation.first.clone(),
                second: validation.second.clone(),
                ..normalized(validation)
            })
            .collect()
    };
    assert_eq!(normal(&validations_of(&again)), normal(&reference));
    Ok(())
}

#[test]
fn package_without_validations_has_none() -> Result<(), Box<dyn StdError>> {
    let rows = r#"<row r="1"><c r="A1"><v>1</v></c></row>"#;
    for package in [
        single_sheet_package_with(rows, None, "")?,
        package_of_one_sheet(rows, None, "", Some("Microsoft Excel"), "")?,
    ] {
        assert_eq!(validations_of(&sheetrs_xlsx::read(package)?), []);
    }
    Ok(())
}

/// The validations of `extLst`, which Excel writes for the ones that refer to other sheets, and
/// that the oracle reads (`validation_ext.xml`).
#[test]
fn ext_list_holds_the_validations_of_other_sheets() -> Result<(), Box<dyn StdError>> {
    let ext = fs::read_to_string(format!("{DATA}/validation_ext.xml"))?;
    let workbook = sheetrs_xlsx::read(xlsx(&ext)?)?;
    assert_eq!(validations_of(&workbook).len(), 2);
    Ok(())
}

fn the_ext_list_validation() -> Result<Validation, Box<dyn StdError>> {
    let ext = fs::read_to_string(format!("{DATA}/validation_ext.xml"))?;
    Ok(validations_of(&sheetrs_xlsx::read(xlsx(&ext)?)?).remove(0))
}

#[test]
fn an_ext_list_validation_is_a_list_with_its_range_and_blanks() -> Result<(), Box<dyn StdError>> {
    let list = the_ext_list_validation()?;
    assert_eq!(
        (list.kind, list.first.as_str(), list.allow_blank),
        (ValidationKind::List, "S2!$A$1:$A$3", true)
    );
    Ok(())
}

#[test]
fn an_ext_list_validation_reads_its_areas() -> Result<(), Box<dyn StdError>> {
    let list = the_ext_list_validation()?;
    assert_eq!(list.areas, vec![(at("A3"), at("A3")), (at("B3"), at("B4"))]);
    Ok(())
}

#[test]
fn an_ext_list_validation_shows_its_input_and_error_messages() -> Result<(), Box<dyn StdError>> {
    let list = the_ext_list_validation()?;
    assert!(list.input.shown && list.error.shown);
    Ok(())
}

#[test]
fn an_ext_list_whole_number_validation_is_read() -> Result<(), Box<dyn StdError>> {
    let ext = fs::read_to_string(format!("{DATA}/validation_ext.xml"))?;
    let validations = validations_of(&sheetrs_xlsx::read(xlsx(&ext)?)?);
    let whole = &validations[1];
    assert_eq!(
        (
            whole.kind,
            whole.operator,
            whole.first.as_str(),
            whole.second.as_str(),
            whole.error.style
        ),
        (
            ValidationKind::Whole,
            ValidationOperator::Between,
            "S2!$A$1",
            "10",
            AlertStyle::Warning
        )
    );
    Ok(())
}

#[test]
fn an_ext_list_whole_number_validation_covers_its_cell() -> Result<(), Box<dyn StdError>> {
    let ext = fs::read_to_string(format!("{DATA}/validation_ext.xml"))?;
    let validations = validations_of(&sheetrs_xlsx::read(xlsx(&ext)?)?);
    let whole = &validations[1];
    assert_eq!(whole.areas, vec![(at("A5"), at("A5"))]);
    Ok(())
}
