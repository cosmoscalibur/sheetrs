//! The automatic filter of a sheet, in the model and in both formats, as the oracle keeps it
//! (`autofilter_observations.tsv`, made by `observe_autofilter.py`).

use std::error::Error as StdError;
use std::fmt::Write as _;
use std::fs;
use std::io::{Cursor, Write as _};

use sheetrs_core::Workbook;
use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

struct Observation {
    name: String,
    element: String,
    ods: String,
    xlsx: String,
}

fn observations() -> Result<Vec<Observation>, Box<dyn StdError>> {
    let text = fs::read_to_string(format!("{DATA}/autofilter_observations.tsv"))?;
    let mut found = Vec::new();
    for line in text.lines() {
        let mut fields = line.split('\t');
        let mut next = || fields.next().unwrap_or_default().to_owned();
        found.push(Observation {
            name: next(),
            element: next(),
            // The office writes the apostrophe of a sheet name as a reference to a character.
            ods: next().replace("&apos;", "'"),
            xlsx: next(),
        });
    }
    Ok(found)
}

fn cells() -> String {
    let mut out = String::new();
    for row in 1..=5 {
        let _ = write!(
            out,
            r#"<row r="{row}"><c r="A{row}" t="inlineStr"><is><t>{}</t></is></c><c r="B{row}"><v>{}</v></c></row>"#,
            "habca".chars().nth(row - 1).unwrap_or('x'),
            row * 10
        );
    }
    out
}

fn zip(parts: &[(&str, String)]) -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    for (name, content) in parts {
        writer.start_file(*name, options)?;
        writer.write_all(content.as_bytes())?;
    }
    Ok(writer.finish()?.into_inner())
}

fn xlsx_with(element: &str) -> Result<Vec<u8>, Box<dyn StdError>> {
    zip(&[
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)),
        ("xl/workbook.xml", format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#)),
        ("xl/_rels/workbook.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#)),
        ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{}</sheetData>{element}</worksheet>"#, cells())),
    ])
}

fn ods_with(ranges: &str) -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut rows = String::new();
    for row in 1..=5 {
        let _ = write!(
            rows,
            r#"<table:table-row><table:table-cell office:value-type="string"><text:p>{}</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="{}"/></table:table-row>"#,
            "habca".chars().nth(row - 1).unwrap_or('x'),
            row * 10
        );
    }
    zip(&[
        ("mimetype", "application/vnd.oasis.opendocument.spreadsheet".to_owned()),
        ("content.xml", format!(r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3"><office:body><office:spreadsheet><table:table table:name="S1">{rows}</table:table>{ranges}</office:spreadsheet></office:body></office:document-content>"#)),
        ("META-INF/manifest.xml", r#"<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#.to_owned()),
    ])
}

fn written_ods(workbook: &Workbook) -> Result<String, Box<dyn StdError>> {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(workbook, &mut bytes)?;
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes.into_inner()))?;
    let mut content = String::new();
    std::io::Read::read_to_string(&mut archive.by_name("content.xml")?, &mut content)?;
    let start = content.find("<table:database-ranges>");
    let end = content.find("</table:database-ranges>");
    Ok(match (start, end) {
        (Some(start), Some(end)) => {
            content[start..end + "</table:database-ranges>".len()].to_owned()
        }
        _ => String::new(),
    })
}

fn written_xlsx(workbook: &Workbook) -> Result<String, Box<dyn StdError>> {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut bytes)?;
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes.into_inner()))?;
    let mut sheet = String::new();
    std::io::Read::read_to_string(
        &mut archive.by_name("xl/worksheets/sheet1.xml")?,
        &mut sheet,
    )?;
    let start = sheet.find("<autoFilter");
    let end = sheet.find("</autoFilter>");
    Ok(match (start, end) {
        (Some(start), Some(end)) => sheet[start..end + "</autoFilter>".len()].to_owned(),
        _ => String::new(),
    })
}

/// The filter that the reader of XLSX makes of each element is the one that the office saves in ODS.
#[test]
fn xlsx_filters_become_the_ods_ones() -> Result<(), Box<dyn StdError>> {
    for observation in observations()? {
        let workbook = sheetrs_xlsx::read(Cursor::new(xlsx_with(&observation.element)?))?;
        // A workbook read from XLSX has no ODS package, so the ranges come from the model.
        assert_eq!(
            written_ods(&workbook)?,
            observation.ods,
            "{}",
            observation.name
        );
    }
    Ok(())
}

/// The filter that the reader of ODS makes of what the office saves is the one that the writer of
/// XLSX writes as the office does.
#[test]
fn ods_filters_become_the_xlsx_ones() -> Result<(), Box<dyn StdError>> {
    for observation in observations()? {
        // The office keeps a hidden button in the filter of the column, which no ODS file says.
        if hides_a_button(&observation.element) {
            continue;
        }
        let workbook = sheetrs_ods::read(Cursor::new(ods_with(&observation.ods)?))?;
        // A workbook read from ODS has no part of XLSX, so the element comes from the model.
        let expected = if observation.xlsx.ends_with("</autoFilter>")
            && !observation.xlsx.contains("filterColumn")
        {
            r#"<autoFilter ref="A1:B5"></autoFilter>"#.to_owned()
        } else {
            observation.xlsx.clone()
        };
        let written = written_xlsx(&workbook)?;
        // The office saves no condition for a filter that the model has none for.
        assert_eq!(written, expected, "{}", observation.name);
    }
    Ok(())
}

/// What the oracle makes of the files that the writers give a filter is what it makes of the source.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn written_filters_load_as_the_source() -> Result<(), Box<dyn StdError>> {
    use std::process::Command;
    assert_eq!(
        std::env::var("SHEETRS_ORACLE_RUNNER").as_deref(),
        Ok("local")
    );
    let directory = std::path::Path::new(env!("CARGO_TARGET_TMPDIR")).join("autofilter");
    fs::create_dir_all(&directory)?;
    let mut files = Vec::new();
    // For each file, the name of the variant and the file that the office has to treat as it does.
    let mut pairs: Vec<(String, usize, Option<usize>)> = Vec::new();
    let observations = observations()?;
    for observation in &observations {
        let workbook = sheetrs_xlsx::read(Cursor::new(xlsx_with(&observation.element)?))?;
        let xlsx_path = directory.join(format!("{}.xlsx", observation.name));
        sheetrs_xlsx::write(&workbook, fs::File::create(&xlsx_path)?)?;
        let ods_path = directory.join(format!("{}.ods", observation.name));
        sheetrs_ods::write(&workbook, fs::File::create(&ods_path)?)?;
        let reference = directory.join(format!("{}_reference.ods", observation.name));
        fs::write(&reference, ods_with(&observation.ods)?)?;
        files.extend([xlsx_path, ods_path, reference]);
        let base = files.len() - 3;
        pairs.push((observation.name.clone(), base, None));
        pairs.push((observation.name.clone(), base + 1, Some(base + 2)));
    }
    let output = directory.join("dump.tsv");
    let result = Command::new("python3")
        .arg(concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../sheetrs-testkit/oracle/dump_filters.py"
        ))
        .arg(&output)
        .args(&files)
        .output()?;
    assert!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    let text = fs::read_to_string(&output)?;
    let dumps: Vec<String> = text
        .lines()
        .map(|line| {
            line.split_once('\t')
                .map_or("", |pair| pair.1)
                .replace("&apos;", "'")
        })
        .collect();
    let mut differences = Vec::new();
    for (index, (name, written, reference)) in pairs.iter().enumerate() {
        // A file of XLSX is saved as the source is; a file of ODS as the reference file is, which
        // the office applies a filter to when it loads it.
        let expected = match reference {
            None => observations[index / 2].ods.clone(),
            Some(other) => dumps[*other].clone(),
        };
        // The office does not load the reference file of the greatest values (a file of its own
        // that holds the same filter).
        if expected == "NOT LOADED" {
            continue;
        }
        if dumps[*written] != expected {
            differences.push(format!(
                "{name} ({}): {}\n  expected {expected}",
                files[*written].display(),
                dumps[*written]
            ));
        }
    }
    assert!(differences.is_empty(), "{}", differences.join("\n"));
    Ok(())
}

fn hides_a_button(element: &str) -> bool {
    element.contains("hiddenButton") || element.contains("showButton")
}

#[test]
fn hidden_buttons_are_written_as_the_office_writes_them() -> Result<(), Box<dyn StdError>> {
    for observation in observations()? {
        if !hides_a_button(&observation.element) {
            continue;
        }
        let workbook = sheetrs_xlsx::read(Cursor::new(xlsx_with(&observation.element)?))?;
        // A package keeps its own element: the filter is written from a workbook without one.
        let filter = workbook
            .sheet("S1")
            .and_then(|sheet| sheet.autofilter().cloned())
            .ok_or("no filter")?;
        let mut plain = Workbook::new();
        plain.sheet_builder("S1").finish();
        plain.set_sheet_autofilter(0, filter);
        assert_eq!(
            written_xlsx(&plain)?,
            observation.xlsx,
            "{}",
            observation.name
        );
    }
    Ok(())
}

#[test]
fn a_filter_without_buttons_is_written_with_the_one_of_each_column_hidden()
-> Result<(), Box<dyn StdError>> {
    let ranges = r#"<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="'S1'.A1:'S1'.B5"/></table:database-ranges>"#;
    let workbook = sheetrs_ods::read(Cursor::new(ods_with(ranges)?))?;
    assert_eq!(
        written_xlsx(&workbook)?,
        r#"<autoFilter ref="A1:B5"><filterColumn colId="0" hiddenButton="1"></filterColumn><filterColumn colId="1" hiddenButton="1"></filterColumn></autoFilter>"#
    );
    Ok(())
}
