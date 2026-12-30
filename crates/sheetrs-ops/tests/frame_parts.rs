//! What a sheet holds around its cells follows deleted and inserted lines as the oracle saves it.

use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;
use std::io::{Cursor, Read, Write};

use quick_xml::events::{BytesStart, Event};
use sheetrs_ops::{ColumnsRef, Operation, RowsRef};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const SHEET: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/frame_lines_sheet.xml"
));
const OBSERVED: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/frame_lines_parts.tsv"
));

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const TYPES: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";

/// The package of `observe_frame_parts.py`.
fn package() -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\
                 <Default Extension=\"rels\" \
                 ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\
                 <Default Extension=\"xml\" ContentType=\"application/xml\"/>\
                 <Override PartName=\"/xl/workbook.xml\" ContentType=\"{TYPES}.sheet.main+xml\"/>\
                 <Override PartName=\"/xl/worksheets/sheet1.xml\" \
                 ContentType=\"{TYPES}.worksheet+xml\"/></Types>"
            ),
        ),
        (
            "_rels/.rels",
            format!(
                "<Relationships xmlns=\"{PACKAGE}\"><Relationship Id=\"rId1\" \
                 Type=\"{RELATIONSHIPS}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"
            ),
        ),
        (
            "xl/workbook.xml",
            format!(
                "<workbook xmlns=\"{MAIN}\" xmlns:r=\"{RELATIONSHIPS}\"><sheets>\
                 <sheet name=\"S1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                "<Relationships xmlns=\"{PACKAGE}\"><Relationship Id=\"rId1\" \
                 Type=\"{RELATIONSHIPS}/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>"
            ),
        ),
        ("xl/worksheets/sheet1.xml", SHEET.to_owned()),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            format!(
                "<Relationships xmlns=\"{PACKAGE}\"><Relationship Id=\"rId1\" \
                 Type=\"{RELATIONSHIPS}/hyperlink\" Target=\"https://example.com/a\" \
                 TargetMode=\"External\"/></Relationships>"
            ),
        ),
    ];
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, text) in parts {
        writer.start_file(name, zip::write::SimpleFileOptions::default())?;
        writer.write_all(text.as_bytes())?;
    }
    Ok(writer.finish()?.into_inner())
}

fn value(element: &BytesStart<'_>, name: &str) -> Result<String, Box<dyn std::error::Error>> {
    let attribute = element.try_get_attribute(name)?.ok_or("no attribute")?;
    Ok(attribute.value.into_owned())
}

/// The items of the sheet of `written`, as the script lists those of the oracle.
fn items(written: Vec<u8>) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut text = String::new();
    zip::ZipArchive::new(Cursor::new(written))?
        .by_name("xl/worksheets/sheet1.xml")?
        .read_to_string(&mut text)?;
    let mut reader = quick_xml::Reader::from_str(&text);
    let mut found = Vec::new();
    let (mut rule, mut breaks, mut formula) = (None::<String>, "", false);
    loop {
        match reader.read_event()? {
            Event::Start(element) | Event::Empty(element) => match element.local_name().as_ref() {
                name @ ("mergeCell" | "autoFilter" | "hyperlink") => {
                    found.push(format!("{name} {}", value(&element, "ref")?));
                }
                name @ ("conditionalFormatting" | "dataValidation") => {
                    rule = Some(format!("{name} {} ", value(&element, "sqref")?));
                }
                "rowBreaks" => breaks = "rowBreaks",
                "colBreaks" => breaks = "colBreaks",
                "brk" => found.push(format!("{breaks} {}", value(&element, "id")?)),
                "formula" | "formula1" => formula = true,
                _ => {}
            },
            Event::Text(part) if formula => {
                if let Some(rule) = &mut rule {
                    rule.push_str(&part.xml10_content());
                }
            }
            Event::GeneralRef(entity) if formula => {
                if let Some(rule) = &mut rule {
                    rule.push_str(match &*entity {
                        "gt" => ">",
                        "lt" => "<",
                        "amp" => "&",
                        _ => return Err("entity".into()),
                    });
                }
            }
            Event::End(element) => match element.local_name().as_ref() {
                "conditionalFormatting" | "dataValidation" => found.extend(rule.take()),
                "formula" | "formula1" => formula = false,
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    found.sort();
    Ok(found)
}

fn operation(change: &str) -> Result<Operation, Box<dyn std::error::Error>> {
    let mut words = change.split(' ');
    let kind = words.next().ok_or("no change")?;
    let first: u32 = words.next().ok_or("no line")?.parse()?;
    let count: u32 = words.next().ok_or("no count")?.parse()?;
    let sheet = "S1".to_owned();
    Ok(match kind {
        "delete_rows" => ops::delete_rows(&sheet, first..first + count),
        "delete_columns" => ops::delete_columns(&sheet, first..first + count),
        "insert_rows" => Operation::Insert {
            target: RowsRef {
                sheet,
                first,
                count,
            }
            .into(),
        },
        "insert_columns" => Operation::Insert {
            target: ColumnsRef {
                sheet,
                first,
                count,
            }
            .into(),
        },
        _ => return Err("unknown change".into()),
    })
}

#[test]
fn what_surrounds_the_cells_follows_the_lines_as_in_the_oracle() -> TestResult {
    let mut changes: Vec<(&str, Vec<String>)> = Vec::new();
    for line in OBSERVED.lines().filter(|line| !line.is_empty()) {
        let (change, item) = line.split_once('\t').ok_or("no tab")?;
        match changes.last_mut() {
            Some((last, items)) if *last == change => items.push(item.to_owned()),
            _ => changes.push((change, vec![item.to_owned()])),
        }
    }
    assert!(!changes.is_empty(), "nothing observed");
    let source = package()?;
    let mut differences = Vec::new();
    for (change, observed) in changes {
        let mut workbook = sheetrs_xlsx::read(Cursor::new(source.clone()))?;
        apply(&mut workbook, &operation(change)?)?;
        let mut written = Cursor::new(Vec::new());
        sheetrs_xlsx::write(&workbook, &mut written)?;
        let ours = items(written.into_inner())?;
        if ours != observed {
            differences.push(format!(
                "{change}\n  office {observed:?}\n  ours   {ours:?}"
            ));
        }
    }
    assert!(differences.is_empty(), "{}", differences.join("\n"));
    Ok(())
}
