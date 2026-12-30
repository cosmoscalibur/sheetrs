//! The tables of an XLSX package follow the rows and columns that are deleted or inserted as the
//! oracle has them when it saves the package.

use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;
use std::fmt::Write as _;
use std::io::{Cursor, Read, Write};

use sheetrs_ops::Operation;
use sheetrs_testkit::case::{Case, Format, Op, SheetSpec};
use sheetrs_testkit::oracle;

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

const OBSERVATIONS: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/table_edit_observations.tsv"
));

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

/// The cells of the sheet: numbers in `A1:F9`, with the headers `h1` to `h4` in `B2:E2`.
fn sheet_part() -> Result<String, std::fmt::Error> {
    let mut rows = String::new();
    for row in 1..=9_u32 {
        write!(rows, "<row r=\"{row}\">")?;
        for (index, column) in ["A", "B", "C", "D", "E", "F"].iter().enumerate() {
            if row == 2 && (1..=4).contains(&index) {
                write!(
                    rows,
                    "<c r=\"{column}{row}\" t=\"inlineStr\"><is><t>h{index}</t></is></c>"
                )?;
            } else {
                write!(rows, "<c r=\"{column}{row}\"><v>{}</v></c>", row * 10)?;
            }
        }
        rows.push_str("</row>");
    }
    Ok(format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet xmlns=\"{MAIN}\" \
         xmlns:r=\"{RELATIONSHIPS}\"><sheetData>{rows}</sheetData><tableParts count=\"1\">\
         <tablePart r:id=\"rId1\"/></tableParts></worksheet>"
    ))
}

/// A package with one sheet whose table covers `B2:E7`, with a header row and four columns.
fn package() -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let types = "application/vnd.openxmlformats-officedocument.spreadsheetml";
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Types \
                 xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default \
                 Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.\
                 relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>\
                 <Override PartName=\"/xl/workbook.xml\" ContentType=\"{types}.sheet.main+xml\"/>\
                 <Override PartName=\"/xl/worksheets/sheet1.xml\" \
                 ContentType=\"{types}.worksheet+xml\"/><Override PartName=\"/xl/tables/table1.xml\" \
                 ContentType=\"{types}.table+xml\"/></Types>"
            ),
        ),
        (
            "_rels/.rels",
            format!(
                "<Relationships xmlns=\"{PACKAGE_RELATIONSHIPS}\"><Relationship Id=\"rId1\" \
                 Type=\"{RELATIONSHIPS}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"
            ),
        ),
        (
            "xl/workbook.xml",
            format!(
                "<workbook xmlns=\"{MAIN}\" xmlns:r=\"{RELATIONSHIPS}\"><sheets><sheet name=\"S1\" \
                 sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                "<Relationships xmlns=\"{PACKAGE_RELATIONSHIPS}\"><Relationship Id=\"rId1\" \
                 Type=\"{RELATIONSHIPS}/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>"
            ),
        ),
        ("xl/worksheets/sheet1.xml", sheet_part()?),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            format!(
                "<Relationships xmlns=\"{PACKAGE_RELATIONSHIPS}\"><Relationship Id=\"rId1\" \
                 Type=\"{RELATIONSHIPS}/table\" Target=\"../tables/table1.xml\"/></Relationships>"
            ),
        ),
        (
            "xl/tables/table1.xml",
            format!(
                "<table xmlns=\"{MAIN}\" id=\"1\" name=\"T1\" displayName=\"T1\" ref=\"B2:E7\" \
                 totalsRowShown=\"0\"><autoFilter ref=\"B2:E7\"/><tableColumns count=\"4\">\
                 <tableColumn id=\"1\" name=\"h1\"/><tableColumn id=\"2\" name=\"h2\"/>\
                 <tableColumn id=\"3\" name=\"h3\"/><tableColumn id=\"4\" name=\"h4\"/>\
                 </tableColumns></table>"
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

/// What a package says of its table: its range, the range of its filter and the ids and names of
/// its columns; `None` when it has no table part. (When every row under the header is deleted the
/// oracle leaves the sheet naming a table part that it does not write; the model takes out both.)
fn table_of(bytes: &[u8]) -> Result<Option<String>, Box<dyn std::error::Error>> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))?;
    let names: Vec<String> = archive
        .file_names()
        .map(|name| name.map(std::borrow::Cow::into_owned))
        .collect::<Result<_, _>>()?;
    let Some(name) = names
        .iter()
        .find(|name| name.starts_with("xl/tables/") && !name.contains("/_rels/"))
    else {
        return Ok(None);
    };
    let mut text = String::new();
    archive.by_name(name)?.read_to_string(&mut text)?;
    let value = |from: &str, attribute: &str| -> Option<String> {
        let start = text.find(from)?;
        let tag = &text[start..start + text[start..].find('>')?];
        let needle = format!(" {attribute}=\"");
        let at = tag.find(&needle)? + needle.len();
        Some(tag[at..at + tag[at..].find('"')?].to_owned())
    };
    let mut columns = Vec::new();
    let mut rest = text.as_str();
    while let Some(at) = rest.find("<tableColumn ") {
        let tag = &rest[at..at + rest[at..].find('>').unwrap_or(0)];
        let id = tag.split("id=\"").nth(1).and_then(|v| v.split('"').next());
        let name = tag
            .split("name=\"")
            .nth(1)
            .and_then(|v| v.split('"').next());
        columns.push(format!("{}:{}", id.unwrap_or("?"), name.unwrap_or("?")));
        rest = &rest[at + 1..];
    }
    Ok(Some(format!(
        "ref {:?} filter {:?} columns {}",
        value("<table ", "ref"),
        value("<autoFilter ", "ref"),
        columns.join(",")
    )))
}

/// The edits that the comparison of the tables makes, each in the oracle and in the model: a
/// deletion or an insertion, of rows or of columns, of the lines written in A1 and from `first`.
fn table_edits() -> Vec<(&'static str, Op, Operation)> {
    let edits: [(&str, bool, bool, &str, u32, u32); 20] = [
        ("row inside", true, true, "4", 3, 1),
        ("header row", true, true, "2", 1, 1),
        ("row before", true, true, "1", 0, 1),
        ("last row", true, true, "7", 6, 1),
        ("rows after", true, true, "8:9", 7, 2),
        ("every data row", true, true, "3:7", 2, 5),
        ("every row", true, true, "2:7", 1, 6),
        ("column inside", true, false, "C", 2, 1),
        ("first column", true, false, "B", 1, 1),
        ("column before", true, false, "A", 0, 1),
        ("last column", true, false, "E", 4, 1),
        ("column after", true, false, "F", 5, 1),
        ("two columns", true, false, "C:D", 2, 2),
        ("every column", true, false, "B:E", 1, 4),
        ("rows added inside", false, true, "4:5", 3, 2),
        ("row added at the header", false, true, "2", 1, 1),
        ("row added after", false, true, "8", 7, 1),
        ("column added inside", false, false, "C", 2, 1),
        ("column added at the start", false, false, "B", 1, 1),
        ("column added after", false, false, "F", 5, 1),
    ];
    edits
        .iter()
        .map(|&(name, delete, rows, lines, first, count)| {
            let (sheet, lines) = ("S1".to_owned(), lines.to_owned());
            let target: sheetrs_ops::Refs = if rows {
                sheetrs_ops::RowsRef {
                    sheet: sheet.clone(),
                    first,
                    count,
                }
                .into()
            } else {
                sheetrs_ops::ColumnsRef {
                    sheet: sheet.clone(),
                    first,
                    count,
                }
                .into()
            };
            let op = match (delete, rows) {
                (true, true) => Op::DeleteRows { sheet, rows: lines },
                (true, false) => Op::DeleteColumns {
                    sheet,
                    columns: lines,
                },
                (false, true) => Op::AddRows { sheet, rows: lines },
                (false, false) => Op::AddColumns {
                    sheet,
                    columns: lines,
                },
            };
            let operation = if delete {
                Operation::Delete { target }
            } else {
                Operation::Insert { target }
            };
            (name, op, operation)
        })
        .collect()
}

/// Runs each edit of the tables in the oracle, which saves its package as `table_oracle_<n>.xlsx`,
/// and returns the source package, the edits and what the oracle's package of each says of its table.
type Saved = (
    String,
    Vec<(&'static str, Op, Operation)>,
    Vec<Option<String>>,
);

fn saved_by_the_oracle() -> Result<Saved, Box<dyn std::error::Error>> {
    let source = format!("{DIR}/table_source.xlsx");
    std::fs::write(&source, package()?)?;
    let edits = table_edits();
    let cases: Vec<Case> = edits
        .iter()
        .enumerate()
        .map(|(index, (name, op, _))| Case {
            name: (*name).to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells: std::collections::BTreeMap::new(),
            }],
            ops: vec![
                Op::Open {
                    path: source.clone(),
                    filter: None,
                },
                op.clone(),
                Op::SaveAs {
                    format: Format::Xlsx,
                    path: format!("{DIR}/table_oracle_{index}.xlsx"),
                    filter_options: None,
                },
            ],
            reads: vec![],
        })
        .collect();
    oracle::run(&cases)?.into_observed()?;
    let mut tables = Vec::new();
    for index in 0..edits.len() {
        tables.push(table_of(&std::fs::read(format!(
            "{DIR}/table_oracle_{index}.xlsx"
        ))?)?);
    }
    Ok((source, edits, tables))
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn tables_follow_the_lines_as_the_office_saves_them() -> TestResult {
    let (source, edits, tables) = saved_by_the_oracle()?;
    let mut found = Vec::new();
    for ((name, _, operation), theirs) in edits.iter().zip(&tables) {
        let mut workbook = sheetrs_xlsx::read(Cursor::new(std::fs::read(&source)?))?;
        apply(&mut workbook, operation)?;
        let mut written = Cursor::new(Vec::new());
        sheetrs_xlsx::write(&workbook, &mut written)?;
        let ours = table_of(written.get_ref())?;
        if ours != *theirs {
            found.push(format!("{name}: oracle {theirs:?}, ours {ours:?}"));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_stored_table_observations_are_what_the_office_saves() -> TestResult {
    let (_, edits, tables) = saved_by_the_oracle()?;
    let mut observed = String::new();
    for ((name, ..), theirs) in edits.iter().zip(&tables) {
        writeln!(observed, "{name}\t{}", theirs.as_deref().unwrap_or("none"))?;
    }
    assert_eq!(
        observed, OBSERVATIONS,
        "table_edit_observations.tsv is not what the oracle saves"
    );
    Ok(())
}

/// What the table of the package says after the model applies `operation` and writes the package.
fn table_after(operation: &Operation) -> Result<Option<String>, Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_xlsx::read(Cursor::new(package()?))?;
    apply(&mut workbook, operation)?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    table_of(written.get_ref())
}

/// The table of the package follows each edit of the lines as the oracle's does when it saves the package
/// (`table_edit_observations.tsv`).
#[test]
fn tables_follow_the_lines_as_the_stored_office_data_says() -> TestResult {
    let edits = table_edits();
    let mut seen = 0;
    for line in OBSERVATIONS.lines() {
        let (name, theirs) = line.split_once('\t').ok_or("a line of two fields")?;
        let (_, _, operation) = edits
            .iter()
            .find(|(edit, ..)| *edit == name)
            .ok_or_else(|| format!("no edit called {name:?}"))?;
        let ours = table_after(operation)?;
        assert_eq!(ours.as_deref().unwrap_or("none"), theirs, "{name}");
        seen += 1;
    }
    assert_eq!(seen, edits.len(), "an edit has no observation");
    Ok(())
}

fn written_without_rows() -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_xlsx::read(Cursor::new(package()?))?;
    apply(&mut workbook, &ops::delete_rows("S1", 2..7))?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    Ok(written.into_inner())
}

#[test]
fn a_table_left_without_rows_is_not_written() -> TestResult {
    assert_eq!(table_of(&written_without_rows()?)?, None);
    Ok(())
}

#[test]
fn a_table_left_without_rows_goes_with_what_names_it() -> TestResult {
    let mut archive = zip::ZipArchive::new(Cursor::new(written_without_rows()?))?;
    for (part, absent) in [
        ("xl/worksheets/sheet1.xml", "tablePart"),
        ("xl/worksheets/_rels/sheet1.xml.rels", "table1.xml"),
        ("[Content_Types].xml", "table1.xml"),
    ] {
        let mut text = String::new();
        archive.by_name(part)?.read_to_string(&mut text)?;
        assert!(!text.contains(absent), "{part}: {text}");
    }
    Ok(())
}
