//! The formulas that read an array formula are calculated again on load: always in ODS, and in XLSX
//! when some cell of the workbook calls a function that is calculated again on load or is the first
//! cell of a shared formula without a cached result.

use std::collections::BTreeMap;
use std::io::{Cursor, Write as _};

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{CellPos, ValueRef, Workbook};
use sheetrs_testkit::case::{Case, CellValue, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;
use sheetrs_testkit::stale::{Book, Content, package};
use zip::ZipArchive;
use zip::write::{SimpleFileOptions, ZipWriter};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

/// What a reader of the array, a reader of that reader and a formula that reads no array show: the
/// wrong caches, or the results.
const KEPT: [f64; 3] = [999.0, 999.0, 999.0];
const CALCULATED: [f64; 3] = [60.0, 61.0, 999.0];

/// A cell of a package: its address, the attributes of its element and its children.
type Element = (&'static str, &'static str, &'static str);

const ARRAY: Element = (
    "A1",
    "",
    r#"<f t="array" ref="A1">SUM(B1:B2*C1:C2)</f><v>30</v>"#,
);
const CELLS: [Element; 8] = [
    ARRAY,
    ("B1", "", "<v>1</v>"),
    ("B2", "", "<v>2</v>"),
    ("C1", "", "<v>10</v>"),
    ("C2", "", "<v>10</v>"),
    ("D1", "", "<f>A1*2</f><v>999</v>"),
    ("E1", "", "<f>D1+1</f><v>999</v>"),
    ("F1", "", "<f>B1*2</f><v>999</v>"),
];

/// The formula of another cell of each XLSX workbook, and whether the readers are calculated again
/// with it.
const TRIGGERS: [(&str, Element, bool); 14] = [
    ("none", ("H5", "", "<v>5</v>"), false),
    ("now", ("H5", "", "<f>NOW()</f><v>5</v>"), true),
    (
        "offset_in_a_branch_not_taken",
        ("H5", "", "<f>IF(B1=1,1,OFFSET(B1,0,0))</f><v>1</v>"),
        true,
    ),
    (
        "hyperlink",
        ("H5", r#" t="str""#, r#"<f>HYPERLINK("a","b")</f><v>b</v>"#),
        true,
    ),
    (
        "formulatext",
        ("H5", r#" t="str""#, "<f>_xlfn.FORMULATEXT(B1)</f><v>x</v>"),
        true,
    ),
    (
        "randarray",
        ("H5", "", "<f>_xlfn.RANDARRAY()</f><v>1</v>"),
        true,
    ),
    (
        "filterxml",
        (
            "H5",
            "",
            r#"<f>_xlfn.FILTERXML("&lt;a&gt;&lt;b&gt;1&lt;/b&gt;&lt;/a&gt;","//b")</f><v>1</v>"#,
        ),
        false,
    ),
    (
        "shared_empty_text",
        (
            "H5",
            r#" t="str""#,
            r#"<f t="shared" ref="H5:H6" si="0">IF(B1=1,"","x")</f><v></v>"#,
        ),
        true,
    ),
    (
        "shared_error",
        (
            "H5",
            r#" t="e""#,
            r#"<f t="shared" ref="H5:H6" si="0">NA()</f><v>#N/A</v>"#,
        ),
        true,
    ),
    (
        "shared_without_cache",
        ("H5", "", r#"<f t="shared" ref="H5:H6" si="0">B1+1</f>"#),
        true,
    ),
    (
        "shared_number",
        (
            "H5",
            "",
            r#"<f t="shared" ref="H5:H6" si="0">B1+7</f><v>8</v>"#,
        ),
        false,
    ),
    (
        "shared_text",
        (
            "H5",
            r#" t="str""#,
            r#"<f t="shared" ref="H5:H6" si="0">IF(B1=1,"x","y")</f><v>x</v>"#,
        ),
        false,
    ),
    (
        "plain_empty_text",
        ("H5", r#" t="str""#, r#"<f>IF(B1=1,"","x")</f><v></v>"#),
        false,
    ),
    (
        "plain_error",
        ("H5", r#" t="e""#, "<f>NA()</f><v>#N/A</v>"),
        false,
    ),
];

fn xlsx(trigger: Element) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let cells: Vec<(&str, Content<'_>)> = CELLS
        .iter()
        .copied()
        .chain([trigger])
        .map(|(address, attributes, children)| {
            (
                address,
                Content::Element {
                    attributes,
                    children,
                },
            )
        })
        .collect();
    package(&Book {
        generator: Some("Microsoft Excel"),
        sheets: &[("S1", &cells)],
        names: &[],
    })
}

/// Adds to a package the metadata that makes the cells with `cm="1"` dynamic arrays.
fn with_metadata(package: Vec<u8>) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    const METADATA: &str = r#"<?xml version="1.0"?><metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>"#;
    const OVERRIDE: &str = r#"<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>"#;
    const RELATION: &str = r#"<Relationship Id="rIdM" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>"#;
    let mut source = ZipArchive::new(Cursor::new(package))?;
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default();
    for index in 0..source.len() {
        let mut part = source.by_index(index)?;
        let name = part.name()?.into_owned();
        let mut text = String::new();
        std::io::Read::read_to_string(&mut part, &mut text)?;
        match name.as_str() {
            "[Content_Types].xml" => text = text.replace("</Types>", OVERRIDE),
            "xl/_rels/workbook.xml.rels" => text = text.replace("</Relationships>", RELATION),
            _ => {}
        }
        writer.start_file(name, options)?;
        writer.write_all(text.as_bytes())?;
    }
    writer.start_file("xl/metadata.xml", options)?;
    writer.write_all(METADATA.as_bytes())?;
    Ok(writer.finish()?.into_inner())
}

/// Workbooks of other shapes of array formula, and one whose volatile formula is in another sheet.
fn shapes() -> Result<Vec<Loaded>, Box<dyn std::error::Error>> {
    let element = |(address, attributes, children): Element| {
        (
            address,
            Content::Element {
                attributes,
                children,
            },
        )
    };
    let now: Element = ("H5", "", "<f>NOW()</f><v>5</v>");
    let book = |sheets: &[&[Element]]| {
        let cells: Vec<Vec<(&str, Content<'_>)>> = sheets
            .iter()
            .map(|sheet| sheet.iter().copied().map(element).collect())
            .collect();
        let named: Vec<(&str, &[(&str, Content<'_>)])> = ["S1", "S2"]
            .into_iter()
            .zip(cells.iter().map(Vec::as_slice))
            .collect();
        package(&Book {
            generator: Some("Microsoft Excel"),
            sheets: &named,
            names: &[],
        })
    };
    let constants = [CELLS[1], CELLS[2], CELLS[3], CELLS[4]];
    let member: Vec<Element> = constants
        .into_iter()
        .chain([
            (
                "A1",
                "",
                r#"<f t="array" ref="A1:A2">B1:B2*C1:C2</f><v>10</v>"#,
            ),
            ("A2", "", "<v>20</v>"),
            ("D1", "", "<f>A2*2</f><v>999</v>"),
            ("E1", "", "<f>D1+1</f><v>999</v>"),
            ("F1", "", "<f>B1*2</f><v>999</v>"),
            now,
        ])
        .collect();
    let dynamic: Vec<Element> = CELLS
        .into_iter()
        .skip(1)
        .chain([
            (
                "A1",
                r#" cm="1""#,
                r#"<f t="array" ref="A1">SUM(B1:B2*C1:C2)</f><v>30</v>"#,
            ),
            now,
        ])
        .collect();
    let blocked: Vec<Element> = constants
        .into_iter()
        .chain([
            (
                "A1",
                r#" cm="1" t="e""#,
                r#"<f t="array" ref="A1">B1:B2*C1:C2</f><v>#VALUE!</v>"#,
            ),
            ("A2", "", "<v>5</v>"),
            ("D1", "", "<f>ISERROR(A1)*60</f><v>999</v>"),
            ("E1", "", "<f>D1+1</f><v>999</v>"),
            ("F1", "", "<f>B1*2</f><v>999</v>"),
            now,
        ])
        .collect();
    Ok(vec![
        Loaded {
            file: "array_readers_trigger_in_another_sheet.xlsx".to_owned(),
            bytes: book(&[&CELLS, &[now]])?,
            shown: CALCULATED,
        },
        Loaded {
            file: "array_readers_of_a_member.xlsx".to_owned(),
            bytes: book(&[&member])?,
            shown: [40.0, 41.0, 999.0],
        },
        Loaded {
            file: "array_readers_dynamic.xlsx".to_owned(),
            bytes: with_metadata(book(&[&dynamic])?)?,
            shown: CALCULATED,
        },
        Loaded {
            file: "array_readers_blocked_spill.xlsx".to_owned(),
            bytes: with_metadata(book(&[&blocked])?)?,
            shown: CALCULATED,
        },
    ])
}

/// The same cells in ODS, the formulas with a style of their own: a cell without one is calculated
/// again whatever it reads.
fn ods() -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let number = |value: u32| {
        format!(r#"<table:table-cell office:value-type="float" office:value="{value}"/>"#)
    };
    let formula = |text: &str, value: u32, more: &str| {
        format!(
            r#"<table:table-cell table:style-name="ce" table:formula="of:={text}"{more} office:value-type="float" office:value="{value}"/>"#
        )
    };
    let matrix = r#" table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="1""#;
    let first = [
        formula("SUM([.B1:.B2]*[.C1:.C2])", 30, matrix),
        number(1),
        number(10),
        formula("[.A1]*2", 999, ""),
        formula("[.D1]+1", 999, ""),
        formula("[.B1]*2", 999, ""),
    ]
    .concat();
    let second = ["<table:table-cell/>".to_owned(), number(2), number(10)].concat();
    let content = format!(
        r##"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.3"><office:automatic-styles><style:style style:name="ce" style:family="table-cell"><style:table-cell-properties fo:background-color="#ffff00"/></style:style></office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S1"><table:table-row>{first}</table:table-row><table:table-row>{second}</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"##
    );
    let meta = r#"<?xml version="1.0"?><office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" office:version="1.3"><office:meta><meta:generator>LibreOffice/26.8.0.3$Linux_X86_64</meta:generator></office:meta></office:document-meta>"#;
    let manifest = r#"<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/></manifest:manifest>"#;
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default();
    for (name, text) in [
        ("mimetype", "application/vnd.oasis.opendocument.spreadsheet"),
        ("content.xml", content.as_str()),
        ("meta.xml", meta),
        ("META-INF/manifest.xml", manifest),
    ] {
        writer.start_file(name, options)?;
        writer.write_all(text.as_bytes())?;
    }
    Ok(writer.finish()?.into_inner())
}

/// A workbook of a case.
struct Loaded {
    file: String,
    bytes: Vec<u8>,
    /// What D1, E1 and F1 show after the load.
    shown: [f64; 3],
}

fn books() -> Result<Vec<Loaded>, Box<dyn std::error::Error>> {
    let mut books = vec![Loaded {
        file: "array_readers.ods".to_owned(),
        bytes: ods()?,
        shown: CALCULATED,
    }];
    for (name, trigger, calculated) in TRIGGERS {
        let expected = if calculated { CALCULATED } else { KEPT };
        books.push(Loaded {
            file: format!("array_readers_{name}.xlsx"),
            bytes: xlsx(trigger)?,
            shown: expected,
        });
    }
    books.extend(shapes()?);
    Ok(books)
}

fn shown(mut workbook: Workbook) -> Result<[f64; 3], Box<dyn std::error::Error>> {
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(45_000.0),
            all: false,
        },
    )?;
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    let mut found = [0.0; 3];
    for (column, slot) in (3..).zip(&mut found) {
        let pos = CellPos {
            row: 0,
            col: column,
        };
        let Some(ValueRef::Number(number)) = sheet.get(pos).map(|cell| cell.value) else {
            return Err("not a number".into());
        };
        *slot = number;
    }
    Ok(found)
}

#[test]
fn the_readers_of_an_array_formula_are_calculated_again_on_load() -> TestResult {
    for Loaded {
        file: name,
        bytes,
        shown: expected,
    } in books()?
    {
        let is_ods = name.rsplit('.').next() == Some("ods");
        let workbook = if is_ods {
            sheetrs_ods::read(Cursor::new(bytes))?
        } else {
            sheetrs_xlsx::read(Cursor::new(bytes))?
        };
        assert_eq!(shown(workbook)?, expected, "{name}");
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_calculates_again_the_readers_of_an_array_formula() -> TestResult {
    let books = books()?;
    let mut cases = Vec::new();
    for Loaded {
        file: name, bytes, ..
    } in &books
    {
        let path = format!("{DIR}/{name}");
        std::fs::write(&path, bytes)?;
        cases.push(Case {
            name: name.replace('.', "_"),
            sheets: vec![SheetSpec {
                name: "Dummy".to_owned(),
                cells: BTreeMap::new(),
            }],
            ops: vec![Op::Open { path, filter: None }],
            reads: vec![Read {
                sheet: "S1".to_owned(),
                range: "D1:F1".to_owned(),
            }],
        });
    }
    let observed = oracle::run(&cases)?.into_observed()?;
    for (book, case) in books.iter().zip(observed) {
        let found: Vec<f64> = case.reads[0].cells[0]
            .iter()
            .filter_map(|cell| match cell {
                CellValue::Number { v, .. } => Some(*v),
                _ => None,
            })
            .collect();
        assert_eq!(found, book.shown, "{}", book.file);
    }
    Ok(())
}
