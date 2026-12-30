//! The merged cells, conditional formats, validations and hyperlinks of an XLSX sheet travel with
//! the cells that are copied or cut as the oracle has them when it saves the package.

use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;
use std::io::{Cursor, Read, Write};

use quick_xml::events::Event;
use quick_xml::name::ResolveResult;

use sheetrs_core::{CellPos, CellRef};
use sheetrs_ops::{CellsRef, Clipboard, Operation, SheetRef, execute};
use sheetrs_testkit::case::{Case, Format, Op, SheetSpec};
use sheetrs_testkit::oracle;

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const TYPES: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";

fn sheet_part() -> String {
    let mut rows = String::new();
    for row in 1..=3 {
        let _ = write!(rows, "<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c>");
        if row != 2 {
            let _ = write!(rows, "<c r=\"B{row}\"><v>{}</v></c>", row * 100);
        }
        let _ = write!(rows, "<c r=\"C{row}\"><v>{}</v></c></row>", row * 10);
    }
    let rule = |sqref: &str, priority: u32, formula: &str| {
        format!(
            "<conditionalFormatting sqref=\"{sqref}\"><cfRule type=\"expression\" dxfId=\"0\" \
             priority=\"{priority}\"><formula>{formula}</formula></cfRule></conditionalFormatting>"
        )
    };
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet xmlns=\"{MAIN}\" \
         xmlns:r=\"{RELATIONSHIPS}\"><sheetData>{rows}</sheetData><mergeCells count=\"2\"><mergeCell \
         ref=\"A2:B2\"/><mergeCell ref=\"A5:C5\"/></mergeCells>{}{}<dataValidations count=\"3\"><dataValidation type=\"list\" \
         sqref=\"D1\"><formula1>$A$1:$A$3</formula1></dataValidation><dataValidation type=\"custom\" \
         sqref=\"D2\"><formula1>$C$1&gt;0</formula1></dataValidation><dataValidation type=\"custom\" \
         sqref=\"G1:G3\"><formula1>G1&gt;0</formula1></dataValidation></dataValidations><hyperlinks>\
         <hyperlink ref=\"C3\" r:id=\"rId9\"/></hyperlinks></worksheet>",
        rule("C1:C3", 1, "$A$1&gt;0"),
        rule("E1:E3", 2, "SUM($A$1:$A$3)&gt;0")
            + &rule("F1:F3", 3, "F1&gt;0")
            + &rule("A7:C7", 4, "$A$1&gt;1")
            + &rule("L1:L5", 5, "$A$1&gt;2"),
    )
}

/// A package of two sheets whose first one holds merged cells, two conditional formats, two
/// validations and a hyperlink.
fn package() -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    package_with(format!(
        "<worksheet xmlns=\"{MAIN}\"><sheetData/></worksheet>"
    ))
}

/// The package of [`package`] with `second` as the part of its second sheet.
fn package_with(second: String) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    zipped(&parts_with(second))
}

/// The package of [`package`] with notes in `A1` and `A2` of its first sheet. It is apart because
/// the office dies when it closes after it has read them.
fn noted_package() -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut parts = parts_with(format!(
        "<worksheet xmlns=\"{MAIN}\"><sheetData/></worksheet>"
    ));
    for (name, text) in &mut parts {
        match *name {
            "[Content_Types].xml" => {
                *text = text.replace(
                    "</Types>",
                    "<Override PartName=\"/xl/comments1.xml\" ContentType=\"application/vnd.\
                     openxmlformats-officedocument.spreadsheetml.comments+xml\"/></Types>",
                );
            }
            "xl/worksheets/_rels/sheet1.xml.rels" => {
                *text = text.replace(
                    "</Relationships>",
                    &format!(
                        "<Relationship Id=\"rId10\" Type=\"{RELATIONSHIPS}/comments\" \
                         Target=\"../comments1.xml\"/></Relationships>"
                    ),
                );
            }
            _ => {}
        }
    }
    parts.push((
        "xl/comments1.xml",
        format!(
            "<comments xmlns=\"{MAIN}\"><authors><author>a</author></authors><commentList>\
             <comment ref=\"A1\" authorId=\"0\"><text><t>first</t></text></comment>\
             <comment ref=\"A2\" authorId=\"0\"><text><t>second</t></text></comment>\
             </commentList></comments>"
        ),
    ));
    zipped(&parts)
}

fn zipped(parts: &[(&str, String)]) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, text) in parts {
        zip.start_file(*name, zip::write::SimpleFileOptions::default())?;
        zip.write_all(text.as_bytes())?;
    }
    Ok(zip.finish()?.into_inner())
}

fn parts_with(second: String) -> Vec<(&'static str, String)> {
    Vec::from([
        (
            "[Content_Types].xml",
            format!(
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\
                 <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.\
                 relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>\
                 <Override PartName=\"/xl/workbook.xml\" ContentType=\"{TYPES}.sheet.main+xml\"/>\
                 <Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"{TYPES}.worksheet+xml\"/>\
                 <Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"{TYPES}.worksheet+xml\"/>\
                 <Override PartName=\"/xl/styles.xml\" ContentType=\"{TYPES}.styles+xml\"/></Types>"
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
                "<workbook xmlns=\"{MAIN}\" xmlns:r=\"{RELATIONSHIPS}\"><sheets><sheet name=\"S1\" \
                 sheetId=\"1\" r:id=\"rId1\"/><sheet name=\"S2\" sheetId=\"2\" r:id=\"rId2\"/></sheets></workbook>"
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                "<Relationships xmlns=\"{PACKAGE}\"><Relationship Id=\"rId1\" \
                 Type=\"{RELATIONSHIPS}/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship \
                 Id=\"rId2\" Type=\"{RELATIONSHIPS}/worksheet\" Target=\"worksheets/sheet2.xml\"/>\
                 <Relationship Id=\"rId3\" Type=\"{RELATIONSHIPS}/styles\" Target=\"styles.xml\"/></Relationships>"
            ),
        ),
        (
            "xl/styles.xml",
            format!(
                "<styleSheet xmlns=\"{MAIN}\"><fonts count=\"1\"><font/></fonts><fills count=\"1\"><fill/></fills>\
                 <borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf/></cellStyleXfs>\
                 <cellXfs count=\"1\"><xf/></cellXfs><dxfs count=\"1\"><dxf><fill><patternFill><bgColor \
                 rgb=\"FFFF0000\"/></patternFill></fill></dxf></dxfs></styleSheet>"
            ),
        ),
        ("xl/worksheets/sheet1.xml", sheet_part()),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            format!(
                "<Relationships xmlns=\"{PACKAGE}\"><Relationship Id=\"rId9\" \
                 Type=\"{RELATIONSHIPS}/hyperlink\" Target=\"https://example.com/x\" \
                 TargetMode=\"External\"/></Relationships>"
            ),
        ),
        ("xl/worksheets/sheet2.xml", second),
    ])
}

/// The cells of an A1 area.
fn cells_of(area: &str) -> Result<Vec<(u32, u32)>, Box<dyn std::error::Error>> {
    let (from, to) = area.split_once(':').unwrap_or((area, area));
    let (from, to) = (at(from)?, at(to)?);
    Ok((from.row..=to.row)
        .flat_map(|row| (from.col..=to.col).map(move |col| (row, col)))
        .collect())
}

fn at(address: &str) -> Result<CellPos, Box<dyn std::error::Error>> {
    let reference = CellRef::from_a1(address)?;
    Ok(CellPos {
        row: reference.row.index,
        col: reference.col.index,
    })
}

/// The value of the attribute `name` of a start tag.
fn attribute<'a>(tag: &'a str, name: &str) -> Option<&'a str> {
    let needle = format!(" {name}=\"");
    let rest = &tag[tag.find(&needle)? + needle.len()..];
    rest.split('"').next()
}

/// The text of the first element called `name` in `text`.
fn content<'a>(text: &'a str, name: &str) -> Option<&'a str> {
    let rest = &text[text.find(&format!("<{name}>"))? + name.len() + 2..];
    rest.split("</").next()
}

fn plain(formula: &str) -> String {
    formula.replace("&apos;", "").replace('\'', "")
}

/// What the XML of a sheet holds around its cells, whatever the order it writes it in: the merged
/// areas and the hyperlinks, and the cells of each rule by its formula.
#[derive(Debug, Default, PartialEq, Eq)]
struct Held {
    merges: BTreeSet<String>,
    links: BTreeSet<String>,
    formats: BTreeMap<String, BTreeSet<(u32, u32)>>,
    validations: BTreeMap<String, BTreeSet<(u32, u32)>>,
}

impl Held {
    fn drop_validation_formulas(&mut self) {
        let cells = std::mem::take(&mut self.validations)
            .into_values()
            .flatten()
            .collect();
        self.validations.insert(String::new(), cells);
    }
}

fn held(part: &str) -> Result<Held, Box<dyn std::error::Error>> {
    let mut held = Held::default();
    for piece in part.split('<') {
        if piece.starts_with("mergeCell ") {
            held.merges
                .extend(attribute(piece, "ref").map(str::to_owned));
        }
        if piece.starts_with("hyperlink ") {
            held.links
                .extend(attribute(piece, "ref").map(str::to_owned));
        }
    }
    for (name, formula, rules) in [
        ("conditionalFormatting", "formula", &mut held.formats),
        ("dataValidation", "formula1", &mut held.validations),
    ] {
        for piece in part.split(&format!("<{name} ")).skip(1) {
            let element = piece.split(&format!("</{name}>")).next().unwrap_or("");
            let start = element.split('>').next().unwrap_or("");
            let Some(sqref) = attribute(&format!(" {start}"), "sqref").map(str::to_owned) else {
                continue;
            };
            let key = plain(content(element, formula).unwrap_or(""));
            let cells = rules.entry(key).or_default();
            for area in sqref.split_whitespace() {
                cells.extend(cells_of(area)?);
            }
        }
    }
    Ok(held)
}

/// Reads `part` as XML whose prefixes are all declared.
fn resolves(part: &str) -> TestResult {
    let mut reader = quick_xml::reader::NsReader::from_str(part);
    loop {
        match reader.read_event()? {
            Event::Start(tag) | Event::Empty(tag) => {
                for attribute in tag.attributes() {
                    let key = attribute?.key;
                    if key.as_namespace_binding().is_none()
                        && let (ResolveResult::Unknown(prefix), _) =
                            reader.resolver().resolve_attribute(key)
                    {
                        return Err(format!("prefix {prefix:?} is not declared").into());
                    }
                }
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

fn sheets_of(bytes: &[u8]) -> Result<[Held; 2], Box<dyn std::error::Error>> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))?;
    let mut sheet = |number: u32| -> Result<Held, Box<dyn std::error::Error>> {
        let mut text = String::new();
        archive
            .by_name(&format!("xl/worksheets/sheet{number}.xml"))?
            .read_to_string(&mut text)?;
        resolves(&text).map_err(|error| format!("sheet{number}: {error}: {text}"))?;
        held(&text)
    };
    Ok([sheet(1)?, sheet(2)?])
}

fn reference(sheet: &str, range: &str) -> Result<CellsRef, Box<dyn std::error::Error>> {
    let (from, to) = range.split_once(':').unwrap_or((range, range));
    Ok(CellsRef {
        sheet: sheet.to_owned(),
        first: at(from)?,
        last: at(to)?,
    })
}

/// A copy or a cut of `from` of S1 pasted at `to` of the sheet `into`.
struct Scenario {
    name: &'static str,
    cut: bool,
    from: &'static str,
    into: &'static str,
    to: &'static str,
}

/// Cuts and copies of what the sheet holds around its cells.
fn carried() -> Vec<Scenario> {
    let scenario = |name, cut, from, into, to| Scenario {
        name,
        cut,
        from,
        into,
        to,
    };
    vec![
        scenario("cut_all", true, "A1:E3", "S1", "H10"),
        scenario("copy_all", false, "A1:E3", "S1", "H10"),
        scenario("copy_part", false, "C1:C2", "S1", "H10"),
        scenario("cut_part_of_formats", true, "C2:C3", "S1", "H1"),
        scenario("cut_a_cell_of_a_merge", true, "A2", "S1", "H10"),
        scenario("copy_cells_of_a_merge", false, "A1:A3", "S1", "H10"),
        scenario("paste_over_validations", false, "A1:A3", "S1", "D1"),
        scenario("copy_to_another_sheet", false, "A1:E3", "S2", "H10"),
        scenario("cut_to_another_sheet", true, "A1:E3", "S2", "H10"),
        scenario("copy_over_a_larger_range", false, "C1:D2", "S1", "H1:I6"),
        scenario("cut_of_one_read_cell", true, "A1", "S1", "G5"),
        scenario("copy_relative", false, "F1:G3", "S1", "H10"),
        scenario("copy_part_of_relative", false, "F2:G3", "S1", "H10"),
        scenario("copy_relative_to_another_sheet", false, "F2:G3", "S2", "B7"),
        scenario("copy_relative_beside", false, "F2:G3", "S1", "F6"),
        scenario("cut_part_of_relative", true, "F2:G2", "S1", "I8"),
        scenario("cut_first_of_relative", true, "F1:G1", "S1", "I8"),
        scenario(
            "paste_over_the_first_of_relative",
            false,
            "A1:A2",
            "S1",
            "F1",
        ),
        scenario("paste_a_link_on_itself", false, "C3", "S1", "C3"),
        scenario("paste_over_a_link", false, "A1", "S1", "C3"),
        scenario("cut_a_column_of_a_merge", true, "B1:B1048576", "S1", "J1"),
        scenario("copy_a_column_of_a_merge", false, "B1:B1048576", "S1", "J1"),
        scenario("cut_columns_of_merges", true, "A1:C1048576", "S1", "J1"),
        scenario("paste_one_over_a_rule", false, "A1", "S1", "F2"),
        scenario("paste_two_over_a_rule", false, "A1:A2", "S1", "F1"),
        scenario("paste_one_over_a_validation", false, "A1", "S1", "G2"),
        scenario("paste_a_rule_over_a_rule", false, "C1", "S1", "E2"),
        scenario("paste_a_rule_on_itself", false, "F1:G3", "S1", "F1"),
    ]
}

/// Pastes over the conditional formats of the sheet, and merges that are partly taken.
fn covered() -> Vec<Scenario> {
    let scenario = |name, cut, from, into, to| Scenario {
        name,
        cut,
        from,
        into,
        to,
    };
    vec![
        scenario("cut_the_top_of_a_format", true, "L1:L2", "S1", "N8"),
        scenario("a_merged_cell_alone", false, "A2", "S1", "F2"),
        scenario(
            "over_the_start_of_a_format_in_a_row",
            false,
            "A1:B1",
            "S1",
            "A7",
        ),
        scenario(
            "over_the_start_of_a_long_format",
            false,
            "A1:A3",
            "S1",
            "L1",
        ),
        scenario(
            "over_the_middle_of_a_long_format",
            false,
            "A1:A2",
            "S1",
            "L2",
        ),
        scenario(
            "two_cells_over_the_start_of_a_format",
            false,
            "A2:A3",
            "S1",
            "F1",
        ),
        scenario("cells_over_a_whole_format", false, "A1:A3", "S1", "F1"),
        scenario(
            "over_the_start_of_an_absolute_format",
            false,
            "A1:A2",
            "S1",
            "C1",
        ),
        scenario(
            "over_the_start_of_a_second_format",
            false,
            "A1:A2",
            "S1",
            "E1",
        ),
        scenario(
            "empty_cells_over_the_start_of_a_format",
            false,
            "A3:A4",
            "S1",
            "C1",
        ),
        scenario(
            "another_column_over_the_start_of_a_format",
            false,
            "B3:B4",
            "S1",
            "C1",
        ),
        scenario(
            "two_cells_over_the_end_of_a_format",
            false,
            "A2:A3",
            "S1",
            "F2",
        ),
        scenario(
            "a_merge_and_its_cells_over_formats",
            false,
            "A1:B2",
            "S1",
            "F1",
        ),
        scenario(
            "a_merge_without_the_cells_it_covers",
            false,
            "A1:A2",
            "S1",
            "H1",
        ),
    ]
}

fn scenarios() -> Vec<Scenario> {
    let mut all = carried();
    all.extend(covered());
    all
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn what_is_around_the_cells_travels_with_them_as_in_the_oracle() -> TestResult {
    let source = format!("{DIR}/frame_source.xlsx");
    let bytes = package()?;
    std::fs::write(&source, &bytes)?;
    let scenarios = scenarios();
    let cases: Vec<Case> = scenarios
        .iter()
        .map(|scenario| {
            let (sheet, range) = ("S1".to_owned(), scenario.from.to_owned());
            let take = if scenario.cut {
                Op::Cut { sheet, range }
            } else {
                Op::Copy { sheet, range }
            };
            Case {
                name: scenario.name.to_owned(),
                sheets: vec![SheetSpec {
                    name: "S1".to_owned(),
                    cells: BTreeMap::new(),
                }],
                ops: vec![
                    Op::Open {
                        path: source.clone(),
                        filter: None,
                    },
                    take,
                    Op::Paste {
                        sheet: scenario.into.to_owned(),
                        cell: scenario.to.to_owned(),
                    },
                    Op::SaveAs {
                        format: Format::Xlsx,
                        path: format!("{DIR}/frame_oracle_{}.xlsx", scenario.name),
                        filter_options: None,
                    },
                ],
                reads: vec![],
            }
        })
        .collect();
    oracle::run(&cases)?.into_observed()?;
    let mut found = Vec::new();
    for scenario in &scenarios {
        let theirs = sheets_of(&std::fs::read(format!(
            "{DIR}/frame_oracle_{}.xlsx",
            scenario.name
        ))?)?;
        let mut workbook = sheetrs_xlsx::read(Cursor::new(&bytes))?;
        let target = reference("S1", scenario.from)?.into();
        apply(
            &mut workbook,
            &if scenario.cut {
                Operation::Cut { target }
            } else {
                Operation::Copy { target }
            },
        )?;
        apply(
            &mut workbook,
            &Operation::Paste {
                target: reference(scenario.into, scenario.to)?.into(),
            },
        )?;
        let mut written = Cursor::new(Vec::new());
        sheetrs_xlsx::write(&workbook, &mut written)?;
        let ours = sheets_of(written.get_ref())?;
        for (number, (mut ours, mut theirs)) in ours.into_iter().zip(theirs).enumerate() {
            // The office writes the formulas of the validations of a cut with the references
            // followed in some runs and as they were in others, so only their cells compare.
            if scenario.cut {
                ours.drop_validation_formulas();
                theirs.drop_validation_formulas();
            }
            if ours != theirs {
                found.push(format!(
                    "{} S{}:\n  oracle {theirs:?}\n  ours   {ours:?}",
                    scenario.name,
                    number + 1
                ));
            }
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn what_is_around_the_cells_is_placed_in_a_sheet_that_was_added() -> TestResult {
    let mut workbook = sheetrs_xlsx::read(Cursor::new(package()?))?;
    let clipboard = Clipboard::new();
    execute(
        &mut workbook,
        &[
            Operation::Copy {
                target: reference("S1", "A1:E3")?.into(),
            },
            Operation::AddSheet {
                name: "S3".to_owned(),
                position: 2,
            },
            Operation::Paste {
                target: reference("S3", "A1")?.into(),
            },
        ],
        sheetrs_calc::Clock::Fixed(45_000.0),
        &clipboard,
    )?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let mut archive = zip::ZipArchive::new(Cursor::new(written.into_inner()))?;
    let mut part = |name: &str| -> Result<String, Box<dyn std::error::Error>> {
        let mut text = String::new();
        archive.by_name(name)?.read_to_string(&mut text)?;
        Ok(text)
    };
    let sheet = part("xl/worksheets/sheet3.xml")?;
    resolves(&sheet)?;
    let held = held(&sheet)?;
    assert_eq!(held.merges, BTreeSet::from(["A2:B2".to_owned()]));
    assert_eq!(held.links, BTreeSet::from(["C3".to_owned()]));
    assert!(part("xl/worksheets/_rels/sheet3.xml.rels")?.contains("https://example.com/x"));
    Ok(())
}

/// Runs `operations` over [`package`] and gives the parts of the package that is written.
fn parts_after(
    operations: &[Operation],
) -> Result<BTreeMap<String, String>, Box<dyn std::error::Error>> {
    parts_of(package()?, operations)
}

/// The parts that the workbook of `bytes` is written with after `operations`.
fn parts_of(
    bytes: Vec<u8>,
    operations: &[Operation],
) -> Result<BTreeMap<String, String>, Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    execute(
        &mut workbook,
        operations,
        sheetrs_calc::Clock::Fixed(45_000.0),
        &Clipboard::new(),
    )?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let mut archive = zip::ZipArchive::new(Cursor::new(written.into_inner()))?;
    let mut parts = BTreeMap::new();
    for number in 0..archive.len() {
        let mut part = archive.by_index(number)?;
        let mut text = String::new();
        part.read_to_string(&mut text)?;
        parts.insert(part.name()?.into_owned(), text);
    }
    Ok(parts)
}

fn copy(range: &str) -> Result<Operation, Box<dyn std::error::Error>> {
    Ok(Operation::Copy {
        target: reference("S1", range)?.into(),
    })
}

fn paste(sheet: &str, range: &str) -> Result<Operation, Box<dyn std::error::Error>> {
    Ok(Operation::Paste {
        target: reference(sheet, range)?.into(),
    })
}

#[test]
fn a_merge_larger_than_the_repeated_cells_overlaps_no_other() -> TestResult {
    let parts = parts_after(&[copy("A2")?, paste("S2", "B1:B5")?])?;
    let merges = held(&parts["xl/worksheets/sheet2.xml"])?.merges;
    assert_eq!(
        merges,
        BTreeSet::from(["B1:C1", "B2:C2", "B3:C3", "B4:C4", "B5:C5"].map(str::to_owned))
    );
    Ok(())
}

#[test]
fn a_link_pasted_after_a_sheet_is_added_before_its_own_names_its_relationship() -> TestResult {
    let parts = parts_after(&[
        copy("C3")?,
        Operation::AddSheet {
            name: "S0".to_owned(),
            position: 0,
        },
        paste("S0", "A1")?,
    ])?;
    assert!(parts["xl/worksheets/sheet1.xml"].contains("r:id=\"rId1\""));
    assert!(parts["xl/worksheets/_rels/sheet1.xml.rels"].contains("https://example.com/x"));
    Ok(())
}

#[test]
fn a_cut_is_pasted_after_the_sheet_before_its_own_is_deleted() -> TestResult {
    let parts = parts_after(&[
        Operation::Cut {
            target: reference("S2", "A1")?.into(),
        },
        Operation::Delete {
            target: SheetRef {
                sheet: "S1".to_owned(),
            }
            .into(),
        },
        paste("S2", "B2")?,
    ])?;
    assert!(parts.contains_key("xl/worksheets/sheet1.xml"));
    Ok(())
}

#[test]
fn the_relationships_of_a_deleted_added_sheet_are_not_written() -> TestResult {
    let parts = parts_after(&[
        copy("C3")?,
        Operation::AddSheet {
            name: "S3".to_owned(),
            position: 2,
        },
        paste("S3", "A1")?,
        Operation::Delete {
            target: SheetRef {
                sheet: "S3".to_owned(),
            }
            .into(),
        },
    ])?;
    assert!(!parts.keys().any(|name| name.contains("frame")));
    Ok(())
}

#[test]
fn a_rule_whose_references_leave_the_sheet_takes_no_other_rule_with_it() -> TestResult {
    let parts = parts_after(&[copy("F3")?, paste("S1", "F1")?])?;
    let formats = held(&parts["xl/worksheets/sheet1.xml"])?.formats;
    assert!(
        formats.keys().any(|formula| !formula.contains("#REF!")),
        "{formats:?}"
    );
    Ok(())
}

/// A sheet with a conditional format and a validation that read cells of the first one.
fn reading_part() -> String {
    format!(
        "<worksheet xmlns=\"{MAIN}\"><sheetData/><conditionalFormatting sqref=\"A1:A3\">\
         <cfRule type=\"expression\" dxfId=\"0\" priority=\"1\"><formula>S1!$A$5&gt;0</formula>\
         </cfRule></conditionalFormatting><dataValidations count=\"1\"><dataValidation \
         type=\"custom\" sqref=\"C1:C3\"><formula1>SUM(S1!$A$4:$A$6)&gt;0</formula1>\
         </dataValidation></dataValidations></worksheet>"
    )
}

#[test]
fn deleted_rows_move_what_the_rules_of_other_sheets_read() -> TestResult {
    let mut workbook = sheetrs_xlsx::read(Cursor::new(package_with(reading_part())?))?;
    sheetrs_ops::apply(
        &mut workbook,
        &Operation::Delete {
            target: sheetrs_ops::RowsRef {
                sheet: "S1".to_owned(),
                first: 1,
                count: 1,
            }
            .into(),
        },
        sheetrs_ops::Clock::Local,
        &sheetrs_ops::Clipboard::new(),
    )?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let [_, second] = sheets_of(&written.into_inner())?;
    assert_eq!(second.formats.keys().collect::<Vec<_>>(), ["S1!$A$4&gt;0"]);
    assert_eq!(
        second.validations.keys().collect::<Vec<_>>(),
        ["SUM(S1!$A$3:$A$5)&gt;0"]
    );
    Ok(())
}

#[test]
fn a_duplicated_sheet_keeps_what_is_around_its_cells() -> TestResult {
    let parts = parts_after(&[Operation::DuplicateSheet {
        sheet: "S1".to_owned(),
        name: Some("S3".to_owned()),
        position: 2,
    }])?;
    let source = held(&parts["xl/worksheets/sheet1.xml"])?;
    assert_eq!(held(&parts["xl/worksheets/sheet3.xml"])?, source);
    assert!(parts["xl/worksheets/_rels/sheet3.xml.rels"].contains("https://example.com/x"));
    Ok(())
}

/// The text of the note of each cell that the comments part of the sheet at `number` holds.
fn notes_of(
    parts: &BTreeMap<String, String>,
    number: usize,
) -> Result<BTreeMap<String, String>, Box<dyn std::error::Error>> {
    let rels = &parts[&format!("xl/worksheets/_rels/sheet{number}.xml.rels")];
    let target = rels
        .split("<Relationship ")
        .find(|tag| tag.contains("/comments\""))
        .and_then(|tag| tag.split("Target=\"").nth(1))
        .and_then(|rest| rest.split('"').next())
        .ok_or("no comments")?;
    let name = target.trim_start_matches('/').trim_start_matches("../");
    let part = parts
        .get(name)
        .or_else(|| parts.get(&format!("xl/{name}")))
        .ok_or("no comments part")?;
    Ok(part
        .split("<comment ")
        .skip(1)
        .filter_map(|comment| {
            let cell = comment.split("ref=\"").nth(1)?.split('"').next()?;
            let text = comment.split("<t>").nth(1)?.split("</t>").next()?;
            Some((cell.to_owned(), text.to_owned()))
        })
        .collect())
}

fn noted(cells: &[(&str, &str)]) -> BTreeMap<String, String> {
    cells
        .iter()
        .map(|(cell, text)| ((*cell).to_owned(), (*text).to_owned()))
        .collect()
}

#[test]
fn the_notes_of_copied_cells_go_with_them() -> TestResult {
    let parts = parts_of(noted_package()?, &[copy("A1:A3")?, paste("S2", "C1")?])?;
    assert_eq!(
        notes_of(&parts, 2)?,
        noted(&[("C1", "first"), ("C2", "second")])
    );
    Ok(())
}

#[test]
fn a_pasted_cell_without_a_note_takes_away_the_one_under_it() -> TestResult {
    let parts = parts_of(noted_package()?, &[copy("B1")?, paste("S1", "A1")?])?;
    assert_eq!(notes_of(&parts, 1)?, noted(&[("A2", "second")]));
    Ok(())
}

#[test]
fn the_notes_of_cut_cells_move_with_them() -> TestResult {
    let parts = parts_of(
        noted_package()?,
        &[
            Operation::Cut {
                target: reference("S1", "A1:A3")?.into(),
            },
            paste("S1", "D1")?,
        ],
    )?;
    assert_eq!(
        notes_of(&parts, 1)?,
        noted(&[("D1", "first"), ("D2", "second")])
    );
    Ok(())
}

#[test]
fn a_duplicated_sheet_has_the_notes_of_its_source() -> TestResult {
    let parts = parts_of(
        noted_package()?,
        &[Operation::DuplicateSheet {
            sheet: "S1".to_owned(),
            name: Some("S3".to_owned()),
            position: 2,
        }],
    )?;
    assert_eq!(notes_of(&parts, 3)?, notes_of(&parts, 1)?);
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_duplicated_sheet_holds_around_its_cells_what_that_of_the_oracle_holds() -> TestResult {
    let source = format!("{DIR}/frame_duplicate_source.xlsx");
    std::fs::write(&source, package()?)?;
    let saved = format!("{DIR}/frame_oracle_duplicate.xlsx");
    oracle::run(&[Case {
        name: "duplicate".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: vec![
            Op::Open {
                path: source,
                filter: None,
            },
            Op::DuplicateSheet {
                sheet: "S1".to_owned(),
                name: Some("S3".to_owned()),
                position: 2,
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: saved.clone(),
                filter_options: None,
            },
        ],
        reads: vec![],
    }])?
    .into_observed()?;
    let mut archive = zip::ZipArchive::new(Cursor::new(std::fs::read(saved)?))?;
    let mut theirs = String::new();
    archive
        .by_name("xl/worksheets/sheet3.xml")?
        .read_to_string(&mut theirs)?;
    let parts = parts_after(&[Operation::DuplicateSheet {
        sheet: "S1".to_owned(),
        name: Some("S3".to_owned()),
        position: 2,
    }])?;
    assert_eq!(held(&parts["xl/worksheets/sheet3.xml"])?, held(&theirs)?);
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn deleted_rows_leave_the_rules_of_other_sheets_as_in_the_oracle() -> TestResult {
    let bytes = package_with(reading_part())?;
    let source = format!("{DIR}/frame_elsewhere_source.xlsx");
    std::fs::write(&source, &bytes)?;
    let saved = format!("{DIR}/frame_oracle_elsewhere.xlsx");
    oracle::run(&[Case {
        name: "elsewhere".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: vec![
            Op::Open {
                path: source,
                filter: None,
            },
            Op::DeleteRows {
                sheet: "S1".to_owned(),
                rows: "2".to_owned(),
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: saved.clone(),
                filter_options: None,
            },
        ],
        reads: vec![],
    }])?
    .into_observed()?;
    let [_, theirs] = sheets_of(&std::fs::read(saved)?)?;
    let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    sheetrs_ops::apply(
        &mut workbook,
        &Operation::Delete {
            target: sheetrs_ops::RowsRef {
                sheet: "S1".to_owned(),
                first: 1,
                count: 1,
            }
            .into(),
        },
        sheetrs_ops::Clock::Local,
        &sheetrs_ops::Clipboard::new(),
    )?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let [_, ours] = sheets_of(&written.into_inner())?;
    assert_eq!(ours, theirs);
    Ok(())
}

const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006";

/// A package whose second sheet shows a chart of `S1!$A$4:$A$6`.
fn charted_package() -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut parts = parts_with(format!(
        "<worksheet xmlns=\"{MAIN}\" xmlns:r=\"{RELATIONSHIPS}\"><sheetData/><drawing \
         r:id=\"rId1\"/></worksheet>"
    ));
    for (name, text) in &mut parts {
        if *name == "[Content_Types].xml" {
            *text = text.replace(
                "</Types>",
                "<Override PartName=\"/xl/drawings/drawing1.xml\" ContentType=\"application/\
                 vnd.openxmlformats-officedocument.drawing+xml\"/><Override \
                 PartName=\"/xl/charts/chart1.xml\" ContentType=\"application/\
                 vnd.openxmlformats-officedocument.drawingml.chart+xml\"/></Types>",
            );
        }
    }
    let relationship = |kind: &str, target: &str| {
        format!(
            "<Relationships xmlns=\"{PACKAGE}\"><Relationship Id=\"rId1\" \
             Type=\"{RELATIONSHIPS}/{kind}\" Target=\"{target}\"/></Relationships>"
        )
    };
    parts.push((
        "xl/worksheets/_rels/sheet2.xml.rels",
        relationship("drawing", "../drawings/drawing1.xml"),
    ));
    parts.push((
        "xl/drawings/_rels/drawing1.xml.rels",
        relationship("chart", "../charts/chart1.xml"),
    ));
    parts.push((
        "xl/drawings/drawing1.xml",
        format!(
            "<xdr:wsDr xmlns:xdr=\"{DRAWING}/spreadsheetDrawing\" xmlns:a=\"{DRAWING}/main\">\
             <xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>\
             <xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col>\
             <xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>\
             <xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Chart 1\"/>\
             <xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData \
             uri=\"{DRAWING}/chart\"><c:chart xmlns:c=\"{DRAWING}/chart\" \
             xmlns:r=\"{RELATIONSHIPS}\" r:id=\"rId1\"/></a:graphicData></a:graphic>\
             </xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"
        ),
    ));
    parts.push((
        "xl/charts/chart1.xml",
        format!(
            "<c:chartSpace xmlns:c=\"{DRAWING}/chart\" xmlns:a=\"{DRAWING}/main\"><c:chart>\
             <c:plotArea><c:barChart><c:barDir val=\"col\"/><c:ser><c:idx val=\"0\"/><c:order \
             val=\"0\"/><c:val><c:numRef><c:f>S1!$A$4:$A$6</c:f></c:numRef></c:val></c:ser>\
             <c:axId val=\"1\"/><c:axId val=\"2\"/></c:barChart><c:catAx><c:axId val=\"1\"/>\
             <c:scaling/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/></c:catAx><c:valAx><c:axId \
             val=\"2\"/><c:scaling/><c:axPos val=\"l\"/><c:crossAx val=\"1\"/></c:valAx>\
             </c:plotArea></c:chart></c:chartSpace>"
        ),
    ));
    zipped(&parts)
}

/// The formulas of the series of the charts of a package, without the apostrophes of their sheets.
fn series_of(bytes: &[u8]) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))?;
    let mut found = Vec::new();
    for number in 0..archive.len() {
        let mut part = archive.by_index(number)?;
        if !part.name()?.starts_with("xl/charts/chart") {
            continue;
        }
        let mut text = String::new();
        part.read_to_string(&mut text)?;
        let values = text.split("<c:val>").skip(1);
        found.extend(
            values.filter_map(|value| Some(plain(value.split("<c:f>").nth(1)?.split('<').next()?))),
        );
    }
    Ok(found)
}

fn written_after(operation: &Operation) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_xlsx::read(Cursor::new(charted_package()?))?;
    sheetrs_ops::apply(
        &mut workbook,
        operation,
        sheetrs_ops::Clock::Local,
        &sheetrs_ops::Clipboard::new(),
    )?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    Ok(written.into_inner())
}

fn delete_second_row() -> Operation {
    Operation::Delete {
        target: sheetrs_ops::RowsRef {
            sheet: "S1".to_owned(),
            first: 1,
            count: 1,
        }
        .into(),
    }
}

fn rename_first() -> Operation {
    Operation::RenameSheet {
        sheet: "S1".to_owned(),
        name: "Data".to_owned(),
    }
}

#[test]
fn the_series_of_a_chart_follow_deleted_rows() -> TestResult {
    let series = series_of(&written_after(&delete_second_row())?)?;
    assert_eq!(series, ["S1!$A$3:$A$5"]);
    Ok(())
}

#[test]
fn the_series_of_a_chart_read_the_renamed_sheet() -> TestResult {
    let series = series_of(&written_after(&rename_first())?)?;
    assert_eq!(series, ["Data!$A$4:$A$6"]);
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_series_of_a_chart_are_after_a_deletion_and_a_rename_those_of_the_oracle() -> TestResult {
    let source = format!("{DIR}/frame_chart_source.xlsx");
    std::fs::write(&source, charted_package()?)?;
    let saved = format!("{DIR}/frame_oracle_chart.xlsx");
    oracle::run(&[Case {
        name: "chart".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: vec![
            Op::Open {
                path: source,
                filter: None,
            },
            Op::DeleteRows {
                sheet: "S1".to_owned(),
                rows: "2".to_owned(),
            },
            Op::RenameSheet {
                sheet: "S1".to_owned(),
                name: "Data".to_owned(),
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: saved.clone(),
                filter_options: None,
            },
        ],
        reads: vec![],
    }])?
    .into_observed()?;
    assert_eq!(series_of(&std::fs::read(saved)?)?, ["Data!$A$3:$A$5"]);
    Ok(())
}

#[test]
fn a_formula_of_a_calculated_column_follows_the_rows_it_reads() -> TestResult {
    let mut parts = parts_with(format!(
        "<worksheet xmlns=\"{MAIN}\" xmlns:r=\"{RELATIONSHIPS}\"><sheetData/><tableParts \
         count=\"1\"><tablePart r:id=\"rId1\"/></tableParts></worksheet>"
    ));
    parts.push((
        "xl/worksheets/_rels/sheet2.xml.rels",
        format!(
            "<Relationships xmlns=\"{PACKAGE}\"><Relationship Id=\"rId1\" \
             Type=\"{RELATIONSHIPS}/table\" Target=\"../tables/table1.xml\"/></Relationships>"
        ),
    ));
    parts.push((
        "xl/tables/table1.xml",
        format!(
            "<table xmlns=\"{MAIN}\" id=\"1\" name=\"T\" displayName=\"T\" ref=\"A1:A3\">\
             <tableColumns count=\"1\"><tableColumn id=\"1\" name=\"a\"><calculatedColumnFormula>\
             S1!A5*2</calculatedColumnFormula></tableColumn></tableColumns></table>"
        ),
    ));
    let written = parts_of(zipped(&parts)?, &[delete_second_row()])?;
    assert_eq!(
        written
            .get("xl/tables/table1.xml")
            .and_then(|text| text.split("<calculatedColumnFormula>").nth(1))
            .and_then(|rest| rest.split('<').next()),
        Some("'S1'!A4*2")
    );
    Ok(())
}

#[test]
fn a_repeated_paste_puts_a_note_in_each_of_its_places() -> TestResult {
    let parts = parts_of(noted_package()?, &[copy("A1:A2")?, paste("S2", "C1:C4")?])?;
    assert_eq!(
        notes_of(&parts, 2)?,
        noted(&[
            ("C1", "first"),
            ("C2", "second"),
            ("C3", "first"),
            ("C4", "second")
        ])
    );
    Ok(())
}

/// The workbook after `replacement` is typed over the number of `A1` of its first sheet.
fn typed_over(replacement: &str) -> Result<sheetrs_core::Workbook, Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_xlsx::read(Cursor::new(package()?))?;
    sheetrs_ops::apply(
        &mut workbook,
        &Operation::FindReplace {
            within: sheetrs_ops::Reference::from(reference("S1", "A1")?).into(),
            search: sheetrs_ops::Search {
                text: "1".to_owned(),
                matching: sheetrs_ops::Matching::Whole,
                case_sensitive: false,
                by_row: false,
                syntax: sheetrs_ops::Syntax::Text,
                look_in: sheetrs_ops::SearchIn::Values,
                filtered_rows: false,
            },
            replacement: replacement.to_owned(),
        },
        sheetrs_ops::Clock::Local,
        &sheetrs_ops::Clipboard::new(),
    )?;
    Ok(workbook)
}

/// The number format of `A1` of the first sheet after `replacement` is typed over its number.
fn format_typed(replacement: &str) -> Result<String, Box<dyn std::error::Error>> {
    let workbook = typed_over(replacement)?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let read = sheetrs_xlsx::read(Cursor::new(written.into_inner()))?;
    Ok(read
        .number_format_of(0, CellPos { row: 0, col: 0 })
        .to_owned())
}

#[test]
fn a_typed_date_and_time_keep_their_formats_in_a_written_document() -> TestResult {
    for text in [
        "TRUE",
        "1/2/2020",
        "2020-01-02",
        "12:30",
        "2020-01-02T10:00:00",
    ] {
        let code = format_typed(text)?;
        let workbook = typed_over(text)?;
        let mut written = Cursor::new(Vec::new());
        sheetrs_ods::write(&workbook, &mut written)?;
        let read = sheetrs_ods::read(Cursor::new(written.into_inner()))?;
        // ODS writes the `T` of ISO 8601 as a text, which the reader gives back between quotes.
        let kept = read
            .number_format_of(0, CellPos { row: 0, col: 0 })
            .replace("\"T\"", "\\T");
        assert_eq!(kept, code, "{text}");
    }
    Ok(())
}

#[test]
fn a_typed_percentage_gives_its_format_to_the_written_package() -> TestResult {
    assert_eq!(format_typed("50%")?, "0.00%");
    Ok(())
}

#[test]
fn a_typed_date_gives_its_format_to_the_written_package() -> TestResult {
    assert_eq!(format_typed("1/2/2020")?, "MM/DD/YY");
    Ok(())
}

#[test]
fn a_typed_plain_number_keeps_the_general_format() -> TestResult {
    assert_eq!(format_typed("7")?, "General");
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn typed_values_take_the_formats_that_the_oracle_gives_them() -> TestResult {
    let source = format!("{DIR}/frame_typed_source.xlsx");
    std::fs::write(&source, package()?)?;
    let typed = [
        "50%",
        "1/2/2020",
        "2020-01-02",
        "12:30",
        "25:00",
        "1/2/2020 10:00",
        "2020-01-02 10:00",
        "15-Jan-2023",
        "1e3",
        "$5",
        "1 1/2",
        "7",
    ];
    let mut differences = Vec::new();
    for (number, text) in typed.into_iter().enumerate() {
        let saved = format!("{DIR}/frame_oracle_typed_{number}.xlsx");
        oracle::run(&[Case {
            name: "typed".to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells: BTreeMap::new(),
            }],
            ops: vec![
                Op::Open {
                    path: source.clone(),
                    filter: None,
                },
                Op::FindReplace {
                    sheet: "S1".to_owned(),
                    range: "A1".to_owned(),
                    search: "1".to_owned(),
                    replace: text.to_owned(),
                    case_sensitive: false,
                    whole_cell: true,
                    values: true,
                    options: sheetrs_testkit::case::SearchOptions::default(),
                },
                Op::SaveAs {
                    format: Format::Xlsx,
                    path: saved.clone(),
                    filter_options: None,
                },
            ],
            reads: vec![],
        }])?
        .into_observed()?;
        let theirs = sheetrs_xlsx::read(Cursor::new(std::fs::read(saved)?))?
            .number_format_of(0, CellPos { row: 0, col: 0 })
            .to_owned();
        let ours = format_typed(text)?;
        if ours != theirs {
            differences.push(format!("{text:?}: {ours} against {theirs}"));
        }
    }
    assert!(differences.is_empty(), "{}", differences.join("\n"));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn typed_values_of_other_locales_take_the_formats_that_the_oracle_gives_them() -> TestResult {
    let source = format!("{DIR}/frame_typed_locale_source.xlsx");
    std::fs::write(&source, package()?)?;
    let mut differences = Vec::new();
    for (tag, typed) in [
        ("es-CO", ["12%", "1/2/2024", "12:30", "$5", "1 1/2"]),
        ("es-ES", ["12%", "1/2/2024", "12:30", "€5", "1 1/2"]),
        ("de-DE", ["12%", "12:30", "25:00", "€5", "2024-01-02"]),
        (
            "pt-BR",
            ["12%", "1/2/2024", "12:30", "R$5", "1/2/2024 10:00"],
        ),
    ] {
        let locale = sheetrs_core::Locale::from_tag(tag)?;
        for (number, text) in typed.into_iter().enumerate() {
            let saved = format!("{DIR}/frame_oracle_typed_{tag}_{number}.xlsx");
            let case = Case {
                name: "typed".to_owned(),
                sheets: vec![SheetSpec {
                    name: "S1".to_owned(),
                    cells: BTreeMap::new(),
                }],
                ops: vec![
                    Op::Open {
                        path: source.clone(),
                        filter: None,
                    },
                    Op::FindReplace {
                        sheet: "S1".to_owned(),
                        range: "A1".to_owned(),
                        search: "1".to_owned(),
                        replace: text.to_owned(),
                        case_sensitive: false,
                        whole_cell: true,
                        values: true,
                        options: sheetrs_testkit::case::SearchOptions::default(),
                    },
                    Op::SaveAs {
                        format: Format::Xlsx,
                        path: saved.clone(),
                        filter_options: None,
                    },
                ],
                reads: vec![],
            };
            oracle::run_in_locale(&[case], Some(tag))?.into_observed()?;
            let theirs = sheetrs_xlsx::read(Cursor::new(std::fs::read(saved)?))?
                .number_format_of(0, CellPos { row: 0, col: 0 })
                .to_owned();
            let ours = sheetrs_formula::typed_format(text, &locale);
            if ours.as_deref() != Some(&theirs) {
                differences.push(format!("{tag} {text:?}: {ours:?} against {theirs:?}"));
            }
        }
    }
    assert!(differences.is_empty(), "{}", differences.join("\n"));
    Ok(())
}

#[test]
fn deletions_of_a_sheet_with_drawings_keep_their_order() -> TestResult {
    let workbook = sheetrs_xlsx::read(Cursor::new(charted_package()?))?;
    let plan = [ops::delete_rows("S2", 0..1), ops::delete_rows("S2", 0..1)];
    assert_eq!(
        sheetrs_ops::optimize(&workbook, &plan).operations().len(),
        2
    );
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_duplicated_sheet_holds_the_shared_and_array_formulas_of_that_of_the_oracle() -> TestResult {
    let mut parts = parts_with(format!(
        "<worksheet xmlns=\"{MAIN}\"><sheetData/></worksheet>"
    ));
    for (name, text) in &mut parts {
        if *name == "xl/worksheets/sheet1.xml" {
            *text = format!(
                "<worksheet xmlns=\"{MAIN}\"><sheetData>\
                 <row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f t=\"shared\" ref=\"B1:B3\" si=\"0\">A1*2+$A$1</f></c>\
                 <c r=\"C1\"><f t=\"array\" ref=\"C1:C3\">A1:A3*3</f></c></row>\
                 <row r=\"2\"><c r=\"A2\"><v>2</v></c><c r=\"B2\"><f t=\"shared\" si=\"0\"/></c></row>\
                 <row r=\"3\"><c r=\"A3\"><v>3</v></c><c r=\"B3\"><f t=\"shared\" si=\"0\"/></c></row>\
                 </sheetData></worksheet>"
            );
        }
    }
    let bytes = zipped(&parts)?;
    let source = format!("{DIR}/frame_shared_source.xlsx");
    std::fs::write(&source, &bytes)?;
    let duplicate = Operation::DuplicateSheet {
        sheet: "S1".to_owned(),
        name: Some("S3".to_owned()),
        position: 2,
    };
    let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    execute(
        &mut workbook,
        &[duplicate],
        sheetrs_calc::Clock::Fixed(45_000.0),
        &Clipboard::new(),
    )?;
    let ours = format!("{DIR}/frame_shared_ours.xlsx");
    sheetrs_xlsx::write(&workbook, std::fs::File::create(&ours)?)?;
    // The cells of the copy that the oracle makes, and those of ours as the oracle reads them.
    let read = |name: &str, path: String, copied: bool| Case {
        name: name.to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: std::iter::once(Op::Open { path, filter: None })
            .chain(copied.then(|| Op::DuplicateSheet {
                sheet: "S1".to_owned(),
                name: Some("S3".to_owned()),
                position: 2,
            }))
            .collect(),
        reads: vec![sheetrs_testkit::case::Read {
            sheet: "S3".to_owned(),
            range: "A1:C3".to_owned(),
        }],
    };
    let observed =
        oracle::run(&[read("theirs", source, true), read("ours", ours, false)])?.into_observed()?;
    assert_eq!(observed[1].reads[0].cells, observed[0].reads[0].cells);
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_renamed_sheet_leaves_the_rules_around_the_cells_as_in_the_oracle() -> TestResult {
    let bytes = package_with(reading_part())?;
    let source = format!("{DIR}/frame_rename_source.xlsx");
    std::fs::write(&source, &bytes)?;
    let saved = format!("{DIR}/frame_oracle_rename.xlsx");
    oracle::run(&[Case {
        name: "rename".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: vec![
            Op::Open {
                path: source,
                filter: None,
            },
            Op::RenameSheet {
                sheet: "S1".to_owned(),
                name: "New name".to_owned(),
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: saved.clone(),
                filter_options: None,
            },
        ],
        reads: vec![],
    }])?
    .into_observed()?;
    let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    sheetrs_ops::apply(
        &mut workbook,
        &Operation::RenameSheet {
            sheet: "S1".to_owned(),
            name: "New name".to_owned(),
        },
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    )?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let ours = sheets_of(&written.into_inner())?;
    let theirs = sheets_of(&std::fs::read(saved)?)?;
    for (ours, theirs) in ours.iter().zip(&theirs) {
        assert_eq!(ours, theirs);
    }
    Ok(())
}

/// Three sheets whose names the package keeps in every way: print areas, print titles, the range
/// of an automatic filter and a name of one sheet that reads another. The view starts its tabs
/// at the third.
fn named_package(
    first: &str,
    filter_named: bool,
    filter: &str,
) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut parts = parts_with(format!(
        "<worksheet xmlns=\"{MAIN}\"><sheetData/></worksheet>"
    ));
    for (name, text) in &mut parts {
        match *name {
            "[Content_Types].xml" => {
                *text = text.replace(
                    "</Types>",
                    &format!(
                        "<Override PartName=\"/xl/worksheets/sheet3.xml\" \
                         ContentType=\"{TYPES}.worksheet+xml\"/></Types>"
                    ),
                );
            }
            "xl/_rels/workbook.xml.rels" => {
                *text = text.replace(
                    "</Relationships>",
                    &format!(
                        "<Relationship Id=\"rId4\" Type=\"{RELATIONSHIPS}/worksheet\" \
                         Target=\"worksheets/sheet3.xml\"/></Relationships>"
                    ),
                );
            }
            "xl/workbook.xml" => {
                *text = text.replace(
                    "<sheets>",
                    "<bookViews><workbookView firstSheet=\"2\" activeTab=\"2\"/></bookViews><sheets>",
                );
                *text = text.replace(
                    "</sheets>",
                    "<sheet name=\"S3\" sheetId=\"3\" r:id=\"rId4\"/></sheets><definedNames>\
                     <definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">'S1'!$A$1:$B$2</definedName>\
                     <definedName name=\"reader\" localSheetId=\"1\">S1!$A$1</definedName>\
                     <definedName name=\"_xlnm.Print_Titles\" localSheetId=\"2\">S3!$1:$1</definedName>\
                     <definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"2\" hidden=\"1\">S3!$A$1:$A$2</definedName>\
                     <definedName name=\"_xlnm.Print_Area\" localSheetId=\"2\">S3!$A$1:$C$3</definedName>\
                     </definedNames>",
                );
            }
            _ => {}
        }
        if *name == "xl/workbook.xml" {
            *text = text.replace("name=\"S1\" ", &format!("name=\"S1\" {first}"));
            if !filter_named {
                *text = text.replace("_xlnm._FilterDatabase", "unfiltered");
            }
        }
    }
    parts.push((
        "xl/worksheets/sheet3.xml",
        format!(
            "<worksheet xmlns=\"{MAIN}\"><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row>\
             <row r=\"2\"><c r=\"A2\"><v>2</v></c></row></sheetData>{filter}</worksheet>"
        ),
    ));
    zipped(&parts)
}

/// The first tab the view of a workbook part starts at, and its defined names: name, sheet,
/// whether hidden and text without the quotes of the sheets.
type BookNames = (Option<String>, Vec<(String, Option<String>, bool, String)>);

fn book_names(part: &str) -> Result<BookNames, Box<dyn std::error::Error>> {
    let mut reader = quick_xml::NsReader::from_str(part);
    let mut first = None;
    let mut names = Vec::new();
    loop {
        match reader.read_resolved_event()? {
            (_, Event::Start(tag) | Event::Empty(tag)) => {
                let value = |wanted: &str| -> Result<Option<String>, Box<dyn std::error::Error>> {
                    Ok(tag
                        .try_get_attribute(wanted)?
                        .map(|found| found.value.into_owned()))
                };
                match tag.local_name().as_ref() {
                    "workbookView" => first = value("firstSheet")?,
                    "definedName" => {
                        let name = value("name")?.unwrap_or_default();
                        let sheet = value("localSheetId")?;
                        let hidden = matches!(value("hidden")?.as_deref(), Some("1" | "true"));
                        let text = reader.read_text(tag.name())?.to_string();
                        names.push((
                            name,
                            sheet,
                            hidden,
                            text.replace("&apos;", "").replace('\'', ""),
                        ));
                    }
                    _ => {}
                }
            }
            (_, Event::Eof) => break,
            _ => {}
        }
    }
    names.sort();
    Ok((first, names))
}

/// A package of [`named_package`] and the operations on it: a label, what goes in the entry of
/// the first sheet, whether the package names its filter, the filter and the operations, each as
/// the oracle and as the model take it.
type SheetChange = (
    &'static str,
    &'static str,
    bool,
    &'static str,
    Vec<(Op, Operation)>,
);

fn sheet_changes() -> Vec<SheetChange> {
    let sheet = |name: &str| name.to_owned();
    let delete = |name: &str| {
        (
            Op::DeleteSheet { sheet: sheet(name) },
            Operation::Delete {
                target: SheetRef { sheet: sheet(name) }.into(),
            },
        )
    };
    let copy = |name: &str| {
        (
            Op::DuplicateSheet {
                sheet: sheet("S3"),
                name: Some(sheet(name)),
                position: 1,
            },
            Operation::DuplicateSheet {
                sheet: sheet("S3"),
                name: Some(sheet(name)),
                position: 1,
            },
        )
    };
    let add = (
        Op::AddSheet {
            name: sheet("N"),
            position: 0,
        },
        Operation::AddSheet {
            name: sheet("N"),
            position: 0,
        },
    );
    let moved = (
        Op::MoveSheet {
            sheet: sheet("S3"),
            position: 0,
        },
        Operation::MoveSheet {
            sheet: sheet("S3"),
            position: 0,
        },
    );
    let hidden = "state=\"hidden\" ";
    let filter = "<autoFilter ref=\"A1:A2\"/>";
    // Longer than the name the package has, over two lines and from the last corner.
    let other = "<autoFilter\nref=\"A3:A1\"/>";
    Vec::from([
        ("delete", "", true, filter, vec![delete("S1")]),
        ("add", "", true, filter, vec![add]),
        ("move", "", true, filter, vec![moved]),
        ("copy", "", true, filter, vec![copy("C")]),
        (
            "copy_again",
            "",
            true,
            filter,
            vec![copy("C"), delete("C"), copy("D")],
        ),
        ("hidden_first", hidden, true, filter, vec![]),
        ("unnamed_filter", "", false, filter, vec![copy("C")]),
        ("other_filter", "", true, other, vec![copy("C")]),
    ])
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn changes_of_sheets_leave_the_names_and_first_tab_as_in_the_oracle() -> TestResult {
    for (label, first, filter_named, filter, operations) in sheet_changes() {
        let bytes = named_package(first, filter_named, filter)?;
        let source = format!("{DIR}/frame_named_{label}.xlsx");
        std::fs::write(&source, &bytes)?;
        let saved = format!("{DIR}/frame_oracle_named_{label}.xlsx");
        let (theirs, ours): (Vec<_>, Vec<_>) = operations.into_iter().unzip();
        let mut ops = vec![Op::Open {
            path: source,
            filter: None,
        }];
        ops.extend(theirs);
        ops.push(Op::SaveAs {
            format: Format::Xlsx,
            path: saved.clone(),
            filter_options: None,
        });
        oracle::run(&[Case {
            name: label.to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells: BTreeMap::new(),
            }],
            ops,
            reads: vec![],
        }])?
        .into_observed()?;
        let mut archive = zip::ZipArchive::new(Cursor::new(std::fs::read(saved)?))?;
        let mut part = String::new();
        archive
            .by_name("xl/workbook.xml")?
            .read_to_string(&mut part)?;
        let parts = parts_of(bytes, &ours)?;
        assert_eq!(
            book_names(&parts["xl/workbook.xml"])?,
            book_names(&part)?,
            "{label}"
        );
    }
    Ok(())
}

/// A deletion or insertion of lines in the filtered sheet: a label and the operation, as the
/// oracle and as the model take it.
fn filtered_line_changes() -> Vec<(&'static str, Op, Operation)> {
    let sheet = || "S3".to_owned();
    let columns = |label, text: &str, first, count| {
        (
            label,
            Op::DeleteColumns {
                sheet: sheet(),
                columns: text.to_owned(),
            },
            Operation::Delete {
                target: sheetrs_ops::ColumnsRef {
                    sheet: sheet(),
                    first,
                    count,
                }
                .into(),
            },
        )
    };
    let inserted = |label, text: &str, first, count| {
        (
            label,
            Op::AddColumns {
                sheet: sheet(),
                columns: text.to_owned(),
            },
            Operation::Insert {
                target: sheetrs_ops::ColumnsRef {
                    sheet: sheet(),
                    first,
                    count,
                }
                .into(),
            },
        )
    };
    let rows = |label, text: &str, first, count| {
        (
            label,
            Op::DeleteRows {
                sheet: sheet(),
                rows: text.to_owned(),
            },
            Operation::Delete {
                target: sheetrs_ops::RowsRef {
                    sheet: sheet(),
                    first,
                    count,
                }
                .into(),
            },
        )
    };
    Vec::from([
        columns("col_before", "A:A", 0, 1),
        columns("col_unfiltered", "B:B", 1, 1),
        columns("col_filtered", "C:C", 2, 1),
        columns("cols_all", "B:C", 1, 2),
        inserted("col_inside", "C:C", 2, 1),
        inserted("col_at_first", "B:B", 1, 1),
        rows("row_header", "2:2", 1, 1),
        rows("rows_data", "3:4", 2, 2),
        rows("rows_all", "2:4", 1, 3),
        rows("row_above", "1:1", 0, 1),
    ])
}

/// A filter over `B2:E4` with conditions on its first, second and fourth columns.
fn several_conditions() -> &'static str {
    "<autoFilter ref=\"B2:E4\"><filterColumn colId=\"0\"><filters><filter val=\"1\"/></filters>\
     </filterColumn><filterColumn colId=\"1\"><filters><filter val=\"2\"/></filters></filterColumn>\
     <filterColumn colId=\"3\"><filters><filter val=\"3\"/></filters></filterColumn></autoFilter>"
}

/// The automatic filter of a sheet part without the space between its elements, if it has one.
fn filter_element(part: &str) -> Option<String> {
    let rest = &part[part.find("<autoFilter")?..];
    let end = rest.find("</autoFilter>").map_or_else(
        || rest.find('>').map_or(rest.len(), |at| at + 1),
        |at| at + "</autoFilter>".len(),
    );
    Some(rest[..end].to_owned())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn changes_of_lines_leave_the_automatic_filter_as_in_the_oracle() -> TestResult {
    let filter = "<autoFilter ref=\"B2:C4\"><filterColumn colId=\"1\"><filters><filter val=\"1\"/>\
                  </filters></filterColumn></autoFilter>";
    let sorted = "<autoFilter ref=\"B2:D4\"><sortState ref=\"B3:D4\"><sortCondition ref=\"C3:C4\"/>\
                  </sortState></autoFilter>";
    // A sort is compared only where the deleted columns are before the one it sorts by.
    let cases = filtered_line_changes()
        .into_iter()
        .map(|change| (filter, change))
        .chain(
            filtered_line_changes()
                .into_iter()
                .map(|(label, theirs, ours)| {
                    (
                        several_conditions(),
                        (format!("several_{label}"), theirs, ours),
                    )
                })
                .map(|(filter, (label, theirs, ours))| {
                    (filter, (label.leak() as &str, theirs, ours))
                }),
        )
        .chain(
            filtered_line_changes()
                .into_iter()
                .filter(|change| change.0 == "col_before")
                .map(|(_, theirs, ours)| (sorted, ("col_before_sort", theirs, ours))),
        );
    for (filter, (label, theirs, ours)) in cases {
        let bytes = named_package("", true, filter)?;
        let source = format!("{DIR}/frame_filtered_{label}_source.xlsx");
        std::fs::write(&source, &bytes)?;
        let saved = format!("{DIR}/frame_oracle_filtered_{label}.xlsx");
        oracle::run(&[Case {
            name: label.to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells: BTreeMap::new(),
            }],
            ops: vec![
                Op::Open {
                    path: source,
                    filter: None,
                },
                theirs,
                Op::SaveAs {
                    format: Format::Xlsx,
                    path: saved.clone(),
                    filter_options: None,
                },
            ],
            reads: vec![],
        }])?
        .into_observed()?;
        let mut archive = zip::ZipArchive::new(Cursor::new(std::fs::read(saved)?))?;
        let mut book = String::new();
        archive
            .by_name("xl/workbook.xml")?
            .read_to_string(&mut book)?;
        let mut sheet = String::new();
        archive
            .by_name("xl/worksheets/sheet3.xml")?
            .read_to_string(&mut sheet)?;
        let parts = parts_of(bytes, &[ours])?;
        assert_eq!(
            filter_element(&parts["xl/worksheets/sheet3.xml"]),
            filter_element(&sheet),
            "{label}"
        );
        // The names of the printed sheets are compared by the changes of sheets.
        let filtered = |part: &str| -> Result<_, Box<dyn std::error::Error>> {
            let mut names = book_names(part)?.1;
            names.retain(|(name, ..)| name == "_xlnm._FilterDatabase");
            Ok(names)
        };
        assert_eq!(
            filtered(&parts["xl/workbook.xml"])?,
            filtered(&book)?,
            "{label}"
        );
    }
    Ok(())
}

/// The database ranges of the content of an ODS, without the way each file writes a quote and
/// without the type of the values, which the model does not infer.
fn database_ranges(content: &str) -> Option<String> {
    let rest = &content[content.find("<table:database-ranges")?..];
    let end = rest.find("</table:database-ranges>")?;
    Some(
        rest[..end]
            .replace("&apos;", "'")
            .replace(" table:data-type=\"number\"", ""),
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn changes_of_lines_leave_the_automatic_filter_of_ods_as_in_the_oracle() -> TestResult {
    let filter = "<autoFilter ref=\"B2:C4\"><filterColumn colId=\"1\"><filters><filter val=\"1\"/>\
                  </filters></filterColumn></autoFilter>";
    let content = |package: Vec<u8>| -> Result<String, Box<dyn std::error::Error>> {
        let mut content = String::new();
        zip::ZipArchive::new(Cursor::new(package))?
            .by_name("content.xml")?
            .read_to_string(&mut content)?;
        Ok(content)
    };
    let cases = filtered_line_changes()
        .into_iter()
        .map(|change| (filter, "one", change))
        .chain(
            filtered_line_changes()
                .into_iter()
                .map(|change| (several_conditions(), "several", change)),
        );
    for (filter, kind, (label, theirs, ours)) in cases {
        let label = format!("{kind}_{label}");
        let workbook = sheetrs_xlsx::read(Cursor::new(named_package("", true, filter)?))?;
        let mut bytes = Cursor::new(Vec::new());
        sheetrs_ods::write(&workbook, &mut bytes)?;
        let bytes = bytes.into_inner();
        let source = format!("{DIR}/frame_filtered_{label}_source.ods");
        std::fs::write(&source, &bytes)?;
        let saved = format!("{DIR}/frame_oracle_filtered_{label}.ods");
        oracle::run(&[Case {
            name: label.clone(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells: BTreeMap::new(),
            }],
            ops: vec![
                Op::Open {
                    path: source.clone(),
                    filter: None,
                },
                theirs,
                Op::SaveAs {
                    format: Format::Ods,
                    path: saved.clone(),
                    filter_options: None,
                },
            ],
            reads: vec![],
        }])?
        .into_observed()?;
        let mut workbook = sheetrs_ods::read(Cursor::new(bytes.clone()))?;
        execute(
            &mut workbook,
            &[ours],
            sheetrs_calc::Clock::Fixed(45_000.0),
            &Clipboard::new(),
        )?;
        let mut written = Cursor::new(Vec::new());
        sheetrs_ods::write(&workbook, &mut written)?;
        assert_eq!(
            database_ranges(&content(written.into_inner())?),
            database_ranges(&content(std::fs::read(saved)?)?),
            "{label}"
        );
    }
    Ok(())
}

/// The package of [`package`] with a table over `B2:E4` in its second sheet, filtered by
/// [`several_conditions`].
fn filtered_table_package() -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut cells = String::new();
    for (column, name) in ['B', 'C', 'D', 'E'].into_iter().zip(["a", "b", "c", "d"]) {
        write!(
            cells,
            "<c r=\"{column}2\" t=\"inlineStr\"><is><t>{name}</t></is></c>"
        )?;
    }
    let sheet = format!(
        "<worksheet xmlns=\"{MAIN}\" xmlns:r=\"{RELATIONSHIPS}\"><sheetData><row r=\"2\">{cells}</row>\
         </sheetData><tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts></worksheet>"
    );
    let mut parts = parts_with(sheet);
    for (name, text) in &mut parts {
        if *name == "[Content_Types].xml" {
            *text = text.replace(
                "</Types>",
                &format!(
                    "<Override PartName=\"/xl/tables/table1.xml\" \
                     ContentType=\"{TYPES}.table+xml\"/></Types>"
                ),
            );
        }
    }
    parts.push((
        "xl/worksheets/_rels/sheet2.xml.rels",
        format!(
            "<Relationships xmlns=\"{PACKAGE}\"><Relationship Id=\"rId1\" \
             Type=\"{RELATIONSHIPS}/table\" Target=\"../tables/table1.xml\"/></Relationships>"
        ),
    ));
    let filter = several_conditions();
    parts.push((
        "xl/tables/table1.xml",
        format!(
            "<table xmlns=\"{MAIN}\" id=\"1\" name=\"T\" displayName=\"T\" ref=\"B2:E4\">{filter}\
             <tableColumns count=\"4\"><tableColumn id=\"1\" name=\"a\"/><tableColumn id=\"2\" \
             name=\"b\"/><tableColumn id=\"3\" name=\"c\"/><tableColumn id=\"4\" name=\"d\"/>\
             </tableColumns></table>"
        ),
    ));
    zipped(&parts)
}

#[test]
fn a_filtered_column_without_a_condition_does_not_drop_those_that_follow_it() -> TestResult {
    let filter = "<autoFilter ref=\"B2:E4\"><filterColumn colId=\"0\"></filterColumn><filterColumn \
                  colId=\"2\"><filters><filter val=\"1\"/></filters></filterColumn></autoFilter>";
    let parts = parts_of(
        named_package("", true, filter)?,
        &[Operation::Delete {
            target: sheetrs_ops::ColumnsRef {
                sheet: "S3".to_owned(),
                first: 1,
                count: 1,
            }
            .into(),
        }],
    )?;
    assert_eq!(
        filter_element(&parts["xl/worksheets/sheet3.xml"]).as_deref(),
        Some(
            "<autoFilter ref=\"B2:D4\"><filterColumn colId=\"1\"><filters><filter val=\"1\"/>\
             </filters></filterColumn></autoFilter>"
        )
    );
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn deleted_columns_leave_the_filter_of_a_table_as_in_the_oracle() -> TestResult {
    let bytes = filtered_table_package()?;
    let source = format!("{DIR}/frame_filtered_table_source.xlsx");
    std::fs::write(&source, &bytes)?;
    for (first, columns) in [(1, "B:B"), (2, "C:C"), (3, "D:D"), (4, "E:E")] {
        let saved = format!("{DIR}/frame_oracle_filtered_table_{first}.xlsx");
        oracle::run(&[Case {
            name: columns.to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells: BTreeMap::new(),
            }],
            ops: vec![
                Op::Open {
                    path: source.clone(),
                    filter: None,
                },
                Op::DeleteColumns {
                    sheet: "S2".to_owned(),
                    columns: columns.to_owned(),
                },
                Op::SaveAs {
                    format: Format::Xlsx,
                    path: saved.clone(),
                    filter_options: None,
                },
            ],
            reads: vec![],
        }])?
        .into_observed()?;
        let mut theirs = String::new();
        zip::ZipArchive::new(Cursor::new(std::fs::read(saved)?))?
            .by_name("xl/tables/table1.xml")?
            .read_to_string(&mut theirs)?;
        let parts = parts_of(
            bytes.clone(),
            &[Operation::Delete {
                target: sheetrs_ops::ColumnsRef {
                    sheet: "S2".to_owned(),
                    first,
                    count: 1,
                }
                .into(),
            }],
        )?;
        let ours = parts
            .iter()
            .find(|(name, _)| name.starts_with("xl/tables/"))
            .and_then(|(_, part)| filter_element(part));
        assert_eq!(ours, filter_element(&theirs), "{columns}");
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_sheet_added_leaves_the_titles_as_in_the_oracle() -> TestResult {
    let mut parts = parts_with(format!(
        "<worksheet xmlns=\"{MAIN}\"><sheetData/></worksheet>"
    ));
    for (name, text) in &mut parts {
        if *name == "[Content_Types].xml" {
            *text = text.replace(
                "</Types>",
                "<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.\
                 openxmlformats-officedocument.extended-properties+xml\"/></Types>",
            );
        }
        if *name == "_rels/.rels" {
            *text = text.replace(
                "</Relationships>",
                &format!(
                    "<Relationship Id=\"rId2\" Type=\"{RELATIONSHIPS}/extended-properties\" \
                     Target=\"docProps/app.xml\"/></Relationships>"
                ),
            );
        }
    }
    parts.push((
        "docProps/app.xml",
        "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" \
         xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><Template>T\
         </Template><HeadingPairs><vt:vector size=\"2\" baseType=\"variant\"><vt:variant><vt:lpstr>\
         Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>2</vt:i4></vt:variant></vt:vector>\
         </HeadingPairs><TitlesOfParts><vt:vector size=\"2\" baseType=\"lpstr\"><vt:lpstr>S1</vt:lpstr>\
         <vt:lpstr>S2</vt:lpstr></vt:vector></TitlesOfParts></Properties>"
            .to_owned(),
    ));
    let bytes = zipped(&parts)?;
    let source = format!("{DIR}/frame_titles_source.xlsx");
    std::fs::write(&source, &bytes)?;
    let saved = format!("{DIR}/frame_oracle_titles.xlsx");
    oracle::run(&[Case {
        name: "titles".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: vec![
            Op::Open {
                path: source,
                filter: None,
            },
            Op::AddSheet {
                name: "N".to_owned(),
                position: 0,
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: saved.clone(),
                filter_options: None,
            },
        ],
        reads: vec![],
    }])?
    .into_observed()?;
    let mut archive = zip::ZipArchive::new(Cursor::new(std::fs::read(saved)?))?;
    let mut read = |name: &str| -> Result<String, Box<dyn std::error::Error>> {
        let mut text = String::new();
        archive.by_name(name)?.read_to_string(&mut text)?;
        Ok(text)
    };
    let written = parts_of(
        bytes,
        &[Operation::AddSheet {
            name: "N".to_owned(),
            position: 0,
        }],
    )?;
    let listed = |properties: &str| {
        ["<HeadingPairs", "<TitlesOfParts"].map(|element| properties.contains(element))
    };
    assert_eq!(
        listed(&written["docProps/app.xml"]),
        listed(&read("docProps/app.xml")?)
    );
    Ok(())
}
