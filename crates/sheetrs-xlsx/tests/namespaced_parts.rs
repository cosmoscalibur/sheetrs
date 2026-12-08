//! Parts of the package whose elements have a prefix, are in another namespace or have no sheet,
//! read as the oracle reads them, and written back.

use std::error::Error as StdError;
use std::fmt::Write as _;
use std::fs::File;
use std::io::{Cursor, Write as _};

use sheetrs_core::{CellPos, Value};
use sheetrs_testkit::case::{Case as OracleCase, CellValue, Op, Read, SheetSpec};
use sheetrs_testkit::compare::Leniency;
use sheetrs_testkit::crafted::{self, Package};
use sheetrs_testkit::oracle;
use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

const M: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn package(parts: &[(&str, String)]) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    for (name, content) in parts {
        writer.start_file(*name, options)?;
        writer.write_all(content.as_bytes())?;
    }
    Ok(writer.finish()?)
}

fn rels_xml(relationships: &str) -> String {
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>"#
    )
}

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

struct Case {
    name: &'static str,
    workbook: String,
    sheet: String,
    sst: Option<String>,
    /// The sheet that the oracle has first.
    first_sheet: &'static str,
    /// The part of the relationships of the workbook, when it is not the usual one.
    relationships: Option<String>,
    /// More parts of the package.
    extra: Vec<(&'static str, String)>,
}

fn plain_workbook() -> String {
    format!(
        r#"<workbook xmlns="{M}" xmlns:r="{R}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheets></workbook>"#
    )
}

fn plain_sheet() -> String {
    format!(
        r#"<worksheet xmlns="{M}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1"><v>7</v></c></row></sheetData></worksheet>"#
    )
}

fn plain_strings() -> String {
    format!(r#"<sst xmlns="{M}"><si><t>one</t></si><si><t>two</t></si></sst>"#)
}

fn cases_prefixed() -> Vec<Case> {
    vec![
        case(
            "workbook_prefixed",
            format!(
                r#"<x:workbook xmlns:x="{M}" xmlns:r="{R}"><x:sheets><x:sheet name="S1" sheetId="1" r:id="rId1"/><x:sheet name="S2" sheetId="2" r:id="rId2"/></x:sheets><x:definedNames><x:definedName name="N">S1!$A$1</x:definedName></x:definedNames></x:workbook>"#
            ),
            plain_sheet(),
            Some(plain_strings()),
            "S1",
        ),
        case(
            "strings_prefixed_with_runs",
            plain_workbook(),
            plain_sheet(),
            Some(format!(
                r#"<x:sst xmlns:x="{M}"><x:si><x:t>one</x:t></x:si><x:si><x:r><x:t>t</x:t></x:r><x:r><x:t>wo</x:t></x:r></x:si></x:sst>"#
            )),
            "S1",
        ),
        case(
            "worksheet_prefixed_with_tail",
            plain_workbook(),
            format!(
                r#"<x:worksheet xmlns:x="{M}"><x:cols><x:col min="1" max="1" width="20" customWidth="1"/></x:cols><x:sheetData><x:row r="1" ht="30" customHeight="1"><x:c r="A1" t="s"><x:v>0</x:v></x:c><x:c r="B1" t="s"><x:v>1</x:v></x:c><x:c r="C1"><x:f>3+4</x:f><x:v>7</x:v></x:c></x:row></x:sheetData><x:dataValidations count="1"><x:dataValidation type="whole" sqref="C1"><x:formula1>1</x:formula1></x:dataValidation></x:dataValidations></x:worksheet>"#
            ),
            Some(plain_strings()),
            "S1",
        ),
        case(
            "foreign_sheet_entry",
            format!(
                r#"<workbook xmlns="{M}" xmlns:r="{R}" xmlns:y="urn:y"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/><y:sheet name="Y" sheetId="9" r:id="rId2"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheets></workbook>"#
            ),
            plain_sheet(),
            Some(plain_strings()),
            "S1",
        ),
    ]
}

fn cases_foreign() -> Vec<Case> {
    vec![
        case(
            "foreign_strings",
            plain_workbook(),
            plain_sheet(),
            Some(format!(
                r#"<sst xmlns="{M}" xmlns:y="urn:y"><y:si><y:t>zzz</y:t></y:si><si><y:t>bad</y:t><t>one</t></si><si><t>two</t></si></sst>"#
            )),
            "S1",
        ),
        case(
            "workbook_root_in_another_namespace",
            format!(
                r#"<workbook xmlns="urn:other" xmlns:r="{R}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
            plain_sheet(),
            Some(plain_strings()),
            "Sheet1",
        ),
        case(
            "workbook_default_foreign_prefixed_main",
            format!(
                r#"<x:workbook xmlns:x="{M}" xmlns="urn:other" xmlns:r="{R}"><x:sheets><sheet name="Z" sheetId="1" r:id="rId1"/><x:sheet name="S1" sheetId="1" r:id="rId1"/></x:sheets></x:workbook>"#
            ),
            plain_sheet(),
            Some(plain_strings()),
            "S1",
        ),
        case(
            "prefix_declared_below_the_root",
            format!(
                r#"<workbook xmlns="{M}" xmlns:r="{R}"><x:sheets xmlns:x="{M}"><x:sheet name="S1" sheetId="1" r:id="rId1"/><x:sheet name="S2" sheetId="2" r:id="rId2"/></x:sheets></workbook>"#
            ),
            format!(
                r#"<worksheet xmlns="{M}"><x:sheetData xmlns:x="{M}"><x:row r="1"><x:c r="A1"><x:v>5</x:v></x:c><c xmlns="urn:other" r="B1"><v>9</v></c></x:row></x:sheetData></worksheet>"#
            ),
            Some(plain_strings()),
            "S1",
        ),
    ]
}

fn cases_malformed() -> Vec<Case> {
    vec![
        case(
            "strings_repeated_attribute",
            plain_workbook(),
            plain_sheet(),
            Some(format!(
                r#"<sst xmlns="{M}"><si a="1" a="2"><t>one</t></si><si><t>two</t></si></sst>"#
            )),
            "S1",
        ),
        case(
            "strings_end_tag_closes_other",
            plain_workbook(),
            plain_sheet(),
            Some(format!(
                r#"<sst xmlns="{M}"><si><t>one</si><si><t>two</t></si></sst>"#
            )),
            "S1",
        ),
        case(
            "strings_root_closed_by_other",
            plain_workbook(),
            plain_sheet(),
            Some(format!(
                r#"<sst xmlns="{M}"><si><t>one</t></si><si><t>two</t></si></x>"#
            )),
            "S1",
        ),
        case(
            "workbook_without_sheets",
            format!(r#"<workbook xmlns="{M}" xmlns:r="{R}"><sheets/></workbook>"#),
            plain_sheet(),
            Some(plain_strings()),
            "Sheet1",
        ),
    ]
}

fn cases() -> Vec<Case> {
    let mut all = cases_prefixed();
    all.extend(cases_foreign());
    all.extend(cases_malformed());
    all
}

fn case(
    name: &'static str,
    workbook: String,
    sheet: String,
    sst: Option<String>,
    first_sheet: &'static str,
) -> Case {
    Case {
        name,
        workbook,
        sheet,
        sst,
        first_sheet,
        relationships: None,
        extra: Vec::new(),
    }
}

/// A case whose shared strings part has `text` inside `sst`.
fn sst(name: &'static str, text: &str) -> Case {
    case(
        name,
        plain_workbook(),
        plain_sheet(),
        Some(format!(r#"<sst xmlns="{M}">{text}</sst>"#)),
        "S1",
    )
}

/// A case with the part of the relationships `relationships`, the usual strings and a second
/// strings part, read through the sheet `sheet`.
fn rels(name: &'static str, relationships: String, sheet: &'static str) -> Case {
    Case {
        relationships: Some(relationships),
        extra: vec![other_strings()],
        ..case(
            name,
            plain_workbook(),
            plain_sheet(),
            Some(plain_strings()),
            sheet,
        )
    }
}

/// The relationships of the strings that the cases use.
struct StringsRelationships {
    kind: String,
    first: String,
    second: String,
    later: String,
}

impl StringsRelationships {
    fn new() -> Self {
        let kind = format!("{R}/sharedStrings");
        Self {
            first: strings_relationship("rId3", &kind, "sharedStrings.xml"),
            second: strings_relationship("rId4", &kind, "sharedStrings2.xml"),
            later: strings_relationship("rId9", &kind, "sharedStrings.xml"),
            kind,
        }
    }
}

const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

/// A part of the relationships of the workbook with the two sheets and `more`.
fn relationships_with(more: &str) -> String {
    format!(
        r#"<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rId1" Type="{R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{R}/worksheet" Target="worksheets/sheet2.xml"/>{more}</Relationships>"#
    )
}

fn strings_relationship(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{kind}" Target="{target}"/>"#)
}

fn other_strings() -> (&'static str, String) {
    (
        "xl/sharedStrings2.xml",
        format!(r#"<sst xmlns="{M}"><si><t>uno</t></si><si><t>dos</t></si></sst>"#),
    )
}

/// The cases of the shared strings and of the relationships that are not well formed or point
/// at what is not there.
fn strings_cases() -> Vec<Case> {
    vec![
        sst(
            "strings_cut_short",
            "<si><t>one</t></si><si><t>two</t></si><si><t>th",
        ),
        sst(
            "strings_undefined_entity",
            "<si><t>one</t></si><si><t>a&foo;b</t></si>",
        ),
        sst(
            "strings_control_reference",
            "<si><t>one</t></si><si><t>a&#1;b</t></si>",
        ),
        sst(
            "strings_control_character",
            "<si><t>one</t></si><si><t>a\u{1}b</t></si>",
        ),
        sst(
            "strings_repeated_attribute_second",
            r#"<si><t>one</t></si><si a="1" a="2"><t>two</t></si>"#,
        ),
        sst(
            "strings_end_tag_second",
            "<si><t>one</t></si><si><t>two</si>",
        ),
    ]
}

fn strings_relationship_cases() -> Vec<Case> {
    let ids = StringsRelationships::new();
    vec![
        sst(
            "strings_end_tag_in_text",
            "<si><t>one</t></si><si><t>two</x></t></si>",
        ),
        sst(
            "strings_repeated_attribute_in_text",
            r#"<si><t a="1" a="2">one</t></si><si><t>two</t></si>"#,
        ),
        sst(
            "strings_unfinished_tag_after",
            "<si><t>one</t></si><si><t>two</t></si><extLst a=\"1\"",
        ),
        rels(
            "strings_by_the_smallest_id",
            relationships_with(&format!("{}{}", ids.first, ids.second)),
            "S1",
        ),
        rels(
            "strings_by_the_smallest_id_reversed",
            relationships_with(&format!("{}{}", ids.second, ids.first)),
            "S1",
        ),
        rels(
            "strings_by_id_not_by_place",
            relationships_with(&format!("{}{}", ids.later, ids.second)),
            "S1",
        ),
    ]
}

fn relationship_cases() -> Vec<Case> {
    let ids = StringsRelationships::new();
    vec![
        rels(
            "strings_type_in_capitals",
            relationships_with(&strings_relationship(
                "rId3",
                &format!("{R}/SharedStrings"),
                "sharedStrings.xml",
            )),
            "S1",
        ),
        rels(
            "strings_strict_type",
            relationships_with(&strings_relationship(
                "rId3",
                "http://purl.oclc.org/ooxml/officeDocument/relationships/sharedStrings",
                "sharedStrings.xml",
            )),
            "S1",
        ),
        rels(
            "strings_other_type",
            relationships_with(&strings_relationship(
                "rId3",
                &format!("{R}/styles"),
                "sharedStrings.xml",
            )),
            "S1",
        ),
        rels(
            "strings_absolute_target",
            relationships_with(&strings_relationship(
                "rId3",
                &ids.kind,
                "/xl/sharedStrings2.xml",
            )),
            "S1",
        ),
        rels(
            "strings_external_target",
            relationships_with(&format!(
                r#"<Relationship Id="rId3" Type="{}" Target="sharedStrings2.xml" TargetMode="External"/>"#,
                ids.kind
            )),
            "S1",
        ),
        rels(
            "strings_target_missing",
            relationships_with(&strings_relationship(
                "rId3",
                &ids.kind,
                "sharedStrings9.xml",
            )),
            "S1",
        ),
    ]
}

fn relationship_error_cases() -> Vec<Case> {
    let ids = StringsRelationships::new();
    vec![
        rels(
            "sheet_target_missing",
            format!(
                r#"<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rId1" Type="{R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{R}/worksheet" Target="worksheets/sheet9.xml"/>{}</Relationships>"#,
                ids.first
            ),
            "S2",
        ),
        rels(
            "relationships_cut_in_a_tag",
            format!(
                r#"<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rId1" Type="{R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{R}/worksheet" Targ"#
            ),
            "S1",
        ),
        rels(
            "relationships_repeated_attribute_first",
            format!(
                r#"<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rId1" Id="x" Type="{R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{R}/worksheet" Target="worksheets/sheet2.xml"/>{}</Relationships>"#,
                ids.first
            ),
            "S1",
        ),
        rels(
            "relationships_repeated_attribute_last",
            relationships_with(&format!(
                r#"{first}<Relationship Id="rId9" Id="rId8" Type="x" Target="a"/>"#,
                first = ids.first
            )),
            "S1",
        ),
        rels(
            "relationship_without_target_first",
            format!(
                r#"<Relationships xmlns="{RELATIONSHIPS}"><Relationship Id="rId8" Type="x"/><Relationship Id="rId1" Type="{R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{R}/worksheet" Target="worksheets/sheet2.xml"/>{}</Relationships>"#,
                ids.first
            ),
            "S1",
        ),
        rels(
            "relationship_without_id_first",
            format!(
                r#"<Relationships xmlns="{RELATIONSHIPS}"><Relationship Type="x" Target="y"/><Relationship Id="rId1" Type="{R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{R}/worksheet" Target="worksheets/sheet2.xml"/>{}</Relationships>"#,
                ids.first
            ),
            "S1",
        ),
    ]
}

fn part_cases() -> Vec<Case> {
    let mut all = strings_cases();
    all.extend(strings_relationship_cases());
    all.extend(relationship_cases());
    all.extend(relationship_error_cases());
    all
}

fn bytes_of(case: &Case) -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut relationships = format!(
        r#"<Relationship Id="rId1" Type="{R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{R}/worksheet" Target="worksheets/sheet2.xml"/>"#
    );
    let mut types = String::from(
        r#"<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
    );
    let second = format!(
        r#"<worksheet xmlns="{M}"><sheetData><row r="1"><c r="A1"><v>2</v></c></row></sheetData></worksheet>"#
    );
    if let Some(own) = &case.relationships {
        relationships.clone_from(own);
    }
    let mut parts = vec![
        ("xl/workbook.xml", case.workbook.clone()),
        ("xl/worksheets/sheet1.xml", case.sheet.clone()),
        ("xl/worksheets/sheet2.xml", second),
    ];
    parts.extend(case.extra.iter().cloned());
    if let Some(strings) = &case.sst {
        if case.relationships.is_none() {
            let _ = write!(
                relationships,
                r#"<Relationship Id="rId3" Type="{R}/sharedStrings" Target="sharedStrings.xml"/>"#
            );
        }
        types.push_str(
            r#"<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>"#,
        );
        parts.push(("xl/sharedStrings.xml", strings.clone()));
    }
    let relationships = if case.relationships.is_some() {
        relationships
    } else {
        rels_xml(&relationships)
    };
    parts.push(("xl/_rels/workbook.xml.rels", relationships));
    parts.push((
        "[Content_Types].xml",
        format!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{types}</Types>"#
        ),
    ));
    parts.push((
        "_rels/.rels",
        rels_xml(&format!(
            r#"<Relationship Id="rId1" Type="{R}/officeDocument" Target="xl/workbook.xml"/>"#
        )),
    ));
    Ok(package(&parts)?.into_inner())
}

fn strict(_: &sheetrs_testkit::case::CellValue, _: Option<&sheetrs_core::Cell>) -> Leniency {
    Leniency::Values
}

fn package_of(case: &Case, bytes: Vec<u8>) -> Package {
    Package {
        name: case.name.to_owned(),
        bytes,
        sheet: case.first_sheet.to_owned(),
        range: "A1:C1".to_owned(),
    }
}

const OBSERVATIONS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/namespaced_parts_observations.tsv"
);

/// The cell as a line of the observations holds it: `n:` and the number, `s:` and the text, or
/// nothing for an empty cell.
fn observed_text(cell: &CellValue) -> String {
    match cell {
        CellValue::Number { v, .. } => format!("n:{v}"),
        CellValue::NonFinite { v, .. } => format!("n:{v}"),
        CellValue::String { v, .. } => format!("s:{v}"),
        CellValue::Error { text, .. } => format!("e:{text}"),
        CellValue::Empty => String::new(),
    }
}

/// What the oracle read in `A1:C1` of the sheet it has first, in each package: a line per case,
/// its name and the three cells, separated by tabs.
fn observed_by_the_oracle() -> Result<String, Box<dyn StdError>> {
    let all: Vec<Case> = cases().into_iter().chain(part_cases()).collect();
    let mut cases = Vec::new();
    for (index, case) in all.iter().enumerate() {
        let path = format!("{DIR}/ns_observed_{index}.xlsx");
        std::fs::write(&path, bytes_of(case)?)?;
        cases.push(OracleCase {
            name: case.name.to_owned(),
            sheets: vec![SheetSpec {
                name: "Dummy".to_owned(),
                cells: std::collections::BTreeMap::new(),
            }],
            ops: vec![Op::Open { path, filter: None }],
            reads: vec![Read {
                sheet: case.first_sheet.to_owned(),
                range: "A1:C1".to_owned(),
            }],
        });
    }
    let mut text = String::new();
    for observed in oracle::run(&cases)?.into_observed()? {
        let cells: Vec<String> = observed.reads[0].cells[0]
            .iter()
            .map(observed_text)
            .collect();
        writeln!(text, "{}\t{}", observed.name, cells.join("\t"))?;
    }
    Ok(text)
}

/// The observations in the data of the oracle are what the oracle reads now. They are written
/// again, instead of compared, when `SHEETRS_BLESS` is set.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn namespaced_parts_data_is_what_the_oracle_reads() -> Result<(), Box<dyn StdError>> {
    let now = observed_by_the_oracle()?;
    if std::env::var_os("SHEETRS_BLESS").is_some() {
        std::fs::write(OBSERVATIONS, &now)?;
    }
    assert_eq!(std::fs::read_to_string(OBSERVATIONS)?, now);
    Ok(())
}

/// Each package has the sheet that the oracle has first (`Case::first_sheet`, taken from it),
/// whatever the prefix or namespace of the elements of the parts, with the cells that the oracle
/// read in `A1:C1`, and a package whose workbook names no sheet has the one the office adds.
#[test]
fn the_sheet_of_the_oracle_is_read() -> Result<(), Box<dyn StdError>> {
    let observations = std::fs::read_to_string(OBSERVATIONS)?;
    let mut checked = 0;
    for case in cases().into_iter().chain(part_cases()) {
        let workbook = sheetrs_xlsx::read(Cursor::new(bytes_of(&case)?))
            .map_err(|error| format!("{}: {error}", case.name))?;
        let sheet = workbook
            .sheet(case.first_sheet)
            .ok_or_else(|| format!("{}: no sheet {}", case.name, case.first_sheet))?;
        let found: Vec<String> = (0..3)
            .map(|col| {
                match sheet
                    .get(CellPos { row: 0, col })
                    .map(|view| view.to_cell().value)
                {
                    Some(Value::Number(number)) => format!("n:{number}"),
                    Some(Value::Text(text)) => format!("s:{text}"),
                    _ => String::new(),
                }
            })
            .collect();
        let line = observations
            .lines()
            .find(|line| line.split('\t').next() == Some(case.name))
            .ok_or_else(|| format!("{}: not observed", case.name))?;
        let observed: Vec<&str> = line.split('\t').skip(1).collect();
        assert_eq!(found, observed, "{}", case.name);
        checked += 1;
    }
    assert!(checked >= 35, "{checked} packages");
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn parts_read_as_the_oracle() -> Result<(), Box<dyn StdError>> {
    for case in cases().into_iter().chain(part_cases()) {
        crafted::assert_reads_as_the_oracle(
            DIR,
            &format!("ns_{}", case.name),
            "xlsx",
            None,
            &[package_of(&case, bytes_of(&case)?)],
            |path| Ok(sheetrs_xlsx::read(File::open(path)?)?),
            strict,
        )?;
    }
    Ok(())
}

/// What the reader makes of the package is written, and the oracle reads the written package as
/// it reads the one that was given.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn written_parts_read_as_the_source() -> Result<(), Box<dyn StdError>> {
    for case in cases().into_iter().chain(part_cases()) {
        let source = bytes_of(&case)?;
        let workbook = sheetrs_xlsx::read(Cursor::new(source.clone()))?;
        assert_eq!(workbook.uncarried(), None, "{}", case.name);
        let mut written = Cursor::new(Vec::new());
        sheetrs_xlsx::write(&workbook, &mut written)?;
        // The oracle reads the written package; the reader gives the source's cells and sheets.
        crafted::assert_reads_as_the_oracle(
            DIR,
            &format!("ns_written_{}", case.name),
            "xlsx",
            None,
            &[package_of(&case, written.into_inner())],
            |_| Ok(sheetrs_xlsx::read(Cursor::new(source.clone()))?),
            strict,
        )?;
    }
    Ok(())
}

/// A workbook part that is not well formed is not loaded by the oracle, and the reader fails too.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn malformed_workbook_parts_do_not_load() -> Result<(), Box<dyn StdError>> {
    let broken = [
        r#"<sheet name="S&#1;1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        r#"<sheet name="S&#11;1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        r#"<sheet name="S1" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="N&#1;x">S1!$A$1</definedName></definedNames></workbook>"#,
        r#"<sheet name="S1" sheetId="1" r:id="rId1"/></sheets><workbookPr a="1" a="2"/></workbook>"#,
        r#"<sheet name="S1" sheetId="1" r:id="rId1"/></sheets><calcPr></x></workbook>"#,
        r#"<sheet name="S1" sheetId="1" r:id="rId1"/></sheets><calcPr a="1"</workbook>"#,
        r#"<sheet name="S1" name="X" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheets></workbook>"#,
        r#"<sheet name="S1" sheetId="1" r:id="rId1" r:id="rId2"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheets></workbook>"#,
        r#"<sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheet></workbook>"#,
        r#"<sheet name="S1" sheetId="1" r:id="rId1"></x><sheet name="S2" sheetId="2" r:id="rId2"/></sheets></workbook>"#,
    ];
    for (index, tail) in broken.iter().enumerate() {
        let workbook = format!(r#"<workbook xmlns="{M}" xmlns:r="{R}"><sheets>{tail}"#);
        let case = Case {
            name: "broken",
            workbook,
            sheet: plain_sheet(),
            sst: Some(plain_strings()),
            first_sheet: "S1",
            relationships: None,
            extra: Vec::new(),
        };
        let bytes = bytes_of(&case)?;
        assert!(
            sheetrs_xlsx::read(Cursor::new(bytes.clone())).is_err(),
            "{index}: the reader loads it"
        );
        let path = format!("{DIR}/ns_broken_{index}.xlsx");
        std::fs::write(&path, &bytes)?;
        let output = std::process::Command::new("python3")
            .arg(concat!(
                env!("CARGO_MANIFEST_DIR"),
                "/../sheetrs-testkit/oracle/dump_validations.py"
            ))
            .arg(&path)
            .arg(format!("{path}.tsv"))
            .output()?;
        // The script stops where the oracle gives no document.
        assert!(
            !output.status.success()
                && String::from_utf8_lossy(&output.stderr).contains("'NoneType'"),
            "{index}: the oracle loads it: {}",
            String::from_utf8_lossy(&output.stderr)
        );
    }
    Ok(())
}
