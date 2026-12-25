//! The data that the linter reads from an XLSX: the calculation mode, the update of links, the
//! creation date and size of the file, the protection of sheets and cells, the merged areas, the
//! conditional formats and the used area, as the oracle loads them.

use std::error::Error as StdError;
use std::io::Cursor;
use std::path::PathBuf;

use sheetrs_core::{
    CalculationMode, CellPos, CellProtection, ConditionOperator, ConditionalEntry, LinkUpdate,
    Workbook,
};

mod common;
use common::{MAIN_NS, REL_NS, package, single_sheet_package_with, workbook_xml, worksheet_xml};

const WORK: &str = env!("CARGO_TARGET_TMPDIR");

/// What a case puts in the parts of its package.
#[derive(Default, Clone, Copy)]
struct Case {
    /// The `calcPr` of the workbook part.
    calc: &'static str,
    /// The `workbookPr` of the workbook part.
    properties: &'static str,
    /// The content of the core properties, when the package has them.
    core: Option<&'static str>,
    /// What the worksheet has before its `sheetData`.
    head: &'static str,
    /// What the worksheet has after its `sheetData`.
    tail: &'static str,
    /// The rows of the worksheet, or the default rows when empty.
    rows: &'static str,
    /// The content of the styles part, [`STYLES`] when empty.
    styles: &'static str,
}

/// Five styles besides the default: unlocked with the formula hidden, unlocked, the formula hidden,
/// unlocked with `applyProtection` off, and one without protection whose cell style has some.
const STYLES: &str = r#"<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0"><protection locked="0" hidden="1"/></xf></cellStyleXfs><cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0" hidden="1"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><protection locked="0"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><protection hidden="true"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="0"><protection locked="0"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="1"/></cellXfs>"#;

const ROWS: &str = r#"<row r="1"><c r="A1"><v>5</v></c><c r="B1" s="1"><f>A1*2</f><v>10</v></c><c r="C1" s="4"><v>1</v></c><c r="D1" s="5"><v>1</v></c></row><row r="2"><c r="A2" s="2"><v>3</v></c><c r="B2" s="3"><v>4</v></c></row>"#;

const MERGES: &str = r#"<mergeCells count="3"><mergeCell ref="C3:D4"/><mergeCell ref="F2:F6"/><mergeCell ref="H8"/></mergeCells>"#;

const OVERLAPPING_MERGES: &str = r#"<mergeCells count="4"><mergeCell ref="A1:B2"/><mergeCell ref="B2:C3"/><mergeCell ref="E1:E1"/><mergeCell ref="bad"/></mergeCells>"#;

/// Conditional formats of every kind that XLSX has, two over the same areas, one without areas,
/// one without rules and rules that the office does not load.
const FORMATS: &str = concat!(
    r#"<conditionalFormatting sqref="A1:A5 C1"><cfRule type="cellIs" dxfId="0" priority="1" operator="between"><formula>1</formula><formula>10</formula></cfRule><cfRule type="expression" dxfId="0" priority="2"><formula>ISERROR(A1)</formula></cfRule></conditionalFormatting>"#,
    r#"<conditionalFormatting sqref="A1:A5 C1"><cfRule type="cellIs" dxfId="0" priority="3" operator="equal"><formula>#DIV/0!</formula></cfRule></conditionalFormatting>"#,
    r#"<conditionalFormatting sqref="B1:B9"><cfRule type="colorScale" priority="4"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>"#,
    r#"<conditionalFormatting sqref="D1:D9"><cfRule type="dataBar" priority="5"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>"#,
    r#"<conditionalFormatting sqref="E1:E9"><cfRule type="iconSet" priority="6"><iconSet><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>"#,
    r#"<conditionalFormatting sqref="F1:F9"><cfRule type="top10" dxfId="0" priority="7" rank="3"/><cfRule type="top10" dxfId="0" priority="8" rank="10" percent="1" bottom="1"/><cfRule type="duplicateValues" dxfId="0" priority="9"/><cfRule type="uniqueValues" dxfId="0" priority="10"/></conditionalFormatting>"#,
    r#"<conditionalFormatting sqref="G1:G9"><cfRule type="containsText" dxfId="0" priority="11" operator="containsText" text="ab"><formula>NOT(ISERROR(SEARCH("ab",G1)))</formula></cfRule><cfRule type="notContainsText" dxfId="0" priority="12" operator="notContains" text="ab"><formula>ISERROR(SEARCH("ab",G1))</formula></cfRule><cfRule type="beginsWith" dxfId="0" priority="13" operator="beginsWith" text="x"><formula>LEFT(G1,1)="x"</formula></cfRule><cfRule type="endsWith" dxfId="0" priority="14" operator="endsWith" text="x"><formula>RIGHT(G1,1)="x"</formula></cfRule></conditionalFormatting>"#,
    r#"<conditionalFormatting sqref="H1:H9"><cfRule type="containsErrors" dxfId="0" priority="15"><formula>ISERROR(H1)</formula></cfRule><cfRule type="notContainsErrors" dxfId="0" priority="16"><formula>NOT(ISERROR(H1))</formula></cfRule><cfRule type="containsBlanks" dxfId="0" priority="17"><formula>LEN(TRIM(H1))=0</formula></cfRule><cfRule type="timePeriod" dxfId="0" priority="18" timePeriod="yesterday"><formula>FLOOR(H1,1)=TODAY()-1</formula></cfRule><cfRule type="aboveAverage" dxfId="0" priority="19"/><cfRule type="aboveAverage" dxfId="0" priority="20" aboveAverage="0"/></conditionalFormatting>"#,
    r#"<conditionalFormatting sqref="I1"><cfRule type="cellIs" dxfId="0" priority="21" operator="notBetween"><formula>1</formula><formula>2</formula></cfRule><cfRule type="cellIs" dxfId="0" priority="22" operator="lessThan"><formula>1</formula></cfRule><cfRule type="cellIs" dxfId="0" priority="23" operator="lessThanOrEqual"><formula>1</formula></cfRule><cfRule type="cellIs" dxfId="0" priority="24" operator="greaterThanOrEqual"><formula>1</formula></cfRule><cfRule type="cellIs" dxfId="0" priority="25" operator="notEqual"><formula>"a"</formula></cfRule><cfRule type="cellIs" dxfId="0" priority="26" operator="greaterThan"><formula>$A$1</formula></cfRule></conditionalFormatting>"#,
    r#"<conditionalFormatting sqref="J1"></conditionalFormatting><conditionalFormatting><cfRule type="expression" dxfId="0" priority="27"><formula>TRUE()</formula></cfRule></conditionalFormatting>"#,
    r#"<conditionalFormatting sqref="K1"><cfRule type="bogus" dxfId="0" priority="28"><formula>1</formula></cfRule><cfRule type="cellIs" dxfId="0" priority="29"><formula>1</formula></cfRule></conditionalFormatting>"#,
    r#"<conditionalFormatting sqref="L1:L9"><cfRule type="top10" dxfId="0" priority="30" rank="5" percent="1"/><cfRule type="top10" dxfId="0" priority="31" rank="2" bottom="1"/><cfRule type="aboveAverage" dxfId="0" priority="32" equalAverage="1"/><cfRule type="aboveAverage" dxfId="0" priority="33" aboveAverage="0" equalAverage="1"/></conditionalFormatting>"#,
);

/// The parts of a style `Normal` of its own: the format `0.00`, unlocked, red behind blue text. The
/// styles of the cells are one without protection nor colors of its own, one that names a font
/// without color, and one that names another color.
macro_rules! normal_styles {
    ($cell_style:literal) => {
        concat!(
            r#"<fonts count="3"><font><sz val="10"/><color rgb="FF0000FF"/><name val="Arial"/></font><font><sz val="10"/><name val="Arial"/></font><font><sz val="10"/><color rgb="FF00FF00"/><name val="Arial"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill></fills><borders count="1"><border/></borders>"#,
            r#"<cellStyleXfs count="1"><xf numFmtId="2" fontId="0" fillId="2" borderId="0" applyProtection="1"><protection locked="0"/></xf></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0"/></cellXfs>"#,
            $cell_style
        )
    };
}

/// The cases of the style of the cells without an `s`.
fn normal_cases() -> Vec<(String, Case)> {
    [
        (
            "normal",
            normal_styles!(
                r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>"#
            ),
        ),
        (
            "normal_named",
            normal_styles!(
                r#"<cellStyles count="1"><cellStyle name="Predeterminado" xfId="0" builtinId="0"/></cellStyles>"#
            ),
        ),
        (
            "normal_not_builtin",
            normal_styles!(
                r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0"/></cellStyles>"#
            ),
        ),
    ]
    .into_iter()
    .map(|(name, styles)| {
        let case = Case {
            styles,
            rows: r#"<row r="1"><c r="A1"><v>5</v></c><c r="B1" s="0"><v>5</v></c><c r="C1" s="1"><v>5</v></c><c r="D1" s="2"><v>5</v></c></row>"#,
            tail: r#"<sheetProtection sheet="1"/>"#,
            ..Case::default()
        };
        (name.to_owned(), case)
    })
    .collect()
}

/// The cases of the settings and the properties of the workbook.
fn workbook_cases() -> Vec<(String, Case)> {
    let mut cases = Vec::new();
    for mode in ["manual", "autoNoTable", "auto", "MANUAL", "bogus"] {
        cases.push((
            format!("calc_{mode}"),
            Case {
                calc: Box::leak(format!(r#"<calcPr calcMode="{mode}"/>"#).into_boxed_str()),
                ..Case::default()
            },
        ));
    }
    for links in ["never", "always", "userSet", "bogus"] {
        cases.push((
            format!("links_{links}"),
            Case {
                properties: Box::leak(
                    format!(r#"<workbookPr updateLinks="{links}"/>"#).into_boxed_str(),
                ),
                ..Case::default()
            },
        ));
    }
    for (index, created) in [
        "2019-03-04T05:06:07Z",
        "2019-03-04T05:06:07+02:00",
        "2019-03-04",
        "2019-03-04T05:06:07.123Z",
        "garbage",
    ]
    .into_iter()
    .enumerate()
    {
        cases.push((
            format!("created_{index}"),
            Case {
                core: Some(Box::leak(
                    format!(
                        r#"<dcterms:created xsi:type="dcterms:W3CDTF">{created}</dcterms:created>"#
                    )
                    .into_boxed_str(),
                )),
                ..Case::default()
            },
        ));
    }
    cases.push((
        "created_none".to_owned(),
        Case {
            core: Some(""),
            ..Case::default()
        },
    ));
    cases
}

/// The cases of the protection, the merged areas, the conditional formats and the used area of the sheet.
fn sheet_cases() -> Vec<(String, Case)> {
    let mut cases = Vec::new();
    for (index, protection) in [
        r#"<sheetProtection sheet="1"/>"#,
        r#"<sheetProtection sheet="0"/>"#,
        "<sheetProtection/>",
        r#"<sheetProtection sheet="true" objects="1"/>"#,
        r#"<sheetProtection password="CC1A" sheet="1"/>"#,
    ]
    .into_iter()
    .enumerate()
    {
        cases.push((
            format!("protect_{index}"),
            Case {
                tail: protection,
                ..Case::default()
            },
        ));
    }
    cases.push((
        "objects".to_owned(),
        Case {
            head: r#"<dimension ref="A1:Z99"/>"#,
            tail: Box::leak(
                format!(r#"<sheetProtection sheet="1"/>{MERGES}{FORMATS}"#).into_boxed_str(),
            ),
            ..Case::default()
        },
    ));
    cases.push((
        "overlap".to_owned(),
        Case {
            tail: OVERLAPPING_MERGES,
            ..Case::default()
        },
    ));
    cases.push((
        "used_styled".to_owned(),
        Case {
            rows: r#"<row r="1"><c r="A1"><v>5</v></c></row><row r="7"><c r="J7" s="2"/></row>"#,
            ..Case::default()
        },
    ));
    cases.push((
        "used_offset".to_owned(),
        Case {
            rows: r#"<row r="2"><c r="B2"><v>5</v></c></row><row r="7"><c r="J7" s="0"/></row>"#,
            ..Case::default()
        },
    ));
    cases
}

fn cases() -> Vec<(String, Case)> {
    let mut cases = workbook_cases();
    cases.extend(sheet_cases());
    cases.extend(normal_cases());
    cases
}

fn book(case: &Case) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let rows = if case.rows.is_empty() {
        ROWS
    } else {
        case.rows
    };
    let mut parts = vec![
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            common::rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>"#
            )),
        ),
        (
            "xl/workbook.xml",
            workbook_xml(r#"<sheet name="S1" sheetId="1" r:id="rId1"/>"#, case.properties)
                .replace("</workbook>", &format!("{}</workbook>", case.calc)),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            common::rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL_NS}/styles" Target="styles.xml"/>"#
            )),
        ),
        (
            "xl/worksheets/sheet1.xml",
            worksheet_xml(rows)
                .replace("<sheetData>", &format!("{}<sheetData>", case.head))
                .replace("</worksheet>", &format!("{}</worksheet>", case.tail)),
        ),
        (
            "xl/styles.xml",
            format!(
                r#"<styleSheet xmlns="{MAIN_NS}">{}</styleSheet>"#,
                if case.styles.is_empty() {
                    STYLES
                } else {
                    case.styles
                }
            ),
        ),
    ];
    if let Some(core) = case.core {
        parts.push((
            "docProps/core.xml",
            format!(
                r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">{core}</cp:coreProperties>"#
            ),
        ));
    }
    package(&parts)
}

fn read(name: &str) -> Result<Workbook, Box<dyn StdError>> {
    let (_, case) = cases()
        .into_iter()
        .find(|(found, _)| found == name)
        .ok_or("no such case")?;
    Ok(sheetrs_xlsx::read(book(&case)?)?)
}

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn lint_data_is_read_as_the_oracle_reads_it() -> Result<(), Box<dyn StdError>> {
    let directory = PathBuf::from(WORK).join("lint_data");
    std::fs::create_dir_all(&directory)?;
    let mut paths = Vec::new();
    let mut models = Vec::new();
    for (name, case) in cases() {
        let bytes = book(&case)?.into_inner();
        let path = directory.join(format!("{name}.xlsx"));
        std::fs::write(&path, &bytes)?;
        paths.push(path);
        let workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
        models.push((
            name,
            sheetrs_testkit::lint_data::lines(&workbook, str::to_owned),
        ));
    }
    let dumps = sheetrs_testkit::lint_data::dump(&paths)?;
    for ((name, model), oracle) in models.iter().zip(&dumps) {
        // The office reads no `updateLinks`: it updates as its settings say, whatever the file says.
        let calc = oracle.first().ok_or("an empty dump")?;
        assert!(calc.ends_with("\tlinks=3"), "{name}: {calc}");
        let without_links =
            |line: &String| line.split("\tlinks=").next().unwrap_or_default().to_owned();
        assert_eq!(without_links(&model[0]), without_links(calc), "{name}");
        assert_eq!(&model[1..], &oracle[1..], "{name}");
    }
    Ok(())
}

#[test]
fn a_cell_without_a_style_takes_the_built_in_style_normal() -> Result<(), Box<dyn StdError>> {
    for (name, format) in [
        ("normal", "0.00"),
        ("normal_named", "0.00"),
        ("normal_not_builtin", "General"),
    ] {
        let workbook = read(name)?;
        assert_eq!(workbook.number_format_of(0, at(0, 0)), format, "{name}");
        // The style 0, which a cell says with `s="0"`, stays `General`.
        assert_eq!(workbook.number_format_of(0, at(0, 1)), "General", "{name}");
    }
    Ok(())
}

#[test]
fn the_calculation_mode_is_read_from_calc_pr() -> Result<(), Box<dyn StdError>> {
    for (name, mode) in [
        ("calc_manual", CalculationMode::Manual),
        ("calc_MANUAL", CalculationMode::Manual),
        ("calc_bogus", CalculationMode::Manual),
        ("calc_auto", CalculationMode::Automatic),
        ("calc_autoNoTable", CalculationMode::AutomaticExceptTables),
        ("protect_0", CalculationMode::Automatic),
    ] {
        assert_eq!(read(name)?.settings().calculation, mode, "{name}");
    }
    Ok(())
}

#[test]
fn the_calculation_mode_is_written_back_to_the_package() -> Result<(), Box<dyn StdError>> {
    let mut workbook = read("calc_manual")?;
    let mut settings = workbook.settings().clone();
    settings.calculation = CalculationMode::AutomaticExceptTables;
    workbook.set_settings(settings);
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    written.set_position(0);
    let again = sheetrs_xlsx::read(written)?;
    assert_eq!(
        again.settings().calculation,
        CalculationMode::AutomaticExceptTables
    );
    Ok(())
}

/// A workbook without a package writes the mode in the `calcPr` it builds.
#[test]
fn the_calculation_mode_is_written_to_a_built_workbook() -> Result<(), Box<dyn StdError>> {
    let mut built = Workbook::new();
    built.sheet_builder("S1").finish();
    let mut settings = built.settings().clone();
    settings.calculation = CalculationMode::Manual;
    built.set_settings(settings);
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&built, &mut written)?;
    written.set_position(0);
    assert_eq!(
        sheetrs_xlsx::read(written)?.settings().calculation,
        CalculationMode::Manual
    );
    Ok(())
}

#[test]
fn the_update_of_links_is_read_as_the_file_says() -> Result<(), Box<dyn StdError>> {
    for (name, update) in [
        ("links_never", LinkUpdate::Never),
        ("links_always", LinkUpdate::Always),
        ("links_userSet", LinkUpdate::OnRequest),
        ("links_bogus", LinkUpdate::Global),
        ("calc_auto", LinkUpdate::Global),
    ] {
        assert_eq!(read(name)?.settings().link_update, update, "{name}");
    }
    Ok(())
}

#[test]
fn the_core_properties_are_those_the_relationship_of_the_package_names()
-> Result<(), Box<dyn StdError>> {
    let core = r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/"><dcterms:created>2019-03-04</dcterms:created></cp:coreProperties>"#;
    let office = format!(
        r#"<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="xl/workbook.xml"/>"#
    );
    let transitional =
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
    let strict = format!("{REL_NS}/metadata/core-properties");
    let of_type = |id: &str, kind: &str, target: &str| {
        format!(r#"<Relationship Id="{id}" Type="{kind}" Target="{target}"/>"#)
    };
    let named = |id: &str, target: &str| of_type(id, transitional, target);
    // As the office does: the one relationship of either type names the part wherever it is; with
    // none, two or a missing target there is no date.
    for (relationships, part, created) in [
        (named("rId2", "/meta/props.xml"), "meta/props.xml", true),
        (
            of_type("rId2", &strict, "meta/props.xml"),
            "meta/props.xml",
            true,
        ),
        (named("rId2", "meta/none.xml"), "docProps/core.xml", false),
        (String::new(), "docProps/core.xml", false),
        (
            named("rId2", "docProps/core.xml") + &named("rId3", "docProps/core.xml"),
            "docProps/core.xml",
            false,
        ),
    ] {
        let book = package(&[
            (
                "_rels/.rels",
                common::rels_xml(&format!("{office}{relationships}")),
            ),
            (
                "xl/workbook.xml",
                workbook_xml(r#"<sheet name="S1" sheetId="1" r:id="rId1"/>"#, ""),
            ),
            (
                "xl/_rels/workbook.xml.rels",
                common::rels_xml(&format!(
                    r#"<Relationship Id="rId1" Type="{REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>"#
                )),
            ),
            ("xl/worksheets/sheet1.xml", worksheet_xml("")),
            (part, core.to_owned()),
        ])?;
        let found = sheetrs_xlsx::read(book)?.file_properties().created;
        assert_eq!(found.is_some(), created, "{relationships}");
    }
    Ok(())
}

#[test]
fn the_creation_date_is_read_in_utc() -> Result<(), Box<dyn StdError>> {
    // 2019-03-04 is the serial 43 528.
    let at_time = |hours: f64, minutes: f64, seconds: f64| {
        43_528.0 + hours / 24.0 + minutes / 1440.0 + seconds / 86_400.0
    };
    for (name, created) in [
        ("created_0", Some(at_time(5.0, 6.0, 7.0))),
        ("created_1", Some(at_time(3.0, 6.0, 7.0))),
        ("created_2", Some(43_528.0)),
        ("created_3", Some(at_time(5.0, 6.0, 7.0))),
        ("created_4", None),
        ("created_none", None),
        ("calc_auto", None),
    ] {
        let found = read(name)?.file_properties().created;
        match (found, created) {
            (Some(found), Some(created)) => {
                assert!((found - created).abs() < 1e-9, "{name}: {found} {created}");
            }
            (found, created) => assert_eq!(found, created, "{name}"),
        }
    }
    Ok(())
}

#[test]
fn size_is_the_length_of_the_stream() -> Result<(), Box<dyn StdError>> {
    let bytes = single_sheet_package_with(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#, None, "")?
        .into_inner();
    let length = u64::try_from(bytes.len())?;
    let workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    assert_eq!(workbook.file_properties().size, Some(length));
    Ok(())
}

#[test]
fn a_stream_has_no_extension() -> Result<(), Box<dyn StdError>> {
    let bytes = single_sheet_package_with(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#, None, "")?
        .into_inner();
    let workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    assert_eq!(workbook.file_properties().extension, None);
    Ok(())
}

#[test]
fn sheet_protection_is_read() -> Result<(), Box<dyn StdError>> {
    for (name, protected) in [
        ("protect_0", true),
        ("protect_1", false),
        ("protect_2", false),
        ("protect_3", true),
        ("protect_4", true),
        ("calc_auto", false),
    ] {
        let workbook = read(name)?;
        let sheet = workbook.sheets().next().ok_or("a sheet")?;
        assert_eq!(sheet.is_protected(), protected, "{name}");
    }
    Ok(())
}

fn protection(locked: bool, formula_hidden: bool) -> CellProtection {
    CellProtection {
        locked,
        formula_hidden,
    }
}

#[test]
fn a_cell_with_the_default_style_is_locked_and_shows_its_formula() -> Result<(), Box<dyn StdError>>
{
    let workbook = read("protect_0")?;
    assert_eq!(workbook.protection_of(0, at(0, 0)), protection(true, false));
    Ok(())
}

#[test]
fn a_cell_unlocked_and_hidden_is_read_as_such() -> Result<(), Box<dyn StdError>> {
    let workbook = read("protect_0")?;
    assert_eq!(workbook.protection_of(0, at(0, 1)), protection(false, true));
    Ok(())
}

#[test]
fn a_cell_unlocked_with_its_formula_shown_is_read_as_such() -> Result<(), Box<dyn StdError>> {
    let workbook = read("protect_0")?;
    assert_eq!(
        workbook.protection_of(0, at(1, 0)),
        protection(false, false)
    );
    Ok(())
}

#[test]
fn a_cell_locked_and_hidden_is_read_as_such() -> Result<(), Box<dyn StdError>> {
    let workbook = read("protect_0")?;
    assert_eq!(workbook.protection_of(0, at(1, 1)), protection(true, true));
    Ok(())
}

#[test]
fn a_cell_past_the_used_area_is_locked_and_shows_its_formula() -> Result<(), Box<dyn StdError>> {
    let workbook = read("protect_0")?;
    assert_eq!(workbook.protection_of(0, at(9, 9)), protection(true, false));
    Ok(())
}

#[test]
fn merged_areas_are_read_and_the_one_of_a_single_cell_is_dropped() -> Result<(), Box<dyn StdError>>
{
    let workbook = read("objects")?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert_eq!(
        sheet.merged_areas(),
        [(at(2, 2), at(3, 3)), (at(1, 5), at(5, 5))]
    );
    Ok(())
}

#[test]
fn merged_areas_keep_the_first_of_overlapping_ones() -> Result<(), Box<dyn StdError>> {
    let workbook = read("overlap")?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert_eq!(sheet.merged_areas(), [(at(0, 0), at(1, 1))]);
    Ok(())
}

fn objects_formats() -> Result<Vec<sheetrs_core::ConditionalFormat>, Box<dyn StdError>> {
    let workbook = read("objects")?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    Ok(sheet.conditional_formats().to_vec())
}

#[test]
fn conditional_formats_keep_the_rules_the_office_loads() -> Result<(), Box<dyn StdError>> {
    let counts: Vec<usize> = objects_formats()?
        .iter()
        .map(|format| format.entries.len())
        .collect();
    assert_eq!(counts, [2, 1, 1, 1, 1, 4, 4, 6, 6, 1, 4]);
    Ok(())
}

#[test]
fn a_conditional_format_reads_its_areas() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        objects_formats()?[0].areas,
        [(at(0, 0), at(4, 0)), (at(0, 2), at(0, 2))]
    );
    Ok(())
}

#[test]
fn a_conditional_format_without_areas_has_none() -> Result<(), Box<dyn StdError>> {
    assert_eq!(objects_formats()?[9].areas, []);
    Ok(())
}

#[test]
fn a_cell_is_rule_reads_its_operator_and_operands() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        objects_formats()?[0].entries[0],
        ConditionalEntry::Condition {
            operator: ConditionOperator::Between,
            first: "1".to_owned(),
            second: "10".to_owned(),
            style: None,
        }
    );
    Ok(())
}

#[test]
fn a_color_scale_rule_is_a_color_scale_entry() -> Result<(), Box<dyn StdError>> {
    assert!(matches!(
        objects_formats()?[2].entries.as_slice(),
        [ConditionalEntry::ColorScale(_)]
    ));
    Ok(())
}

#[test]
fn a_contains_text_rule_is_a_contains_condition() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        objects_formats()?[6].entries[0],
        ConditionalEntry::Condition {
            operator: ConditionOperator::Contains,
            first: "\"ab\"".to_owned(),
            second: String::new(),
            style: None,
        }
    );
    Ok(())
}

#[test]
fn a_time_period_rule_is_a_date_entry() -> Result<(), Box<dyn StdError>> {
    assert!(matches!(
        objects_formats()?[7].entries[3],
        ConditionalEntry::Date { .. }
    ));
    Ok(())
}

#[test]
fn used_area_leaves_out_cells_with_only_a_style() -> Result<(), Box<dyn StdError>> {
    for (name, used) in [
        ("used_styled", (at(0, 0), at(0, 0))),
        ("used_offset", (at(1, 1), at(1, 1))),
        ("objects", (at(0, 0), at(1, 3))),
    ] {
        let workbook = read(name)?;
        let sheet = workbook.sheets().next().ok_or("a sheet")?;
        assert_eq!(sheet.used_area(), Some(used), "{name}");
    }
    Ok(())
}

#[test]
fn extent_keeps_the_cells_with_only_a_style() -> Result<(), Box<dyn StdError>> {
    let workbook = read("used_styled")?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert_eq!(sheet.extent(), Some((at(0, 0), at(6, 9))));
    Ok(())
}
