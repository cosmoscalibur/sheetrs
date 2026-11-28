//! The data that the linter reads from an ODS: the calculation mode and the update of links of
//! `settings.xml`, the creation date of `meta.xml`, the size of the file, the protection of tables
//! and cells, the merged areas, the conditional formats and the used area, as the oracle loads them.

use std::error::Error as StdError;
use std::io::Cursor;
use std::path::PathBuf;

use sheetrs_core::{
    CalculationMode, CellPos, CellProtection, ConditionOperator, ConditionalEntry, LinkUpdate,
    Workbook,
};

mod common;
use common::{content_xml, document, package_with};

const WORK: &str = env!("CARGO_TARGET_TMPDIR");

/// Cell styles with each value of `style:cell-protect`, and one that names no protection and
/// extends the one without protection.
const STYLES: &str = concat!(
    r#"<style:style style:name="ce1" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style>"#,
    r#"<style:style style:name="ce2" style:family="table-cell"><style:table-cell-properties style:cell-protect="formula-hidden"/></style:style>"#,
    r#"<style:style style:name="ce3" style:family="table-cell"><style:table-cell-properties style:cell-protect="hidden-and-protected"/></style:style>"#,
    r#"<style:style style:name="ce4" style:family="table-cell"><style:table-cell-properties style:cell-protect="protected formula-hidden"/></style:style>"#,
    r#"<style:style style:name="ce5" style:family="table-cell"><style:table-cell-properties style:cell-protect="protected"/></style:style>"#,
);

/// The conditional formats that the office writes for the formats of every kind of XLSX.
const FORMATS: &str = concat!(
    r#"<calcext:conditional-formats>"#,
    r#"<calcext:conditional-format calcext:target-range-address="'S1'.A1:'S1'.A5 'S1'.C1:'S1'.C1"><calcext:condition calcext:apply-style-name="Default" calcext:value="between(1,10)" calcext:base-cell-address="'S1'.A1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="formula-is(ISERROR([.A1]))" calcext:base-cell-address="'S1'.A1"/></calcext:conditional-format>"#,
    r#"<calcext:conditional-format calcext:target-range-address="'S1'.A1:'S1'.A5 'S1'.C1:'S1'.C1"><calcext:condition calcext:apply-style-name="Default" calcext:value="=#DIV/0!" calcext:base-cell-address="'S1'.A1"/></calcext:conditional-format>"#,
    r##"<calcext:conditional-format calcext:target-range-address="'S1'.B1:'S1'.B9"><calcext:color-scale><calcext:color-scale-entry calcext:value="0" calcext:type="minimum" calcext:color="#ff0000"/><calcext:color-scale-entry calcext:value="0" calcext:type="maximum" calcext:color="#00ff00"/></calcext:color-scale></calcext:conditional-format>"##,
    r##"<calcext:conditional-format calcext:target-range-address="'S1'.D1:'S1'.D9"><calcext:data-bar calcext:positive-color="#638ec6"><calcext:formatting-entry calcext:value="0" calcext:type="minimum"/><calcext:formatting-entry calcext:value="0" calcext:type="maximum"/></calcext:data-bar></calcext:conditional-format>"##,
    r#"<calcext:conditional-format calcext:target-range-address="'S1'.E1:'S1'.E9"><calcext:icon-set calcext:icon-set-type="3TrafficLights1"><calcext:formatting-entry calcext:value="0" calcext:type="percent"/><calcext:formatting-entry calcext:value="33" calcext:type="percent"/><calcext:formatting-entry calcext:value="67" calcext:type="percent"/></calcext:icon-set></calcext:conditional-format>"#,
    r#"<calcext:conditional-format calcext:target-range-address="'S1'.F1:'S1'.F9"><calcext:condition calcext:apply-style-name="Default" calcext:value="top-elements(3)" calcext:base-cell-address="'S1'.F1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="bottom-percent(10)" calcext:base-cell-address="'S1'.F1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="duplicate" calcext:base-cell-address="'S1'.F1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="unique" calcext:base-cell-address="'S1'.F1"/></calcext:conditional-format>"#,
    r#"<calcext:conditional-format calcext:target-range-address="'S1'.G1:'S1'.G9"><calcext:condition calcext:apply-style-name="Default" calcext:value="contains-text(&quot;ab&quot;)" calcext:base-cell-address="'S1'.G1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="not-contains-text(&quot;ab&quot;)" calcext:base-cell-address="'S1'.G1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="begins-with(&quot;x&quot;)" calcext:base-cell-address="'S1'.G1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="ends-with(&quot;x&quot;)" calcext:base-cell-address="'S1'.G1"/></calcext:conditional-format>"#,
    r#"<calcext:conditional-format calcext:target-range-address="'S1'.H1:'S1'.H9"><calcext:condition calcext:apply-style-name="Default" calcext:value="is-error" calcext:base-cell-address="'S1'.H1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="is-no-error" calcext:base-cell-address="'S1'.H1"/><calcext:date-is calcext:style="Default" calcext:date="yesterday"/><calcext:condition calcext:apply-style-name="Default" calcext:value="above-average" calcext:base-cell-address="'S1'.H1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="below-equal-average" calcext:base-cell-address="'S1'.H1"/></calcext:conditional-format>"#,
    r#"<calcext:conditional-format calcext:target-range-address="'S1'.I1:'S1'.I1"><calcext:condition calcext:apply-style-name="Default" calcext:value="not-between(1,2)" calcext:base-cell-address="'S1'.I1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="&lt;1" calcext:base-cell-address="'S1'.I1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="&lt;=1" calcext:base-cell-address="'S1'.I1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="&gt;=1" calcext:base-cell-address="'S1'.I1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="!=&quot;a&quot;" calcext:base-cell-address="'S1'.I1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="&gt;[.$A$1]" calcext:base-cell-address="'S1'.I1"/></calcext:conditional-format>"#,
    r#"<calcext:conditional-format calcext:target-range-address="'S1'.J1"></calcext:conditional-format>"#,
    r#"<calcext:conditional-format calcext:target-range-address="'S1'.K1"><calcext:condition calcext:apply-style-name="Default" calcext:value="bogus(1)" calcext:base-cell-address="'S1'.K1"/></calcext:conditional-format>"#,
    r#"<calcext:conditional-format calcext:target-range-address="'S1'.L1:'S1'.L9"><calcext:condition calcext:apply-style-name="Default" calcext:value="top-percent(5)" calcext:base-cell-address="'S1'.L1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="bottom-elements(2)" calcext:base-cell-address="'S1'.L1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="above-equal-average" calcext:base-cell-address="'S1'.L1"/><calcext:condition calcext:apply-style-name="Default" calcext:value="below-average" calcext:base-cell-address="'S1'.L1"/></calcext:conditional-format>"#,
    r#"</calcext:conditional-formats>"#,
);

/// Cells with each protection, a value with a formula, an area of two by two merged and a column
/// of three merged.
const ROWS: &str = concat!(
    r#"<table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="5"/><table:table-cell table:style-name="ce2" table:formula="of:=[.A1]*2" office:value-type="float" office:value="10"/><table:table-cell table:style-name="ce3" office:value-type="float" office:value="1"/><table:table-cell table:style-name="ce4" office:value-type="float" office:value="1"/><table:table-cell table:style-name="ce5" office:value-type="float" office:value="1"/></table:table-row>"#,
    r#"<table:table-row><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="2" office:value-type="float" office:value="1"/><table:covered-table-cell/><table:table-cell/><table:table-cell table:number-columns-spanned="1" table:number-rows-spanned="3"/></table:table-row>"#,
    r#"<table:table-row><table:covered-table-cell table:number-columns-repeated="2"/><table:table-cell/><table:covered-table-cell/></table:table-row>"#,
    r#"<table:table-row><table:table-cell table:number-columns-repeated="3"/><table:covered-table-cell/></table:table-row>"#,
);

/// A row repeated three times with a cell that spans two columns and one that spans two rows.
const REPEATED_SPANS: &str = r#"<table:table table:name="S1"><table:table-row table:number-rows-repeated="3"><table:table-cell table:number-columns-spanned="2" office:value-type="float" office:value="1"/><table:covered-table-cell/><table:table-cell table:number-rows-spanned="2"/></table:table-row></table:table>"#;

/// A `settings.xml` with these configuration items in the set `set`, with the namespace
/// declarations `declarations`.
fn settings_xml(declarations: &str, set: &str, items: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" {declarations} office:version="1.3"><office:settings><config:config-item-set config:name="{set}">{items}</config:config-item-set></office:settings></office:document-settings>"#
    )
}

fn item(name: &str, kind: &str, value: &str) -> String {
    format!(
        r#"<config:config-item config:name="{name}" config:type="{kind}">{value}</config:config-item>"#
    )
}

/// The code of the Basic module of the fixture: a tab, an entity and a line of its own for a
/// backslash.
const BASIC_CODE: &str = "Sub Main\n\tx = &quot;a&amp;b&quot;\nREM \\\nEnd Sub\n";

/// A library `Standard` with the module `Module1` whose code is `BASIC_CODE`.
fn basic_parts() -> Vec<(String, String)> {
    vec![
        (
            "Basic/script-lc.xml".to_owned(),
            r#"<?xml version="1.0" encoding="UTF-8"?><library:libraries xmlns:library="http://openoffice.org/2000/library"><library:library library:name="Standard" library:link="false"/></library:libraries>"#.to_owned(),
        ),
        (
            "Basic/Standard/script-lb.xml".to_owned(),
            r#"<?xml version="1.0" encoding="UTF-8"?><library:library xmlns:library="http://openoffice.org/2000/library" library:name="Standard"><library:element library:name="Module1"/></library:library>"#.to_owned(),
        ),
        (
            "Basic/Standard/Module1.xml".to_owned(),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8"?><script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">{BASIC_CODE}</script:module>"#
            ),
        ),
    ]
}

/// A `meta.xml` with this creation date.
fn meta_xml(created: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" office:version="1.3"><office:meta><meta:creation-date>{created}</meta:creation-date></office:meta></office:document-meta>"#
    )
}

fn cases() -> Vec<(String, Vec<u8>)> {
    let objects = document(
        STYLES,
        &format!(
            r#"<table:table table:name="S1" table:protected="true">{ROWS}{FORMATS}</table:table>"#
        ),
    );
    let plain = document(
        STYLES,
        r#"<table:table table:name="S1"><table:table-row><table:table-cell/><table:table-cell office:value-type="float" office:value="1"/></table:table-row><table:table-row table:number-rows-repeated="5"><table:table-cell/></table:table-row><table:table-row><table:table-cell table:number-columns-repeated="9"/><table:table-cell table:style-name="ce1"/></table:table-row></table:table>"#,
    );
    let settings = |items: &str| {
        (
            "settings.xml".to_owned(),
            settings_xml(
                r#"xmlns:ooo="http://openoffice.org/2004/office""#,
                "ooo:configuration-settings",
                items,
            ),
        )
    };
    let manual = item("AutoCalculate", "boolean", "false");
    let meta = |created: &str| ("meta.xml".to_owned(), meta_xml(created));
    let build = |content: &str, extra: &[(String, String)]| -> Vec<u8> {
        package_with(content, extra)
            .map(Cursor::into_inner)
            .unwrap_or_default()
    };
    vec![
        ("objects".to_owned(), build(&objects, &[])),
        ("plain".to_owned(), build(&plain, &[])),
        (
            "repeated_spans".to_owned(),
            build(&document("", REPEATED_SPANS), &[]),
        ),
        (
            "manual".to_owned(),
            build(
                &plain,
                &[settings(
                    &(item("AutoCalculate", "boolean", "false")
                        + &item("LinkUpdateMode", "short", "1")),
                )],
            ),
        ),
        (
            "automatic".to_owned(),
            build(
                &plain,
                &[settings(
                    &(item("AutoCalculate", "boolean", "true")
                        + &item("LinkUpdateMode", "short", "0")),
                )],
            ),
        ),
        (
            "links_always".to_owned(),
            build(&plain, &[settings(&item("LinkUpdateMode", "short", "2"))]),
        ),
        (
            "undeclared_prefix".to_owned(),
            build(
                &plain,
                &[(
                    "settings.xml".to_owned(),
                    settings_xml("", "ooo:configuration-settings", &manual),
                )],
            ),
        ),
        (
            "other_prefix".to_owned(),
            build(
                &plain,
                &[(
                    "settings.xml".to_owned(),
                    settings_xml(
                        r#"xmlns:o="http://openoffice.org/2004/office""#,
                        "o:configuration-settings",
                        &manual,
                    ),
                )],
            ),
        ),
        ("basic".to_owned(), build(&plain, &basic_parts())),
        (
            "created".to_owned(),
            build(&plain, &[meta("2019-03-04T05:06:07")]),
        ),
        (
            "created_zone".to_owned(),
            build(&plain, &[meta("2019-03-04T05:06:07+02:00")]),
        ),
        (
            "created_day".to_owned(),
            build(&plain, &[meta("2019-03-04")]),
        ),
        (
            "created_garbage".to_owned(),
            build(&plain, &[meta("garbage")]),
        ),
    ]
}

fn read(name: &str) -> Result<Workbook, Box<dyn StdError>> {
    let (_, bytes) = cases()
        .into_iter()
        .find(|(found, _)| found == name)
        .ok_or("no such case")?;
    Ok(sheetrs_ods::read(Cursor::new(bytes))?)
}

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

/// A formula of ODS as the office shows it: its references without brackets and without the point.
fn as_shown(formula: &str) -> String {
    formula.replace("[.", "").replace(']', "")
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn lint_data_read_as_the_oracle() -> Result<(), Box<dyn StdError>> {
    let directory = PathBuf::from(WORK).join("lint_data");
    std::fs::create_dir_all(&directory)?;
    let mut paths = Vec::new();
    let mut models = Vec::new();
    for (name, bytes) in cases() {
        let path = directory.join(format!("{name}.ods"));
        std::fs::write(&path, &bytes)?;
        paths.push(path);
        let workbook = sheetrs_ods::read(Cursor::new(bytes))?;
        models.push((name, sheetrs_testkit::lint_data::lines(&workbook, as_shown)));
    }
    let dumps = sheetrs_testkit::lint_data::dump(&paths)?;
    for ((name, model), oracle) in models.iter().zip(&dumps) {
        // The API of the office gives the update of links of its settings after a load, whatever
        // `LinkUpdateMode` the document holds.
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
fn settings_of_the_configuration() -> Result<(), Box<dyn StdError>> {
    for (name, calculation, links) in [
        ("manual", CalculationMode::Manual, LinkUpdate::OnRequest),
        ("automatic", CalculationMode::Automatic, LinkUpdate::Never),
        (
            "links_always",
            CalculationMode::Automatic,
            LinkUpdate::Always,
        ),
        ("plain", CalculationMode::Automatic, LinkUpdate::Global),
        // The name of the set is a qualified name: its prefix has to be declared.
        (
            "undeclared_prefix",
            CalculationMode::Automatic,
            LinkUpdate::Global,
        ),
        ("other_prefix", CalculationMode::Manual, LinkUpdate::Global),
    ] {
        let workbook = read(name)?;
        assert_eq!(workbook.settings().calculation, calculation, "{name}");
        assert_eq!(workbook.settings().link_update, links, "{name}");
    }
    Ok(())
}

#[test]
fn creation_date_of_the_metadata() -> Result<(), Box<dyn StdError>> {
    let created = 43_528.0 + 5.0 / 24.0 + 6.0 / 1440.0 + 7.0 / 86_400.0;
    let found = read("created")?.file_properties().created.ok_or("a date")?;
    assert!((found - created).abs() < 1e-9, "{found}");
    assert_eq!(
        read("created_day")?.file_properties().created,
        Some(43_528.0)
    );
    assert_eq!(read("created_garbage")?.file_properties().created, None);
    assert_eq!(read("plain")?.file_properties().created, None);
    Ok(())
}

#[test]
fn size_is_the_length_of_the_stream() -> Result<(), Box<dyn StdError>> {
    let (_, bytes) = cases().into_iter().next().ok_or("a case")?;
    let length = u64::try_from(bytes.len())?;
    let workbook = sheetrs_ods::read(Cursor::new(bytes))?;
    assert_eq!(workbook.file_properties().size, Some(length));
    Ok(())
}

#[test]
fn table_and_cell_protection() -> Result<(), Box<dyn StdError>> {
    let workbook = read("objects")?;
    assert!(workbook.sheets().next().ok_or("a sheet")?.is_protected());
    assert!(
        !read("plain")?
            .sheets()
            .next()
            .ok_or("a sheet")?
            .is_protected()
    );
    let protection = |locked, formula_hidden| CellProtection {
        locked,
        formula_hidden,
    };
    for (col, expected) in [
        (0, protection(false, false)),
        (1, protection(false, true)),
        (2, protection(true, true)),
        (3, protection(true, true)),
        (4, protection(true, false)),
        (5, protection(true, false)),
    ] {
        assert_eq!(workbook.protection_of(0, at(0, col)), expected, "{col}");
    }
    Ok(())
}

#[test]
fn spans_of_a_repeated_row_merge_once() -> Result<(), Box<dyn StdError>> {
    let workbook = read("repeated_spans")?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert_eq!(
        sheet.merged_areas(),
        [(at(0, 0), at(0, 1)), (at(0, 2), at(1, 2))]
    );
    Ok(())
}

#[test]
fn spanned_cells_are_merged_areas() -> Result<(), Box<dyn StdError>> {
    let workbook = read("objects")?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert_eq!(
        sheet.merged_areas(),
        [(at(1, 0), at(2, 1)), (at(1, 3), at(3, 3))]
    );
    Ok(())
}

#[test]
fn conditional_formats_of_the_office() -> Result<(), Box<dyn StdError>> {
    let workbook = read("objects")?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    let formats = sheet.conditional_formats();
    let counts: Vec<usize> = formats.iter().map(|format| format.entries.len()).collect();
    // A format without entries stays, and a condition that the office does not write is an
    // equality without a formula.
    assert_eq!(counts, [2, 1, 1, 1, 1, 4, 4, 5, 6, 0, 1, 4]);
    assert_eq!(
        formats[0].areas,
        [(at(0, 0), at(4, 0)), (at(0, 2), at(0, 2))]
    );
    assert_eq!(
        formats[0].entries[1],
        ConditionalEntry::Condition {
            operator: ConditionOperator::Expression,
            first: "ISERROR([.A1])".to_owned(),
            second: String::new(),
        }
    );
    assert_eq!(formats[7].entries[2], ConditionalEntry::Date);
    Ok(())
}

#[test]
fn table_without_settings_parts() -> Result<(), Box<dyn StdError>> {
    let content = content_xml(
        r#"<table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row>"#,
        "",
        "",
    );
    let workbook = sheetrs_ods::read(package_with(&content, &[])?)?;
    assert_eq!(workbook.settings().calculation, CalculationMode::Automatic);
    assert_eq!(workbook.settings().link_update, LinkUpdate::Global);
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert!(sheet.merged_areas().is_empty() && sheet.conditional_formats().is_empty());
    Ok(())
}

#[test]
fn code_of_basic_modules() -> Result<(), Box<dyn StdError>> {
    let workbook = read("basic")?;
    assert_eq!(workbook.macro_modules().len(), 1);
    assert_eq!(
        workbook.macro_code(0),
        Some("Sub Main\n\tx = \"a&b\"\nREM \\\nEnd Sub\n")
    );
    assert_eq!(read("plain")?.macro_code(0), None);
    Ok(())
}

#[test]
fn used_area_leaves_out_cells_with_only_a_style() -> Result<(), Box<dyn StdError>> {
    let workbook = read("plain")?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert_eq!(sheet.used_area(), Some((at(0, 1), at(0, 1))));
    Ok(())
}
