//! The data that the linter reads from an ODS: the calculation mode and the update of links of
//! `settings.xml`, the creation date of `meta.xml`, the size of the file, the protection of tables
//! and cells, the merged areas, the conditional formats and the used area, as the oracle loads them.

use std::error::Error as StdError;
use std::io::Cursor;
use std::path::PathBuf;

use sheetrs_core::{
    CalculationMode, CellPos, CellProtection, CellStyle, ConditionOperator, ConditionalEntry,
    ConditionalStyle, LinkUpdate, Workbook,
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

/// Cell styles with each way of giving a color to the text and the background: a color, the
/// automatic color, a transparent background, a color that is not one, and the styles `Red` and
/// `Lit` of `styles.xml` as parents.
const COLOR_STYLES: &str = concat!(
    r##"<style:style style:name="ce1" style:family="table-cell"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:color="#ff0000"/></style:style>"##,
    r##"<style:style style:name="ce2" style:family="table-cell"><style:table-cell-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:background-color="#00ff00"/></style:style>"##,
    r#"<style:style style:name="ce3" style:family="table-cell"><style:table-cell-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:background-color="transparent"/></style:style>"#,
    r#"<style:style style:name="ce4" style:family="table-cell" style:parent-style-name="Red"/>"#,
    r##"<style:style style:name="ce5" style:family="table-cell" style:parent-style-name="Red"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:color="#00ff00"/></style:style>"##,
    r##"<style:style style:name="ce6" style:family="table-cell"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" style:use-window-font-color="true" fo:color="#ff0000"/></style:style>"##,
    r##"<style:style style:name="ce7" style:family="table-cell"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:color="#FF00FF"/></style:style>"##,
    r#"<style:style style:name="ce8" style:family="table-cell" style:parent-style-name="Red"><style:table-cell-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:background-color="transparent"/></style:style>"#,
    r#"<style:style style:name="ce9" style:family="table-cell"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:color="red"/></style:style>"#,
    r##"<style:style style:name="ce10" style:family="table-cell"><style:table-cell-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:background-color="#ffffff"/><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:color="#ffffff"/></style:style>"##,
    r#"<style:style style:name="ce11" style:family="table-cell" style:parent-style-name="Missing"/>"#,
    r#"<style:style style:name="ce12" style:family="table-cell"><style:text-properties style:use-window-font-color="false"/></style:style>"#,
    r#"<style:style style:name="ce13" style:family="table-cell" style:parent-style-name="Default"/>"#,
    r#"<style:style style:name="ce14" style:family="table-cell" style:parent-style-name="Lit"/>"#,
);

/// A `styles.xml` whose default style of cells has `default_style` and whose style `Default` has
/// `default`, with `Red` (blue text over yellow) and `Lit`, which extends `Red`.
fn color_styles_xml(default_style: &str, default: &str) -> String {
    format!(
        r##"<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:styles><style:default-style style:family="table-cell">{default_style}</style:default-style><style:style style:name="Default" style:family="table-cell">{default}</style:style><style:style style:name="Red" style:family="table-cell" style:parent-style-name="Default"><style:text-properties fo:color="#0000ff"/><style:table-cell-properties fo:background-color="#ffff00"/></style:style><style:style style:name="Lit" style:family="table-cell" style:parent-style-name="Red"/></office:styles></office:document-styles>"##
    )
}

/// A table with a cell of each of `COLOR_STYLES` in its first row, an empty cell and a cell
/// without a style.
fn color_table() -> String {
    let cells = (1..=14).fold(String::new(), |cells, index| {
        cells
            + &format!(
                r#"<table:table-cell table:style-name="ce{index}" office:value-type="float" office:value="1"/>"#
            )
    });
    format!(
        r#"<table:table table:name="S1"><table:table-row>{cells}</table:table-row><table:table-row><table:table-cell/><table:table-cell office:value-type="float" office:value="1"/></table:table-row></table:table>"#
    )
}

/// The cases of the colors: without colors in the style `Default`, with them, and with them in the
/// default style of cells.
fn color_cases() -> Vec<(String, Vec<u8>)> {
    let colors = document(COLOR_STYLES, &color_table());
    let colored = r##"<style:text-properties fo:color="#123456"/><style:table-cell-properties style:cell-protect="none" fo:background-color="#654321"/>"##;
    let build = |default_style: &str, default: &str| -> Vec<u8> {
        let styles = (
            "styles.xml".to_owned(),
            color_styles_xml(default_style, default),
        );
        package_with(&colors, &[styles])
            .map(Cursor::into_inner)
            .unwrap_or_default()
    };
    vec![
        ("colors".to_owned(), build("", "")),
        ("colors_of_default".to_owned(), build("", colored)),
        ("colors_of_default_style".to_owned(), build(colored, "")),
    ]
}

/// The `styles.xml` of the case `defaults`: a `Default` with a format and a protection, and a
/// red style.
const DEFAULT_NAMED_STYLES: &str = concat!(
    r#"<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:styles>"#,
    r#"<number:number-style style:name="N2"><number:number number:decimal-places="2" number:min-decimal-places="2" number:min-integer-digits="1"/></number:number-style>"#,
    r#"<style:style style:name="Default" style:family="table-cell" style:data-style-name="N2"><style:table-cell-properties style:cell-protect="none"/></style:style>"#,
    r##"<style:style style:name="Red" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#ff0000"/></style:style>"##,
    r#"</office:styles></office:document-styles>"#,
);

/// The automatic styles of the case `defaults`: one with `style:map` and one without.
const DEFAULT_STYLES: &str = concat!(
    r#"<style:style style:name="mapped" style:family="table-cell" style:parent-style-name="Default"><style:map style:condition="cell-content()&gt;1" style:apply-style-name="Red" style:base-cell-address="S1.A1"/></style:style>"#,
    r#"<style:style style:name="own" style:family="table-cell" style:parent-style-name="Default"/>"#,
);

/// The case `defaults`, whose styles are [`DEFAULT_NAMED_STYLES`] and [`DEFAULT_STYLES`].
fn defaults_case() -> (String, Vec<u8>) {
    let defaults = document(
        DEFAULT_STYLES,
        r#"<table:table table:name="S1" table:protected="true"><table:table-column table:default-cell-style-name="mapped"/><table:table-column table:number-columns-repeated="2" table:default-cell-style-name="mapped"/><table:table-column/><table:table-row><table:table-cell office:value-type="float" office:value="5"/><table:table-cell table:style-name="own" office:value-type="float" office:value="5"/><table:table-cell/></table:table-row><table:table-row><table:table-cell table:number-columns-spanned="2" table:number-columns-repeated="3"/></table:table-row></table:table>"#,
    );
    let named = [("styles.xml".to_owned(), DEFAULT_NAMED_STYLES.to_owned())];
    let bytes = package_with(&defaults, &named)
        .map(Cursor::into_inner)
        .unwrap_or_default();
    ("defaults".to_owned(), bytes)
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

/// A case whose formulas refer to two documents, one of them twice and one inside a text.
fn link_case() -> (String, Vec<u8>) {
    let table = r#"<table:table table:name="S1"><table:table-row><table:table-cell table:formula="of:=['file:///tmp/b.ods'#$Sheet1.A1]+['file:///tmp/a.ods'#$Sheet1.A1]+['file:///tmp/b.ods'#$Sheet1.B1]" office:value-type="float" office:value="1"/><table:table-cell table:formula="of:=LEN(&quot;'file:///tmp/c.ods'#&quot;)+['file:///tmp/a.ods'#$Sheet1.A1]" office:value-type="float" office:value="1"/></table:table-row></table:table>"#;
    let bytes = package_with(&document("", table), &[])
        .map(Cursor::into_inner)
        .unwrap_or_default();
    ("links".to_owned(), bytes)
}

/// The cases of the table a document opens on: tables `A`, `B` and `C`, hidden as each case
/// says, and the `ActiveTable` of its view, or no `settings.xml`.
fn view_cases() -> Vec<(String, Vec<u8>)> {
    let styles = r#"<style:style style:name="shown" style:family="table"><style:table-properties table:display="true"/></style:style><style:style style:name="hidden" style:family="table"><style:table-properties table:display="false"/></style:style>"#;
    let build = |hidden: [bool; 3], active: Option<&str>| -> Vec<u8> {
        let tables: String = ["A", "B", "C"]
            .iter()
            .zip(hidden)
            .fold(String::new(), |tables, (name, hidden)| {
                let style = if hidden { "hidden" } else { "shown" };
                tables
                    + &format!(
                        r#"<table:table table:name="{name}" table:style-name="{style}"><table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row></table:table>"#
                    )
            });
        let settings = active.map(|name| {
            (
                "settings.xml".to_owned(),
                format!(
                    r#"<?xml version="1.0" encoding="UTF-8"?><office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.3"><office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry><config:config-item config:name="ActiveTable" config:type="string">{name}</config:config-item></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>"#
                ),
            )
        });
        package_with(&document(styles, &tables), settings.as_slice())
            .map(Cursor::into_inner)
            .unwrap_or_default()
    };
    vec![
        ("first_hidden".to_owned(), build([true, false, false], None)),
        (
            "active_hidden".to_owned(),
            build([false, true, false], Some("B")),
        ),
        (
            "active_missing".to_owned(),
            build([true, false, false], Some("Z")),
        ),
        (
            "every_table_hidden".to_owned(),
            build([true, true, true], Some("B")),
        ),
        (
            "every_table_hidden_without_settings".to_owned(),
            build([true, true, true], None),
        ),
    ]
}

/// The cases of the settings and objects, then those of the colors, of the links and of the
/// view.
fn every_case() -> Vec<(String, Vec<u8>)> {
    let mut every = cases();
    every.extend(color_cases());
    every.push(link_case());
    every.push(defaults_case());
    every.extend(view_cases());
    every
}

fn read(name: &str) -> Result<Workbook, Box<dyn StdError>> {
    let (_, bytes) = every_case()
        .into_iter()
        .find(|(found, _)| found == name)
        .ok_or("no such case")?;
    Ok(sheetrs_ods::read(Cursor::new(bytes))?)
}

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

/// A formula of ODS as the office shows it: its references without brackets and without the point.
fn show_formula(formula: &str) -> String {
    formula.replace("[.", "").replace(']', "")
}

/// What the model reads and what the oracle dumps, for each case that the tests write.
type LintCase = (String, Vec<String>, Vec<String>);

fn models_and_dumps() -> Result<Vec<LintCase>, Box<dyn StdError>> {
    let directory = PathBuf::from(WORK).join("lint_data");
    std::fs::create_dir_all(&directory)?;
    let mut paths = Vec::new();
    let mut models = Vec::new();
    for (name, bytes) in every_case() {
        let path = directory.join(format!("{name}.ods"));
        std::fs::write(&path, &bytes)?;
        paths.push(path);
        let workbook = sheetrs_ods::read(Cursor::new(bytes))?;
        models.push((
            name,
            sheetrs_testkit::lint_data::lines(&workbook, show_formula),
        ));
    }
    let dumps = sheetrs_testkit::lint_data::dump(&paths)?;
    Ok(models
        .into_iter()
        .zip(dumps)
        .map(|((name, model), oracle)| (name.clone(), model, oracle))
        .collect())
}

fn without_links(line: &str) -> String {
    line.split("\tlinks=").next().unwrap_or_default().to_owned()
}

#[test]
fn a_cell_without_a_style_has_the_format_and_protection_of_default() -> Result<(), Box<dyn StdError>>
{
    let (_, bytes) = defaults_case();
    let workbook = sheetrs_ods::read(Cursor::new(bytes))?;
    let style = workbook.default_cell_style();
    assert_eq!(&*style.number_format, "0.00");
    assert!(!style.protection.locked);
    Ok(())
}

#[test]
fn a_general_cell_under_a_formatted_default_is_written_as_general() -> Result<(), Box<dyn StdError>>
{
    let (_, bytes) = defaults_case();
    let mut workbook = sheetrs_ods::read(Cursor::new(bytes))?;
    let general = workbook.add_cell_style(sheetrs_core::CellStyle::default());
    let pos = sheetrs_core::CellPos { row: 0, col: 3 };
    workbook.set_cell_style(0, pos, general);
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    written.set_position(0);
    let read = sheetrs_ods::read(written)?;
    assert_eq!(read.number_format_of(0, pos), "General");
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_gives_the_update_of_links_of_its_settings_after_a_load()
-> Result<(), Box<dyn StdError>> {
    for (name, _, oracle) in models_and_dumps()? {
        // The API of the office gives the update of links of its settings after a load, whatever
        // `LinkUpdateMode` the document holds.
        let calc = oracle.first().ok_or("an empty dump")?;
        assert!(calc.ends_with("\tlinks=3"), "{name}: {calc}");
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_calculation_settings_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    for (name, model, oracle) in models_and_dumps()? {
        let calc = oracle.first().ok_or("an empty dump")?;
        assert_eq!(without_links(&model[0]), without_links(calc), "{name}");
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_lint_data_of_the_cases_is_read_as_the_oracle_reads_it() -> Result<(), Box<dyn StdError>> {
    for (name, model, oracle) in models_and_dumps()? {
        assert_eq!(&model[1..], &oracle[1..], "{name}");
    }
    Ok(())
}

/// The documents of the configuration with the calculation mode and the link update that each gives.
const CONFIGURATIONS: [(&str, CalculationMode, LinkUpdate); 6] = [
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
];

#[test]
fn the_calculation_mode_is_read_from_the_configuration() -> Result<(), Box<dyn StdError>> {
    for (name, calculation, _) in CONFIGURATIONS {
        let workbook = read(name)?;
        assert_eq!(workbook.settings().calculation, calculation, "{name}");
    }
    Ok(())
}

#[test]
fn the_link_update_is_read_from_the_configuration() -> Result<(), Box<dyn StdError>> {
    for (name, _, links) in CONFIGURATIONS {
        let workbook = read(name)?;
        assert_eq!(workbook.settings().link_update, links, "{name}");
    }
    Ok(())
}

#[test]
fn the_creation_date_is_read_from_the_metadata() -> Result<(), Box<dyn StdError>> {
    let created = 43_528.0 + 5.0 / 24.0 + 6.0 / 1440.0 + 7.0 / 86_400.0;
    let found = read("created")?.file_properties().created.ok_or("a date")?;
    assert!((found - created).abs() < 1e-9, "{found}");
    Ok(())
}

#[test]
fn the_creation_date_of_a_day_is_read_from_the_metadata() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        read("created_day")?.file_properties().created,
        Some(43_528.0)
    );
    Ok(())
}

#[test]
fn a_creation_date_that_is_not_one_is_not_read() -> Result<(), Box<dyn StdError>> {
    assert_eq!(read("created_garbage")?.file_properties().created, None);
    Ok(())
}

#[test]
fn a_document_without_a_creation_date_has_none() -> Result<(), Box<dyn StdError>> {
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

fn protection(locked: bool, formula_hidden: bool) -> CellProtection {
    CellProtection {
        locked,
        formula_hidden,
    }
}

#[test]
fn a_protected_table_is_read_as_protected() -> Result<(), Box<dyn StdError>> {
    let workbook = read("objects")?;
    assert!(workbook.sheets().next().ok_or("a sheet")?.is_protected());
    Ok(())
}

#[test]
fn a_table_without_protection_is_read_as_unprotected() -> Result<(), Box<dyn StdError>> {
    assert!(
        !read("plain")?
            .sheets()
            .next()
            .ok_or("a sheet")?
            .is_protected()
    );
    Ok(())
}

#[test]
fn a_cell_unlocked_with_its_formula_shown_is_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("objects")?;
    assert_eq!(
        workbook.protection_of(0, at(0, 0)),
        protection(false, false)
    );
    Ok(())
}

#[test]
fn a_cell_unlocked_and_hidden_is_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("objects")?;
    assert_eq!(workbook.protection_of(0, at(0, 1)), protection(false, true));
    Ok(())
}

#[test]
fn a_cell_locked_and_hidden_is_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("objects")?;
    assert_eq!(workbook.protection_of(0, at(0, 2)), protection(true, true));
    Ok(())
}

#[test]
fn a_cell_of_the_fourth_column_locked_and_hidden_is_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("objects")?;
    assert_eq!(workbook.protection_of(0, at(0, 3)), protection(true, true));
    Ok(())
}

#[test]
fn a_cell_locked_with_its_formula_shown_is_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("objects")?;
    assert_eq!(workbook.protection_of(0, at(0, 4)), protection(true, false));
    Ok(())
}

#[test]
fn a_cell_of_the_sixth_column_locked_with_its_formula_shown_is_read()
-> Result<(), Box<dyn StdError>> {
    let workbook = read("objects")?;
    assert_eq!(workbook.protection_of(0, at(0, 5)), protection(true, false));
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

fn objects_formats() -> Result<Workbook, Box<dyn StdError>> {
    read("objects")
}

/// A format without entries stays, and a condition that the office does not write is an
/// equality without a formula.
#[test]
fn conditional_formats_keep_the_entries_that_the_office_writes() -> Result<(), Box<dyn StdError>> {
    let workbook = objects_formats()?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    let counts: Vec<usize> = sheet
        .conditional_formats()
        .iter()
        .map(|format| format.entries.len())
        .collect();
    assert_eq!(counts, [2, 1, 1, 1, 1, 4, 4, 5, 6, 0, 1, 4]);
    Ok(())
}

#[test]
fn a_conditional_format_reads_its_areas() -> Result<(), Box<dyn StdError>> {
    let workbook = objects_formats()?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert_eq!(
        sheet.conditional_formats()[0].areas,
        [(at(0, 0), at(4, 0)), (at(0, 2), at(0, 2))]
    );
    Ok(())
}

#[test]
fn an_expression_condition_reads_its_formula() -> Result<(), Box<dyn StdError>> {
    let workbook = objects_formats()?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert_eq!(
        sheet.conditional_formats()[0].entries[1],
        ConditionalEntry::Condition {
            operator: ConditionOperator::Expression,
            first: "ISERROR([.A1])".to_owned(),
            second: String::new(),
            style: None,
        }
    );
    Ok(())
}

#[test]
fn a_date_condition_is_a_date_entry() -> Result<(), Box<dyn StdError>> {
    let workbook = objects_formats()?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert!(matches!(
        sheet.conditional_formats()[7].entries[2],
        ConditionalEntry::Date { .. }
    ));
    Ok(())
}

/// The cell styles with `style:map` that the office writes for a condition greater than a cell of
/// another sheet, one between two numbers and one of a formula (`observe_conditional_forms.py` of
/// `sheetrs-testkit`). Their base is `A1`: the cells of the third, from `E2`, read `$A3`, as the
/// office writes it once the cells of the sheet move.
const MAPPED_STYLES: &str = concat!(
    r#"<office:automatic-styles>"#,
    r#"<style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Default"><style:map style:condition="cell-content()&gt;[$Other.$A$1]" style:apply-style-name="Good" style:base-cell-address="Sheet1.A1"/></style:style>"#,
    r#"<style:style style:name="ce2" style:family="table-cell" style:parent-style-name="Default"><style:map style:condition="cell-content-is-between(1,3)" style:apply-style-name="Bad" style:base-cell-address="Sheet1.A1"/></style:style>"#,
    r#"<style:style style:name="ce3" style:family="table-cell" style:parent-style-name="Default"><style:map style:condition="is-true-formula([.$A2]&gt;2)" style:apply-style-name="Good" style:base-cell-address="Sheet1.A1"/></style:style>"#,
    r#"</office:automatic-styles>"#,
);

/// The cells of the styles of [`MAPPED_STYLES`]: `A1:A5` of `ce1`, `C1:C2` of `ce2` and `E2:F3` of
/// `ce3`, as the office writes them.
const MAPPED_ROWS: &str = concat!(
    r#"<table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="0"/><table:table-cell/><table:table-cell table:style-name="ce2"/></table:table-row>"#,
    r#"<table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="1"/><table:table-cell/><table:table-cell table:style-name="ce2"/><table:table-cell/><table:table-cell table:style-name="ce3" table:number-columns-repeated="2"/></table:table-row>"#,
    r#"<table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="2"/><table:table-cell table:number-columns-repeated="3"/><table:table-cell table:style-name="ce3" table:number-columns-repeated="2"/></table:table-row>"#,
    r#"<table:table-row table:number-rows-repeated="2"><table:table-cell table:style-name="ce1" office:value-type="float" office:value="3"/></table:table-row>"#,
);

#[test]
fn conditional_styles_alone_are_conditional_formats() -> Result<(), Box<dyn StdError>> {
    let condition =
        |operator, (first, second): (&str, &str), style: &str| ConditionalEntry::Condition {
            operator,
            first: first.to_owned(),
            second: second.to_owned(),
            style: Some(ConditionalStyle {
                name: style.into(),
                ..ConditionalStyle::default()
            }),
        };
    let content = content_xml(MAPPED_ROWS, "", "")
        .replace("<office:body>", &format!("{MAPPED_STYLES}<office:body>"));
    let workbook = sheetrs_ods::read(package_with(&content, &[])?)?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    let formats: Vec<_> = sheet
        .conditional_formats()
        .iter()
        .map(|format| (format.areas.clone(), format.entries.clone()))
        .collect();
    assert_eq!(
        formats,
        [
            (
                vec![(at(0, 0), at(4, 0))],
                vec![condition(
                    ConditionOperator::Greater,
                    ("[$Other.$A$1]", ""),
                    "Good"
                )]
            ),
            (
                vec![(at(0, 2), at(1, 2))],
                vec![condition(ConditionOperator::Between, ("1", "3"), "Bad")]
            ),
            (
                vec![(at(1, 4), at(2, 5))],
                vec![condition(
                    ConditionOperator::Expression,
                    ("[.$A3]>2", ""),
                    "Good"
                )]
            ),
        ]
    );
    Ok(())
}

#[test]
fn the_conditional_formats_the_office_writes_beside_the_styles_are_read_alone()
-> Result<(), Box<dyn StdError>> {
    let both = content_xml(&format!("{MAPPED_ROWS}{FORMATS}"), "", "")
        .replace("<office:body>", &format!("{MAPPED_STYLES}<office:body>"));
    let workbook = sheetrs_ods::read(package_with(&both, &[])?)?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert_eq!(sheet.conditional_formats().len(), 12);
    Ok(())
}

fn workbook_without_settings_parts() -> Result<Workbook, Box<dyn StdError>> {
    let content = content_xml(
        r#"<table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row>"#,
        "",
        "",
    );
    Ok(sheetrs_ods::read(package_with(&content, &[])?)?)
}

#[test]
fn a_table_without_settings_parts_calculates_automatically() -> Result<(), Box<dyn StdError>> {
    let workbook = workbook_without_settings_parts()?;
    assert_eq!(workbook.settings().calculation, CalculationMode::Automatic);
    Ok(())
}

#[test]
fn a_table_without_settings_parts_updates_links_globally() -> Result<(), Box<dyn StdError>> {
    let workbook = workbook_without_settings_parts()?;
    assert_eq!(workbook.settings().link_update, LinkUpdate::Global);
    Ok(())
}

#[test]
fn a_table_without_settings_parts_has_no_merged_areas() -> Result<(), Box<dyn StdError>> {
    let workbook = workbook_without_settings_parts()?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert_eq!(sheet.merged_areas(), []);
    Ok(())
}

#[test]
fn a_table_without_settings_parts_has_no_conditional_formats() -> Result<(), Box<dyn StdError>> {
    let workbook = workbook_without_settings_parts()?;
    let sheet = workbook.sheets().next().ok_or("a sheet")?;
    assert_eq!(sheet.conditional_formats(), []);
    Ok(())
}

#[test]
fn a_basic_library_lists_its_module() -> Result<(), Box<dyn StdError>> {
    let workbook = read("basic")?;
    assert_eq!(workbook.macro_modules().len(), 1);
    Ok(())
}

#[test]
fn the_code_of_a_basic_module_is_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("basic")?;
    assert_eq!(
        workbook.macro_code(0).as_deref(),
        Some("Sub Main\n\tx = \"a&b\"\nREM \\\nEnd Sub\n")
    );
    Ok(())
}

#[test]
fn a_document_without_basic_has_no_code() -> Result<(), Box<dyn StdError>> {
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

/// The colors of the text and background of the cell of `ce{index}`.
fn cell_colors(workbook: &Workbook, index: u32) -> (Option<u32>, Option<u32>) {
    let pos = at(0, index - 1);
    (
        workbook.font_color_of(0, pos).map(|color| color.0),
        workbook.background_of(0, pos).map(|color| color.0),
    )
}

#[test]
fn a_font_color_alone_is_read() -> Result<(), Box<dyn StdError>> {
    assert_eq!(cell_colors(&read("colors")?, 1), (Some(0xFF_0000), None));
    Ok(())
}

#[test]
fn a_background_color_alone_is_read() -> Result<(), Box<dyn StdError>> {
    assert_eq!(cell_colors(&read("colors")?, 2), (None, Some(0x00_FF00)));
    Ok(())
}

#[test]
fn a_font_color_and_a_background_color_are_read_together() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        cell_colors(&read("colors")?, 4),
        (Some(0x00_00FF), Some(0xFF_FF00))
    );
    Ok(())
}

#[test]
fn a_style_takes_the_colors_of_its_parent() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        cell_colors(&read("colors")?, 5),
        (Some(0x00_FF00), Some(0xFF_FF00))
    );
    Ok(())
}

#[test]
fn the_automatic_color_wins_over_a_color() -> Result<(), Box<dyn StdError>> {
    assert_eq!(cell_colors(&read("colors")?, 6), (None, None));
    Ok(())
}

#[test]
fn a_transparent_background_wins_over_the_parents() -> Result<(), Box<dyn StdError>> {
    assert_eq!(cell_colors(&read("colors")?, 8), (Some(0x00_00FF), None));
    Ok(())
}

#[test]
fn an_automatic_color_and_a_transparent_background_leave_no_color() -> Result<(), Box<dyn StdError>>
{
    assert_eq!(cell_colors(&read("colors")?, 9), (None, None));
    Ok(())
}

#[test]
fn a_style_below_the_parents_takes_both_colors_of_its_own() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        cell_colors(&read("colors")?, 14),
        (Some(0x00_00FF), Some(0xFF_FF00))
    );
    Ok(())
}

#[test]
fn the_style_default_gives_its_colors_to_the_styles_that_do_not_say_theirs()
-> Result<(), Box<dyn StdError>> {
    let workbook = read("colors_of_default")?;
    assert_eq!(
        cell_colors(&workbook, 2),
        (Some(0x12_3456), Some(0x00_FF00))
    );
    Ok(())
}

#[test]
fn the_style_default_gives_its_font_color_to_a_style_with_no_color() -> Result<(), Box<dyn StdError>>
{
    assert_eq!(
        cell_colors(&read("colors_of_default")?, 3),
        (Some(0x12_3456), None)
    );
    Ok(())
}

#[test]
fn the_style_default_gives_its_background_color_to_a_style_with_no_background()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        cell_colors(&read("colors_of_default")?, 6),
        (None, Some(0x65_4321))
    );
    Ok(())
}

#[test]
fn the_style_default_gives_its_font_color_to_cells_without_a_style() -> Result<(), Box<dyn StdError>>
{
    let workbook = read("colors_of_default")?;
    assert_eq!(
        workbook.font_color_of(0, at(1, 0)).map(|color| color.0),
        Some(0x12_3456)
    );
    Ok(())
}

#[test]
fn the_default_style_of_cells_gives_no_colors() -> Result<(), Box<dyn StdError>> {
    let workbook = read("colors_of_default_style")?;
    assert_eq!(cell_colors(&workbook, 2), (None, Some(0x00_FF00)));
    Ok(())
}

#[test]
fn the_default_style_of_cells_gives_no_background_to_an_empty_cell() -> Result<(), Box<dyn StdError>>
{
    let workbook = read("colors_of_default_style")?;
    assert_eq!(workbook.background_of(0, at(1, 0)), None);
    Ok(())
}

#[test]
fn the_table_opened_on_is_the_first_shown_one() -> Result<(), Box<dyn StdError>> {
    for (name, active) in [
        ("first_hidden", 1),
        ("active_hidden", 0),
        ("active_missing", 1),
        // With every table hidden the first one is opened on, and shown.
        ("every_table_hidden", 0),
        ("every_table_hidden_without_settings", 0),
    ] {
        assert_eq!(read(name)?.active_sheet(), active, "{name}");
    }
    Ok(())
}

#[test]
fn the_tables_shown_are_the_ones_not_hidden_or_the_first_when_all_are_hidden()
-> Result<(), Box<dyn StdError>> {
    let shown = |workbook: &Workbook| -> Vec<usize> {
        workbook
            .sheets()
            .enumerate()
            .filter(|(_, sheet)| sheet.visibility() == sheetrs_core::Visibility::Visible)
            .map(|(index, _)| index)
            .collect()
    };
    for (name, visible) in [
        ("first_hidden", vec![1, 2]),
        ("active_hidden", vec![0, 2]),
        ("active_missing", vec![1, 2]),
        // With every table hidden the first one is opened on, and shown.
        ("every_table_hidden", vec![0]),
        ("every_table_hidden_without_settings", vec![0]),
    ] {
        assert_eq!(shown(&read(name)?), visible, "{name}");
    }
    Ok(())
}

/// The package of `first_hidden`, which has no `settings.xml`, written after the model opens on
/// its last table.
fn written_on_the_last_table() -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut workbook = read("first_hidden")?;
    workbook.set_active_sheet(2)?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    Ok(bytes.into_inner())
}

#[test]
fn a_package_without_settings_is_written_with_the_table_opened_on() -> Result<(), Box<dyn StdError>>
{
    let written = sheetrs_ods::read(Cursor::new(written_on_the_last_table()?))?;
    assert_eq!(written.active_sheet(), 2);
    Ok(())
}

#[test]
fn a_package_that_opens_on_its_first_shown_table_stays_without_settings()
-> Result<(), Box<dyn StdError>> {
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&read("first_hidden")?, &mut bytes)?;
    let archive = zip::ZipArchive::new(Cursor::new(bytes.into_inner()))?;
    assert!(archive.index_for_name("settings.xml").is_none());
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_office_opens_a_written_package_on_its_table() -> Result<(), Box<dyn StdError>> {
    let path = PathBuf::from(WORK).join("lint_data_written_active.ods");
    std::fs::write(&path, written_on_the_last_table()?)?;
    let dump = sheetrs_testkit::lint_data::dump(&[path])?;
    let view = dump
        .first()
        .and_then(|lines| lines.iter().find(|line| line.starts_with("view\t")))
        .ok_or("no view")?;
    assert_eq!(view, "view\tactive=2\tshown=1,2");
    Ok(())
}

#[test]
fn the_links_of_a_document_are_listed_by_address() -> Result<(), Box<dyn StdError>> {
    let workbook = read("links")?;
    let targets: Vec<&str> = workbook
        .external_links()
        .iter()
        .map(|link| link.target.as_str())
        .collect();
    assert_eq!(targets, ["file:///tmp/b.ods", "file:///tmp/a.ods"]);
    Ok(())
}

#[test]
fn a_formula_names_the_links_it_reads_by_address() -> Result<(), Box<dyn StdError>> {
    let workbook = read("links")?;
    assert_eq!(
        workbook.external_links_in(
            "of:=['file:///tmp/a.ods'#$Sheet1.A1]+['file:///tmp/b.ods'#$Sheet1.A1]+['file:///tmp/a.ods'#$Sheet1.B1]"
        ),
        [1, 0]
    );
    Ok(())
}

#[test]
fn a_text_that_looks_like_a_link_is_not_one() -> Result<(), Box<dyn StdError>> {
    let workbook = read("links")?;
    assert_eq!(
        workbook.external_links_in(r#"of:=LEN("'file:///tmp/b.ods'#")"#),
        Vec::<usize>::new()
    );
    Ok(())
}

#[test]
fn a_changed_workbook_keeps_the_styles_under_a_default_with_protection_and_colors()
-> Result<(), Box<dyn StdError>> {
    let colored = r##"<style:text-properties fo:color="#123456"/><style:table-cell-properties style:cell-protect="none" fo:background-color="#654321"/>"##;
    let styles = ("styles.xml".to_owned(), color_styles_xml("", colored));
    let package = package_with(&document(COLOR_STYLES, &color_table()), &[styles])?;
    let mut workbook = sheetrs_ods::read(package)?;
    let cells = |workbook: &Workbook| -> Vec<CellStyle> {
        (0..15)
            .flat_map(|col| {
                (0..2).map(move |row| workbook.cell_style_of(0, CellPos { row, col }).clone())
            })
            .collect()
    };
    let before = cells(&workbook);
    // A change has the content written from the model again.
    workbook.rename_sheet(0, "S2")?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    written.set_position(0);
    // `ce1` says a color and nothing of its protection, which it takes from `Default`.
    assert!(!workbook.protection_of(0, CellPos { row: 0, col: 0 }).locked);
    assert_eq!(cells(&sheetrs_ods::read(written)?), before);
    Ok(())
}

#[test]
fn the_default_style_of_a_workbook_built_in_the_model_is_written_as_default()
-> Result<(), Box<dyn StdError>> {
    let mut default = sheetrs_core::CellStyle::with_format("0.00");
    default.protection.locked = false;
    default.background = Some(sheetrs_core::Rgb(0x00FF_0000));
    let mut workbook = sheetrs_core::Workbook::new();
    workbook.set_default_cell_style(default.clone());
    workbook.sheet_builder("S1").finish();
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    written.set_position(0);
    let read = sheetrs_ods::read(written)?;
    assert_eq!(read.default_cell_style(), &default);
    Ok(())
}
