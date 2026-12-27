use std::error::Error as StdError;
use std::fmt::Write as _;
use std::fs::File;
use std::io::{Read as _, Write as _};

use sheetrs_core::{Cell, CellPos, Value};
use sheetrs_testkit::case::{Case, CellInput, CellValue, Format, Op, Read, SheetSpec};
use sheetrs_testkit::compare::Leniency;
use sheetrs_testkit::crafted::{self, Package};
use sheetrs_testkit::oracle;

mod common;
use common::{content_xml, document as document_xml, package_with};

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

/// A hand-written table: the rows XML of sheet `S1` and the range to compare.
#[derive(Clone)]
struct Crafted {
    name: String,
    rows: String,
    settings: String,
    range: &'static str,
    /// Whether the document names its namespaces with other prefixes.
    renamed: bool,
    /// Namespace declarations that the root element adds.
    declarations: &'static str,
    /// A whole `content.xml`, which replaces the one built from the rows.
    raw: Option<String>,
    /// Parts that the package holds besides `content.xml`.
    extra: Vec<(String, String)>,
}

fn entry(name: impl Into<String>, rows: impl Into<String>, range: &'static str) -> Crafted {
    Crafted {
        name: name.into(),
        rows: rows.into(),
        settings: String::new(),
        range,
        renamed: false,
        declarations: "",
        raw: None,
        extra: Vec::new(),
    }
}

/// One row of one cell, as the cell alone.
fn single(name: impl Into<String>, cell: &str) -> Crafted {
    entry(
        name,
        format!("<table:table-row>{cell}</table:table-row>"),
        "A1:D1",
    )
}

fn float(value: &str) -> String {
    format!(r#"<table:table-cell office:value-type="float" office:value="{value}"/>"#)
}

/// The `content.xml` of `entry`, with the prefixes it asks for: only the names of elements and
/// attributes change, not the namespaces they are in.
fn document(entry: &Crafted) -> String {
    if let Some(raw) = &entry.raw {
        return raw.clone();
    }
    let mut content = content_xml(&entry.rows, &entry.settings, entry.declarations);
    if entry.renamed {
        for (prefix, other) in [("table", "tbl"), ("office", "ofc"), ("text", "txt")] {
            for lead in ["<", "</", " "] {
                content = content.replace(&format!("{lead}{prefix}:"), &format!("{lead}{other}:"));
            }
            content = content.replace(&format!("xmlns:{prefix}="), &format!("xmlns:{other}="));
        }
    }
    content
}

fn assert_reads_as_the_oracle(group: &str, entries: &[Crafted]) -> Result<(), Box<dyn StdError>> {
    let mut packages = Vec::new();
    for entry in entries {
        packages.push(Package {
            name: entry.name.clone(),
            bytes: package_with(&document(entry), &entry.extra)?.into_inner(),
            sheet: "S1".to_owned(),
            range: entry.range.to_owned(),
        });
    }
    crafted::assert_reads_as_the_oracle(
        DIR,
        group,
        "ods",
        None,
        &packages,
        |path| Ok(sheetrs_ods::read(File::open(path)?)?),
        // The documents cache the number 5 in their formula cells and nothing calculates it: a 5 that
        // the oracle holds in a formula cell is one it kept, and the reader keeps it too.
        |expected: &CellValue, _: Option<&Cell>| match expected {
            CellValue::Number {
                v,
                formula: Some(_),
            } if v.to_bits() == 5.0_f64.to_bits() => Leniency::Kept,
            _ => Leniency::Strict,
        },
    )
}

const FLOATS: &[&str] = &[
    "abc",
    " 1 ",
    "1e3",
    "0x1",
    "inf",
    "NaN",
    "",
    "+1",
    ".5",
    "1,5",
    "1.",
    "-0",
    "-",
    "1e999",
    "-1e999",
    "١",
    "1 2",
    "0.1e1x",
    "\t2",
    "\n3",
    "\r4",
    "0.1",
    "1e-999",
    "1E5",
    "1e+2",
    "9007199254740993",
    "0.30000000000000004",
    "123456789012345678901234567890",
    ".",
    "+.5",
    "-.5e1",
    "5e",
    "5e+",
];

const BOOLEANS: &[&str] = &[
    "true", "TRUE", "True", "false", "0", "1", "yes", "", " true", "2", "-1", "t", "1.5", "0.0",
    "-0", "true ", "inf", "1e0",
];

const DATES: &[&str] = &[
    "2020-01-02",
    "2020-01-02Z",
    "2020-01-02+01:00",
    "2020-1-2",
    " 2020-01-02",
    "2020-01-02T25:00:00",
    "-0001-01-01",
    "12020-01-02",
    "2020-01-02T12:00",
    "2020-01-02T12:00:00.5",
    "",
    "2020-13-01",
    "2020-02-30",
    "abc",
    "2020-01-02T12:00:00Z",
    "2020-01-02 12:00:00",
    "1899-12-30",
    "1900-01-01",
    "1900-02-28",
    "1900-03-01",
    "0001-01-01",
    "9999-12-31",
    "2020-01-02T12:00:00+05:30",
    "2020-01-02T12:00:00-05:30",
    "2020-01-02T00:00:00.123456789",
    "2020-01-02T23:59:59.999",
    "2020-01-02T24:00:00",
    "2020-01-02T12:60:00",
    "2020-01-02T12:00:60",
    "2020-01-02T12:00:00+14:00",
    "2020-01-02T12:00:00+15:00",
    "2020-01-02+24:00",
    "0000-01-01",
    "-0000-01-01",
    "+2020-01-02",
    "2020-01-02 ",
    "2020-01-02T",
    "2020-01-02t12:00:00",
    "32768-01-01",
    "-32768-01-01",
    "2020-00-01",
    "2020-01-00",
    "2020-1-02",
    "20-01-02",
    "2020-01-02T1:00:00",
    "1582-10-10",
    "1582-10-04",
    "1900-02-29",
    "4712-01-01",
    "-0004-12-31",
    "-0005-01-01",
    "-0400-12-31",
    "-2020-01-02",
    "-4712-01-01",
    "-0100-03-01",
    "-0002-03-01",
    "2020-01-02T12:00:00.0000000001",
    "2020-01-02T12:00:00,5",
    "2020-01-02T12:00:00.",
];

const TIMES: &[&str] = &[
    "PT1H",
    "PT1H30M",
    "P1DT1H",
    "PT-1H",
    "-PT1H",
    "PT1.5S",
    "PT36H",
    "1:00",
    "",
    "PT0S",
    "P1D",
    "PT1M1S",
    "PT1H1H",
    "pt1h",
    "PT 1H",
    "PT0.0001S",
    "P1Y",
    "P1M",
    "P1Y1M",
    "PT1H1M1S",
    "P0D",
    "PT",
    "P",
    "PT1S",
    "PT0.5S",
    "P1DT0H",
    "PT60M",
    "PT1M60S",
    "PT24H",
    "PT1H.5S",
    "PT.5S",
    "PT1,5S",
    "-P1D",
    "+PT1H",
    "PT-0S",
    "PT1H-1M",
    "PT1.S",
    "PT100000H",
    "P100000D",
    "PT1H2H",
    "PT2H1H",
    "PT1S1M",
    "P1DT",
    "PT1.5H",
    "PT1.5M",
    "P1.5D",
    "-PT0S",
    "PT0.00000001S",
    "p1dt1h",
    "PT1h1m1s",
    "PT99999999999H",
];

const TYPES: &[&str] = &[
    "void",
    "foo",
    "FLOAT",
    " float",
    "currency",
    "percentage",
    "float",
    "string",
    "boolean",
    "date",
    "time",
    "",
];

fn scalar_entries() -> Vec<Crafted> {
    let mut entries = Vec::new();
    for value in FLOATS {
        entries.push(single(
            format!("float[{value}]"),
            &format!(r#"<table:table-cell office:value-type="float" office:value="{value}"/>"#),
        ));
    }
    entries.push(single(
        "float_no_value",
        r#"<table:table-cell office:value-type="float"/>"#,
    ));
    entries.push(single(
        "float_text_only",
        r#"<table:table-cell office:value-type="float"><text:p>7</text:p></table:table-cell>"#,
    ));
    entries.push(single(
        "percentage",
        r#"<table:table-cell office:value-type="percentage" office:value="0.25"/>"#,
    ));
    entries.push(single(
        "currency",
        r#"<table:table-cell office:value-type="currency" office:value="3" office:currency="USD"/>"#,
    ));
    for value in BOOLEANS {
        entries.push(single(
            format!("boolean[{value}]"),
            &format!(
                r#"<table:table-cell office:value-type="boolean" office:boolean-value="{value}"/>"#
            ),
        ));
    }
    entries.push(single(
        "boolean_none",
        r#"<table:table-cell office:value-type="boolean"/>"#,
    ));
    entries
}

/// Date and time cells.
fn date_entries() -> Vec<Crafted> {
    let mut entries = Vec::new();
    for value in DATES {
        entries.push(single(
            format!("date[{value}]"),
            &format!(r#"<table:table-cell office:value-type="date" office:date-value="{value}"/>"#),
        ));
    }
    entries.push(single(
        "date_with_value",
        r#"<table:table-cell office:value-type="date" office:value="3"/>"#,
    ));
    for value in TIMES {
        entries.push(single(
            format!("time[{value}]"),
            &format!(r#"<table:table-cell office:value-type="time" office:time-value="{value}"/>"#),
        ));
    }
    entries
}

/// Cells whose type attributes disagree or are not types.
fn typing_entries() -> Vec<Crafted> {
    let mut entries = Vec::new();
    for kind in TYPES {
        entries.push(single(
            format!("type[{kind}]"),
            &format!(
                r#"<table:table-cell office:value-type="{kind}" office:value="1"><text:p>t</text:p></table:table-cell>"#
            ),
        ));
    }
    for (name, cell) in [
        (
            "calcext_string_over_float",
            r#"<table:table-cell office:value-type="float" office:value="3" calcext:value-type="string"><text:p>t</text:p></table:table-cell>"#,
        ),
        (
            "calcext_float_over_string",
            r#"<table:table-cell office:value-type="string" calcext:value-type="float" office:value="4"><text:p>t</text:p></table:table-cell>"#,
        ),
        (
            "calcext_error_over_float",
            r#"<table:table-cell office:value-type="float" office:value="3" calcext:value-type="error"/>"#,
        ),
        (
            "calcext_error_string",
            r#"<table:table-cell office:value-type="string" calcext:value-type="error"><text:p>#DIV/0!</text:p></table:table-cell>"#,
        ),
        (
            "calcext_boolean",
            r#"<table:table-cell office:value-type="string" calcext:value-type="boolean"><text:p>t</text:p></table:table-cell>"#,
        ),
        (
            "calcext_same",
            r#"<table:table-cell office:value-type="float" office:value="3" calcext:value-type="float"/>"#,
        ),
        (
            "calcext_unknown",
            r#"<table:table-cell office:value-type="float" office:value="3" calcext:value-type="foo"/>"#,
        ),
        (
            "calcext_empty",
            r#"<table:table-cell office:value-type="float" office:value="3" calcext:value-type=""/>"#,
        ),
        (
            "value_on_string",
            r#"<table:table-cell office:value-type="string" office:value="3"><text:p>t</text:p></table:table-cell>"#,
        ),
        (
            "string_value_on_float",
            r#"<table:table-cell office:value-type="float" office:string-value="s" office:value="3"/>"#,
        ),
    ] {
        entries.push(single(name, cell));
    }
    entries
}

const STRINGS: &[(&str, &str)] = &[
    (
        "attribute_over_paragraph",
        r#"<table:table-cell office:value-type="string" office:string-value="a"><text:p>b</text:p></table:table-cell>"#,
    ),
    (
        "two_paragraphs",
        r#"<table:table-cell office:value-type="string"><text:p>hi</text:p><text:p>there</text:p></table:table-cell>"#,
    ),
    (
        "spaces_tabs_breaks",
        r#"<table:table-cell office:value-type="string"><text:p>a<text:s text:c="3"/>b<text:tab/>c<text:line-break/>d</text:p></table:table-cell>"#,
    ),
    (
        "no_content",
        r#"<table:table-cell office:value-type="string"/>"#,
    ),
    (
        "empty_attribute_uses_paragraph",
        r#"<table:table-cell office:value-type="string" office:string-value=""><text:p>x</text:p></table:table-cell>"#,
    ),
    (
        "empty_paragraph",
        r#"<table:table-cell office:value-type="string"><text:p/></table:table-cell>"#,
    ),
    (
        "two_empty_paragraphs",
        r#"<table:table-cell office:value-type="string"><text:p/><text:p/></table:table-cell>"#,
    ),
    (
        "padded",
        r#"<table:table-cell office:value-type="string"><text:p>  a  </text:p></table:table-cell>"#,
    ),
    (
        "span_and_link",
        r#"<table:table-cell office:value-type="string"><text:p>a<text:span>b</text:span><text:a xlink:href="x">c</text:a></text:p></table:table-cell>"#,
    ),
    (
        "heading_ignored",
        r#"<table:table-cell office:value-type="string"><text:h>head</text:h><text:p>x</text:p></table:table-cell>"#,
    ),
    (
        "list_ignored",
        r#"<table:table-cell office:value-type="string"><text:list><text:list-item><text:p>i</text:p></text:list-item></text:list></table:table-cell>"#,
    ),
    (
        "space_default_count",
        r#"<table:table-cell office:value-type="string"><text:p>a<text:s/>b</text:p></table:table-cell>"#,
    ),
    (
        "space_zero_count",
        r#"<table:table-cell office:value-type="string"><text:p>a<text:s text:c="0"/>b</text:p></table:table-cell>"#,
    ),
    (
        "space_bad_count",
        r#"<table:table-cell office:value-type="string"><text:p>a<text:s text:c="x"/>b</text:p></table:table-cell>"#,
    ),
    (
        "space_negative_count",
        r#"<table:table-cell office:value-type="string"><text:p>a<text:s text:c="-2"/>b</text:p></table:table-cell>"#,
    ),
    (
        "space_prefix_count",
        r#"<table:table-cell office:value-type="string"><text:p>a<text:s text:c="2x"/>b</text:p></table:table-cell>"#,
    ),
    (
        "carriage_return_line_feed",
        "<table:table-cell office:value-type=\"string\"><text:p>a\r\nb</text:p></table:table-cell>",
    ),
    (
        "lone_carriage_return",
        "<table:table-cell office:value-type=\"string\"><text:p>a\rb</text:p></table:table-cell>",
    ),
    (
        "line_feed_carriage_return",
        "<table:table-cell office:value-type=\"string\"><text:p>a\n\rb</text:p></table:table-cell>",
    ),
    (
        "literal_line_feed_and_tab",
        "<table:table-cell office:value-type=\"string\"><text:p>a\nb\tc</text:p></table:table-cell>",
    ),
    (
        "entities",
        r#"<table:table-cell office:value-type="string"><text:p>a&amp;b&lt;&#65;</text:p></table:table-cell>"#,
    ),
    (
        "annotation_ignored",
        r#"<table:table-cell office:value-type="string"><office:annotation><text:p>note</text:p></office:annotation><text:p>x</text:p></table:table-cell>"#,
    ),
    (
        "space_run",
        r#"<table:table-cell office:value-type="string"><text:p>a     b</text:p></table:table-cell>"#,
    ),
    (
        "without_type",
        r"<table:table-cell><text:p>abc</text:p></table:table-cell>",
    ),
    (
        "without_type_empty_paragraph",
        r"<table:table-cell><text:p/></table:table-cell>",
    ),
    (
        "without_type_blank_paragraph",
        r"<table:table-cell><text:p> </text:p></table:table-cell>",
    ),
    (
        "nested_paragraph_markup",
        r#"<table:table-cell office:value-type="string"><text:p><text:span><text:span>deep</text:span></text:span></text:p></table:table-cell>"#,
    ),
    (
        "note_in_paragraph",
        r#"<table:table-cell office:value-type="string"><text:p>a<text:note><text:note-body><text:p>n</text:p></text:note-body></text:note>b</text:p></table:table-cell>"#,
    ),
    (
        "cdata",
        r#"<table:table-cell office:value-type="string"><text:p><![CDATA[x<y]]></text:p></table:table-cell>"#,
    ),
    (
        "non_breaking_space",
        "<table:table-cell office:value-type=\"string\"><text:p>a\u{a0}b</text:p></table:table-cell>",
    ),
    (
        "paragraph_after_other_element",
        r#"<table:table-cell office:value-type="string"><text:soft-page-break/><text:p>x</text:p></table:table-cell>"#,
    ),
    (
        "nested_span",
        r#"<table:table-cell office:value-type="string"><text:p><text:span>b<text:span>c</text:span>d</text:span></text:p></table:table-cell>"#,
    ),
    (
        "span_tab_dropped",
        r#"<table:table-cell office:value-type="string"><text:p><text:span>a<text:tab/>b</text:span></text:p></table:table-cell>"#,
    ),
    (
        "span_line_break_dropped",
        r#"<table:table-cell office:value-type="string"><text:p><text:span>a<text:line-break/>b</text:span></text:p></table:table-cell>"#,
    ),
    (
        "link_in_span",
        r#"<table:table-cell office:value-type="string"><text:p><text:span><text:a xlink:href="x">q</text:a></text:span></text:p></table:table-cell>"#,
    ),
    (
        "span_in_link_only",
        r#"<table:table-cell office:value-type="string"><text:p><text:a xlink:href="x"><text:span>q</text:span></text:a></text:p></table:table-cell>"#,
    ),
    (
        "link_text_span_text",
        r#"<table:table-cell office:value-type="string"><text:p><text:a xlink:href="x">x<text:span>q</text:span>y</text:a></text:p></table:table-cell>"#,
    ),
    (
        "unknown_element_transparent",
        r#"<table:table-cell office:value-type="string"><text:p>a<text:foo>x<text:tab/>y</text:foo>b</text:p></table:table-cell>"#,
    ),
    (
        "span_in_unknown",
        r#"<table:table-cell office:value-type="string"><text:p><text:foo>a<text:span>q</text:span>b</text:foo></text:p></table:table-cell>"#,
    ),
    (
        "ruby_text_dropped",
        r#"<table:table-cell office:value-type="string"><text:p><text:ruby><text:ruby-base>base</text:ruby-base><text:ruby-text>top</text:ruby-text></text:ruby></text:p></table:table-cell>"#,
    ),
    (
        "tab_after_span",
        r#"<table:table-cell office:value-type="string"><text:p><text:span>a</text:span><text:tab/>b</text:p></table:table-cell>"#,
    ),
    (
        "paragraph_inside_nested_cell",
        r#"<table:table-cell office:value-type="string"><table:table-cell><text:p>no</text:p></table:table-cell><text:p>x</text:p></table:table-cell>"#,
    ),
];

fn string_entries() -> Vec<Crafted> {
    STRINGS
        .iter()
        .map(|(name, cell)| single(*name, cell))
        .collect()
}

/// Repeat counts of cells and rows, spelled in many ways.
fn repeat_entries() -> Vec<Crafted> {
    let mut entries = Vec::new();
    let row = |cells: &str| format!("<table:table-row>{cells}</table:table-row>");
    let at = |name: &str, rows: String| entry(name, rows, "A1:D4");
    for repeat in [
        "0",
        "-1",
        "x",
        "",
        "2",
        "3",
        "5x",
        " 5",
        "+5",
        "0x5",
        "5.0",
        "1e1",
        "2147483647",
        "2147483648",
    ] {
        entries.push(at(
            &format!("columns_repeated[{repeat}]"),
            row(&format!(
                r#"<table:table-cell office:value-type="float" office:value="2" table:number-columns-repeated="{repeat}"/>{}"#,
                float("3")
            )),
        ));
        entries.push(at(
            &format!("empty_columns_repeated[{repeat}]"),
            row(&format!(
                r#"<table:table-cell table:number-columns-repeated="{repeat}"/>{}"#,
                float("3")
            )),
        ));
        entries.push(at(
            &format!("rows_repeated[{repeat}]"),
            format!(
                r#"<table:table-row table:number-rows-repeated="{repeat}">{}</table:table-row>{}"#,
                float("1"),
                row(&float("2"))
            ),
        ));
        entries.push(at(
            &format!("empty_rows_repeated[{repeat}]"),
            format!(
                r#"<table:table-row table:number-rows-repeated="{repeat}"><table:table-cell/></table:table-row>{}"#,
                row(&float("2"))
            ),
        ));
    }
    entries
}

fn layout_entries() -> Vec<Crafted> {
    let mut entries = Vec::new();
    let row = |cells: &str| format!("<table:table-row>{cells}</table:table-row>");
    let at = |name: &str, rows: String| entry(name, rows, "A1:D4");
    entries.push(at(
        "covered_value_kept",
        row(r#"<table:table-cell office:value-type="float" office:value="1" table:number-columns-spanned="2"/><table:covered-table-cell office:value-type="float" office:value="9"/>"#),
    ));
    entries.push(at(
        "text_cell_repeated",
        row(r#"<table:table-cell office:value-type="string" table:number-columns-repeated="2"><text:p>t</text:p></table:table-cell>"#),
    ));
    entries.push(at(
        "covered_cell_repeated",
        row(&format!(
            r#"<table:covered-table-cell table:number-columns-repeated="2"/>{}"#,
            float("1")
        )),
    ));
    entries.push(at(
        "style_only_cell_advances",
        row(&format!(
            r#"<table:table-cell table:style-name="ce1"/>{}"#,
            float("1")
        )),
    ));
    for (name, wrapper) in [
        ("row_group", "table-row-group"),
        ("header_rows", "table-header-rows"),
        ("table_rows", "table-rows"),
    ] {
        entries.push(at(
            name,
            format!(
                "<table:{wrapper}>{}</table:{wrapper}>{}",
                row(&float("1")),
                row(&float("2"))
            ),
        ));
    }
    entries.push(at(
        "nested_row_groups",
        format!(
            "<table:table-row-group><table:table-row-group>{}</table:table-row-group></table:table-row-group>{}",
            row(&float("1")),
            row(&float("2"))
        ),
    ));
    entries.push(at(
        "header_rows_in_group",
        format!(
            "<table:table-row-group><table:table-header-rows>{}</table:table-header-rows></table:table-row-group>{}",
            row(&float("1")),
            row(&float("2"))
        ),
    ));
    entries
}

/// Elements that are ignored inside rows and cells, and those that change nothing.
fn ignored_structure_entries() -> Vec<Crafted> {
    let mut entries = Vec::new();
    let row = |cells: &str| format!("<table:table-row>{cells}</table:table-row>");
    let rows_of = |rows: &[String]| rows.concat();
    let at = |name: &str, rows: String| entry(name, rows, "A1:D4");
    entries.push(at(
        "row_in_row_ignored",
        rows_of(&[
            format!("<table:table-row>{}</table:table-row>", row(&float("1"))),
            row(&float("2")),
        ]),
    ));
    entries.push(at(
        "cell_in_cell_ignored",
        row(&format!(
            r#"<table:table-cell office:value-type="float" office:value="1"><table:table-cell office:value-type="float" office:value="5"/></table:table-cell>{}"#,
            float("2")
        )),
    ));
    entries.push(at(
        "columns_and_shapes_ignored",
        format!(
            r#"<table:table-column table:number-columns-repeated="3"/><table:shapes/>{}"#,
            row(&float("1"))
        ),
    ));
    entries.push(at(
        "row_with_style_only",
        format!(
            r#"<table:table-row table:style-name="ro1"><table:table-cell/></table:table-row>{}"#,
            row(&float("1"))
        ),
    ));
    entries.push(at(
        "collapsed_row",
        format!(
            r#"<table:table-row table:visibility="collapse">{}</table:table-row>"#,
            float("1")
        ),
    ));
    entries.push(at(
        "self_closing_row_repeated",
        format!(
            r#"<table:table-row table:number-rows-repeated="2"/>{}"#,
            row(&float("1"))
        ),
    ));
    entries.push(at(
        "later_table_leaves_the_first_alone",
        format!(
            r#"{}</table:table><table:table table:name="T2">{}"#,
            row(&float("1")),
            row(&float("2"))
        ),
    ));
    entries
}

fn formula_cell(formula: &str, rest: &str) -> String {
    format!(r#"<table:table-cell table:formula="{formula}" {rest}/>"#)
}

const FORMULAS: &[(&str, &str, &str)] = &[
    (
        "cached_number",
        "of:=1+1",
        r#"office:value-type="float" office:value="5""#,
    ),
    (
        "cached_zero",
        "of:=1+1",
        r#"office:value-type="float" office:value="0""#,
    ),
    ("cached_without_type", "of:=1+1", r#"office:value="5""#),
    ("no_cache", "of:=1+1", ""),
    (
        "plain_equals",
        "=1+1",
        r#"office:value-type="float" office:value="5""#,
    ),
    ("empty_formula", "of:=", ""),
    (
        "string_attribute_kept",
        "of:=&quot;x&quot;",
        r#"office:value-type="string" office:string-value="q""#,
    ),
    (
        "string_attribute_over_number_formula",
        "of:=1+1",
        r#"office:value-type="string" office:string-value="q""#,
    ),
    (
        "string_attribute_empty",
        "of:=&quot;x&quot;",
        r#"office:value-type="string" office:string-value="""#,
    ),
    (
        "boolean_cached",
        "of:=TRUE()",
        r#"office:value-type="boolean" office:boolean-value="false""#,
    ),
    (
        "date_cached",
        "of:=DATE(2020;1;2)",
        r#"office:value-type="date" office:date-value="2000-01-01""#,
    ),
    (
        "error_cached",
        "of:=1/0",
        r#"office:value-type="string" office:string-value="" calcext:value-type="error""#,
    ),
    (
        "volatile",
        "of:=NOW()",
        r#"office:value-type="float" office:value="5""#,
    ),
    (
        "old_namespace",
        "oooc:=1+1",
        r#"office:value-type="float" office:value="5""#,
    ),
    (
        "unknown_namespace",
        "foo:=1+1",
        r#"office:value-type="float" office:value="5""#,
    ),
    (
        "invalid_text",
        "of:=1+",
        r#"office:value-type="float" office:value="5""#,
    ),
    (
        "self_reference",
        "of:=[.A1]",
        r#"office:value-type="float" office:value="5""#,
    ),
    (
        "repeat_ignored",
        "of:=1+1",
        r#"table:number-columns-repeated="3""#,
    ),
    (
        "styled_number",
        "of:=1+1",
        r#"table:style-name="ce1" office:value-type="float" office:value="5""#,
    ),
    (
        "styled_zero",
        "of:=1+1",
        r#"table:style-name="ce1" office:value-type="float" office:value="0""#,
    ),
    (
        "styled_percentage",
        "of:=1+1",
        r#"table:style-name="ce1" office:value-type="percentage" office:value="5""#,
    ),
    (
        "styled_currency",
        "of:=1+1",
        r#"table:style-name="ce1" office:value-type="currency" office:value="5""#,
    ),
    (
        "styled_unknown_style",
        "of:=1+1",
        r#"table:style-name="missing" office:value-type="float" office:value="5""#,
    ),
    (
        "styled_boolean",
        "of:=TRUE()",
        r#"table:style-name="ce1" office:value-type="boolean" office:boolean-value="false""#,
    ),
    (
        "styled_self_reference",
        "of:=[.A1]",
        r#"table:style-name="ce1" office:value-type="float" office:value="5""#,
    ),
    (
        "styled_old_namespace",
        "oooc:=1+1",
        r#"table:style-name="ce1" office:value-type="float" office:value="5""#,
    ),
    (
        "styled_unknown_namespace",
        "foo:=1+1",
        r#"table:style-name="ce1" office:value-type="float" office:value="5""#,
    ),
    (
        "styled_invalid_text",
        "of:=1+",
        r#"table:style-name="ce1" office:value-type="float" office:value="5""#,
    ),
    (
        "styled_plain_equals",
        "=1+1",
        r#"table:style-name="ce1" office:value-type="float" office:value="5""#,
    ),
];

/// The namespaces that the documents of `COMPILED` declare besides the ones every document has:
/// `oooc` and `msoxl` by their own namespaces of grammars, `ff` by the one of `of`, and `bar` by
/// one that names no grammar.
const GRAMMAR_NAMESPACES: &str = r#"xmlns:oooc="http://openoffice.org/2004/calc" xmlns:msoxl="http://schemas.microsoft.com/office/excel/formula" xmlns:ff="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:bar="urn:example:other""#;

/// Formulas of cells with a style of their own that cache the number 5: the oracle keeps that 5
/// when the text compiles, and calculates the cell again or gives an error when it does not.
const COMPILED: &[&str] = &[
    "of:=1+1",
    "=1+1",
    "1+1",
    "of:1+1",
    "of: =1+1",
    "of:= 1+1",
    "of:==1+1",
    "==1+1",
    "oooc:=1+1",
    "msoxl:=1+1",
    "foo:=1+1",
    "foo:1+1",
    "OF:=1+1",
    " of:=1+1",
    "of :=1+1",
    "of::=1+1",
    ":=1+1",
    "of:=",
    "of:",
    "of:=1+",
    "=1+",
    "1+",
    "of:=1+1)",
    "of:=(1+1",
    "of:=(1+1))",
    "of:=1 2",
    "of:=1;2",
    "of:=*2",
    "of:=1**2",
    "of:=-",
    "of:=1+*2",
    "of:=1&",
    "of:=1<=",
    "of:=--1",
    "of:=1%%",
    "of:=1e",
    "of:=1e)",
    "of:=1e+",
    "of:=1e+1",
    "of:=1.2.3",
    "of:=1,2",
    "of:=\"abc",
    "of:=\"a\"b\"",
    "of:='a'.A1",
    "of:=[.A1",
    "of:=[.A1]]",
    "of:=#N/A",
    "of:=ABC",
    "of:=A1:B2",
    "of:=.A1",
    "of:={1;2}",
    "of:={1;2",
    "of:={",
    "of:=(1;2)",
    "of:=()",
    "of:=(1;)",
    "of:=SUM(",
    "of:=SUM(1;2",
    "of:=SUM(1;",
    "of:=SUM(;)",
    "of:=SUM(1;;2)",
    "of:=SUM(1,2)",
    "of:=SUM (1)",
    "of:=NOSUCH(1)",
    "of:=NOSUCH()",
    "of:=sum(1)",
    "of:=sin()",
    "of:=SIN()",
    "of:=SIN(1;2)",
    "of:=SIN(1;)",
    "of:=ABS(1,2)",
    "of:=ABS(1;2)",
    "of:=PI(1)",
    "of:=TRUE(1)",
    "of:=ROUND(1)",
    "of:=IF(1)",
    "of:=IF(1;2;)",
    "of:=IF(1;2;3;4)",
    "of:=IF()",
    "of:=CONCATENATE()",
    "of:=CHOOSE(1;2)",
    "of:=COM.MICROSOFT.LET(1)",
    "of:=COM.MICROSOFT.RANDARRAY(1;1;1;1;1;1)",
    "of:=SIN(+)",
    "of:=SUM(+)",
    "of:=SUM(-",
];

/// Formulas whose prefix depends on the namespaces that the document declares.
const DECLARED: &[&str] = &[
    "oooc:=1+1",
    "msoxl:=1+1",
    "ff:=1+1",
    "bar:=1+1",
    "foo:=1+1",
    "ff:=1+",
    "oooc:=1+",
    "msoxl:=SUM(1;2)",
    "oooc:=ABS()",
    "ff:1+1",
    "bar:1+1",
    "oooc:==1+1",
];

fn compiled_entries() -> Vec<Crafted> {
    let escaped = |text: &str| {
        text.replace('&', "&amp;")
            .replace('"', "&quot;")
            .replace('<', "&lt;")
            .replace('>', "&gt;")
    };
    let cell = |formula: &str| {
        formula_cell(
            &escaped(formula),
            r#"table:style-name="ce1" office:value-type="float" office:value="5""#,
        )
    };
    let mut entries = Vec::new();
    for (formulas, declarations, group) in [
        (COMPILED, "", "alone"),
        (COMPILED, GRAMMAR_NAMESPACES, "with the grammars"),
        (DECLARED, GRAMMAR_NAMESPACES, "declared"),
    ] {
        for formula in formulas {
            let mut found = single(format!("{group} {formula}"), &cell(formula));
            found.declarations = declarations;
            entries.push(found);
        }
    }
    entries
}

fn formula_entries() -> Vec<Crafted> {
    let mut entries: Vec<Crafted> = FORMULAS
        .iter()
        .map(|(name, formula, rest)| single(*name, &formula_cell(formula, rest)))
        .collect();
    entries.extend(compiled_entries());
    entries.push(entry(
        "reference",
        format!(
            "<table:table-row>{}{}</table:table-row>",
            formula_cell(
                "of:=[.B1]*2",
                r#"office:value-type="float" office:value="100""#
            ),
            float("3")
        ),
        "A1:D1",
    ));
    entries.push(entry(
        "repeat_ignored_then_cell",
        format!(
            "<table:table-row>{}{}</table:table-row>",
            formula_cell("of:=1+1", r#"table:number-columns-repeated="2""#),
            float("7")
        ),
        "A1:D1",
    ));
    entries.push(entry(
        "covered_formula",
        "<table:table-row><table:table-cell/><table:covered-table-cell table:formula=\"of:=1+1\"/></table:table-row>",
        "A1:D1",
    ));
    entries
}

fn table_style(name: &str, family: &str, display: &str) -> String {
    format!(
        r#"<style:style style:name="{name}" style:family="{family}"><style:table-properties table:display="{display}"/></style:style>"#
    )
}

/// Documents of three tables, `S1` to `S3`, whose styles hide some of them.
fn visibility_entries() -> Vec<Crafted> {
    let cell = |number: u32| {
        format!(
            r#"<table:table-row><table:table-cell office:value-type="float" office:value="{number}"/></table:table-row>"#
        )
    };
    let tables = |attributes: [&str; 3]| -> String {
        let mut tables = String::new();
        for (number, attribute) in (1_u32..).zip(attributes) {
            let table = format!(
                r#"<table:table table:name="S{number}" {attribute}>{}</table:table>"#,
                cell(number)
            );
            tables.push_str(&table);
        }
        tables
    };
    let hidden = table_style("hid", "table", "false");
    let shown = table_style("vis", "table", "true");
    let mut documents = vec![
        (
            "second_hidden",
            hidden.clone(),
            tables(["", r#"table:style-name="hid""#, ""]),
        ),
        (
            "first_hidden",
            hidden.clone(),
            tables([r#"table:style-name="hid""#, "", ""]),
        ),
        (
            "last_hidden",
            hidden.clone(),
            tables(["", "", r#"table:style-name="hid""#]),
        ),
        (
            "all_but_first_hidden",
            hidden.clone(),
            tables(["", r#"table:style-name="hid""#, r#"table:style-name="hid""#]),
        ),
        (
            "shown_style",
            shown.clone(),
            tables(["", r#"table:style-name="vis""#, ""]),
        ),
        (
            "missing_style",
            hidden.clone(),
            tables(["", r#"table:style-name="nothing""#, ""]),
        ),
        (
            "cell_style_family",
            table_style("hid", "table-cell", "false"),
            tables(["", r#"table:style-name="hid""#, ""]),
        ),
        (
            "display_on_the_table",
            String::new(),
            tables(["", r#"table:display="false""#, ""]),
        ),
        (
            "display_false_in_other_case",
            table_style("hid", "table", "False"),
            tables(["", r#"table:style-name="hid""#, ""]),
        ),
        (
            "display_zero",
            table_style("hid", "table", "0"),
            tables(["", r#"table:style-name="hid""#, ""]),
        ),
        (
            "display_with_space",
            table_style("hid", "table", "false "),
            tables(["", r#"table:style-name="hid""#, ""]),
        ),
        (
            "display_empty",
            table_style("hid", "table", ""),
            tables(["", r#"table:style-name="hid""#, ""]),
        ),
        (
            "two_styles_same_name",
            format!("{shown}{hidden}").replace(r#"style:name="vis""#, r#"style:name="hid""#),
            tables(["", r#"table:style-name="hid""#, ""]),
        ),
    ];
    documents
        .drain(..)
        .map(|(name, styles, body)| Crafted {
            raw: Some(document_xml(&styles, &body)),
            ..entry(name, "", "A1:A1")
        })
        .collect()
}

/// Formulas that refer to other documents, or only look as if they did.
fn external_link_entries() -> Vec<Crafted> {
    let cell = |formula: &str| {
        format!(
            r#"<table:table-row><table:table-cell table:formula="{formula}" office:value-type="float" office:value="42"/></table:table-row>"#
        )
    };
    let formulas = [
        ("none", "of:=1+1"),
        ("absolute", "of:=['file:///tmp/other.ods'#$Sheet1.A1]"),
        ("relative", "of:=['other.ods'#$Sheet1.A1]"),
        ("range", "of:=SUM(['file:///tmp/r.ods'#$Sheet1.A1:.B2])"),
        ("http", "of:=['https://example.com/x.ods'#$Sheet1.A1]"),
        ("plain_equals", "='file:///tmp/p.ods'#$Sheet1.A1"),
        ("old_namespace", "oooc:=['file:///tmp/o.ods'#$Sheet1.A1]"),
        (
            "two_documents",
            "of:=['file:///tmp/a.ods'#$Sheet1.A1]+['file:///tmp/b.ods'#$Sheet1.A1]",
        ),
        (
            "the_same_twice",
            "of:=['file:///tmp/a.ods'#$Sheet1.A1]+['file:///tmp/a.ods'#$Sheet1.B1]",
        ),
        (
            "quote_in_a_name",
            "of:=['file:///tmp/it''s.ods'#$Sheet1.A1]",
        ),
        ("in_a_text", "of:=&quot;'file:///tmp/t.ods'#&quot;"),
        ("sheet_name_with_quotes", "of:=[$'Sheet 1'.A1]"),
        ("quoted_without_hash", "of:=['file:///tmp/n.ods'.A1]"),
        (
            "after_a_text",
            "of:=&quot;x&quot;&amp;['file:///tmp/m.ods'#$Sheet1.A1]",
        ),
        ("empty_address", "of:=['' #$Sheet1.A1]"),
        ("empty_name", "of:=[''#$Sheet1.A1]"),
        ("space_before_hash", "of:=['file:///tmp/s.ods' #$Sheet1.A1]"),
        (
            "in_a_function",
            "of:=IF(1;['file:///tmp/f.ods'#$Sheet1.A1];0)",
        ),
    ];
    let mut entries: Vec<Crafted> = formulas
        .iter()
        .map(|(name, formula)| entry(*name, cell(formula), "A1:A1"))
        .collect();
    entries.push(entry(
        "in_a_covered_cell",
        r#"<table:table-row><table:table-cell/><table:covered-table-cell table:formula="of:=['file:///tmp/c.ods'#$Sheet1.A1]"/></table:table-row>"#,
        "A1:B1",
    ));
    entries.push(entry(
        "in_an_array_formula",
        r#"<table:table-row><table:table-cell table:formula="of:=['file:///tmp/m.ods'#$Sheet1.A1]" table:number-matrix-columns-spanned="2" table:number-matrix-rows-spanned="1"/></table:table-row>"#,
        "A1:B1",
    ));
    entries
}

const LIBRARIES_HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8"?><library:libraries xmlns:library="http://openoffice.org/2000/library" xmlns:xlink="http://www.w3.org/1999/xlink">"#;

fn libraries(names: &[&str]) -> (String, String) {
    let mut text = String::from(LIBRARIES_HEAD);
    for name in names {
        write!(
            text,
            r#"<library:library library:name="{name}" library:link="false"/>"#
        )
        .ok();
    }
    text.push_str("</library:libraries>");
    ("Basic/script-lc.xml".to_owned(), text)
}

fn library(name: &str, modules: &[&str]) -> (String, String) {
    let mut text = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><library:library xmlns:library="http://openoffice.org/2000/library" library:name="{name}" library:readonly="false" library:passwordprotected="false">"#
    );
    for module in modules {
        write!(text, r#"<library:element library:name="{module}"/>"#).ok();
    }
    text.push_str("</library:library>");
    (format!("Basic/{name}/script-lb.xml"), text)
}

fn module(library: &str, name: &str) -> (String, String) {
    (
        format!("Basic/{library}/{name}.xml"),
        format!(
            r#"<?xml version="1.0" encoding="UTF-8"?><script:module xmlns:script="http://openoffice.org/2000/script" script:name="{name}" script:language="StarBasic">Sub Main
End Sub
</script:module>"#
        ),
    )
}

/// The parts of a package with the libraries `spec` gives as (name, modules), each module with
/// its file.
fn basic_parts(spec: &[(&str, &[&str])]) -> Vec<(String, String)> {
    let names: Vec<&str> = spec.iter().map(|(name, _)| *name).collect();
    let mut parts = vec![libraries(&names)];
    for (name, modules) in spec {
        parts.push(library(name, modules));
        parts.extend(modules.iter().map(|module_name| module(name, module_name)));
    }
    // A package holds a part once, whatever number of times the listings name it.
    let mut seen = std::collections::HashSet::new();
    parts.retain(|(part, _)| seen.insert(part.clone()));
    parts
}

/// Packages whose libraries are complete, or lack a part.
fn basic_library_cases() -> Vec<(&'static str, Vec<(String, String)>)> {
    let without = |parts: Vec<(String, String)>, name: &str| -> Vec<(String, String)> {
        parts.into_iter().filter(|(part, _)| part != name).collect()
    };
    let mut cases: Vec<(&'static str, Vec<(String, String)>)> = vec![
        ("none", vec![]),
        ("one_module", basic_parts(&[("Lib1", &["Mod1"])])),
        (
            "two_libraries",
            basic_parts(&[("Lib1", &["Mod1", "Mod2"]), ("Lib2", &["Mod3"])]),
        ),
        (
            "standard_library_with_a_module",
            basic_parts(&[("Standard", &["Module1"])]),
        ),
        (
            "names_with_spaces",
            basic_parts(&[("My Lib", &["Mod One"])]),
        ),
        (
            "module_listed_without_its_file",
            without(
                basic_parts(&[("Lib1", &["Mod1", "Gone"])]),
                "Basic/Lib1/Gone.xml",
            ),
        ),
        (
            "missing_file_beside_a_good_library",
            without(
                basic_parts(&[("Lib1", &["Mod1", "Gone"]), ("Lib2", &["Mod2"])]),
                "Basic/Lib1/Gone.xml",
            ),
        ),
        (
            "good_library_before_a_missing_file",
            without(
                basic_parts(&[("Lib1", &["Mod1"]), ("Lib2", &["Mod2", "Gone"])]),
                "Basic/Lib2/Gone.xml",
            ),
        ),
        (
            "library_without_its_listing",
            without(
                basic_parts(&[("Lib1", &["Mod1"])]),
                "Basic/Lib1/script-lb.xml",
            ),
        ),
        (
            "library_not_listed",
            without(basic_parts(&[("Lib1", &["Mod1"])]), "Basic/script-lc.xml"),
        ),
    ];
    let mut extra_file = basic_parts(&[("Lib1", &["Mod1"])]);
    extra_file.push(module("Lib1", "Extra"));
    cases.push(("module_file_not_listed", extra_file));
    cases
}

/// Packages whose libraries repeat a name, or list a library that is not a library.
fn broken_library_cases() -> Vec<(&'static str, Vec<(String, String)>)> {
    let mut cases = Vec::new();
    for (name, spec) in [
        ("same_module_twice", vec![("Lib1", vec!["Mod1", "Mod1"])]),
        (
            "duplicate_modules_beside_a_good_library",
            vec![("Lib1", vec!["Mod1", "Mod1"]), ("Lib2", vec!["Mod2"])],
        ),
        (
            "good_library_before_duplicate_modules",
            vec![("Lib1", vec!["Mod1"]), ("Lib2", vec!["Mod2", "Mod2"])],
        ),
        (
            "same_library_twice",
            vec![("Lib1", vec!["Mod1"]), ("Lib1", vec!["Mod1"])],
        ),
        (
            "duplicate_libraries_beside_a_good_library",
            vec![
                ("Lib1", vec!["Mod1"]),
                ("Lib1", vec!["Mod1"]),
                ("Lib2", vec!["Mod2"]),
            ],
        ),
        (
            "good_library_before_duplicate_libraries",
            vec![
                ("Lib0", vec!["Mod0"]),
                ("Lib1", vec!["Mod1"]),
                ("Lib1", vec!["Mod1"]),
            ],
        ),
        (
            "modules_that_differ_in_case",
            vec![("Lib1", vec!["Mod", "MOD"])],
        ),
        (
            "libraries_that_differ_in_case",
            vec![("Lib1", vec!["Mod1"]), ("LIB1", vec!["Mod2"])],
        ),
    ] {
        let borrowed: Vec<(&str, &[&str])> = spec
            .iter()
            .map(|(lib, mods)| (*lib, mods.as_slice()))
            .collect();
        cases.push((name, basic_parts(&borrowed)));
    }
    cases.push((
        "linked_library",
        vec![(
            "Basic/script-lc.xml".to_owned(),
            format!(
                r#"{LIBRARIES_HEAD}<library:library library:name="Lib1" xlink:href="file:///tmp/Lib1/script-lb.xml" library:link="true"/></library:libraries>"#
            ),
        )],
    ));
    cases.push((
        "libraries_not_well_formed",
        vec![(
            "Basic/script-lc.xml".to_owned(),
            "<library:libraries".to_owned(),
        )],
    ));
    let mut broken_library = basic_parts(&[("Lib1", &["Mod1"])]);
    for (part, text) in &mut broken_library {
        if part == "Basic/Lib1/script-lb.xml" {
            "<library:library".clone_into(text);
        }
    }
    cases.push(("library_not_well_formed", broken_library));
    let mut beside = basic_parts(&[("Lib1", &["Mod1"]), ("Lib2", &["Mod2"])]);
    for (part, text) in &mut beside {
        if part == "Basic/Lib1/script-lb.xml" {
            "<library:library".clone_into(text);
        }
    }
    cases.push(("library_not_well_formed_beside_a_good_one", beside));
    cases.push((
        "module_without_a_name",
        vec![
            libraries(&["Lib1"]),
            (
                "Basic/Lib1/script-lb.xml".to_owned(),
                r#"<?xml version="1.0"?><library:library xmlns:library="http://openoffice.org/2000/library" library:name="Lib1"><library:element/></library:library>"#.to_owned(),
            ),
        ],
    ));
    cases
}

/// Packages that hold Basic libraries in the ways a file can.
fn basic_library_entries() -> Vec<Crafted> {
    [basic_library_cases(), broken_library_cases()]
        .concat()
        .into_iter()
        .map(|(name, extra)| Crafted {
            extra,
            ..entry(name, "", "A1:A1")
        })
        .collect()
}

/// Functions that may make `LibreOffice` calculate a cell again although it caches a text.
const FUNCTIONS: &[&str] = &[
    "NOW()",
    "TODAY()",
    "RAND()",
    "RANDBETWEEN(1;2)",
    "RANDARRAY()",
    "OFFSET([.B1];0;0)",
    "INDIRECT(&quot;B1&quot;)",
    "INFO(&quot;system&quot;)",
    "CELL(&quot;row&quot;)",
    "CELL(&quot;address&quot;;[.B1])",
    "HYPERLINK(&quot;x&quot;;&quot;y&quot;)",
    "FILTERXML(&quot;&lt;a/&gt;&quot;;&quot;/a&quot;)",
    "FORMULA([.B1])",
    "WEBSERVICE(&quot;x&quot;)",
    "ROW()",
    "SUM([.B1])",
    "ISFORMULA([.B1])",
    "TEXT(1;&quot;0&quot;)",
    "now()",
    "NOW ()",
    "1+NOW()",
    "IF(1;NOW();2)",
    "&quot;NOW()&quot;",
    "NOW",
    "XNOW()",
    "_xlfn.NOW()",
    "FORMULATEXT([.B1])",
    "_xlfn.RANDARRAY()",
    "EASTERSUNDAY(2020)",
    "SHEET()",
    "SHEETS()",
    "COLUMN()",
    "AREAS([.B1])",
    "GETPIVOTDATA(&quot;x&quot;;[.B1])",
    "ERRORTYPE(NA())",
    "STYLE(&quot;x&quot;)",
    "DDE(&quot;a&quot;;&quot;b&quot;;&quot;c&quot;)",
    "MULTIPLE.OPERATIONS([.B1];[.B1];1)",
];

/// Formulas that cache a text which the function does not give.
fn function_entries() -> Vec<Crafted> {
    FUNCTIONS
        .iter()
        .map(|function| {
            single(
                format!("function[{function}]"),
                &formula_cell(
                    &format!("of:={function}"),
                    r#"office:value-type="string" office:string-value="q""#,
                ),
            )
        })
        .collect()
}

const NULL_DATES: &[&str] = &[
    "1899-12-30",
    "1904-01-01",
    "1900-01-01",
    "2000-01-01",
    "1899-12-31",
    "abc",
    "",
    " 1904-01-01",
    "1904-01-01T12:00:00",
    "1970-01-01",
    "0001-01-01",
    "-0001-01-01",
    "2020-01-02",
    "1904-1-1",
    "1904-01-01Z",
    "9999-12-31",
    "1900-02-29",
    "0000-01-01",
];

/// Date cells under the null date a document names.
fn date_system_entries() -> Vec<Crafted> {
    let mut entries = Vec::new();
    for null in NULL_DATES {
        for date in [
            "2020-01-02",
            "1904-01-01",
            "1900-03-01",
            "1899-12-30",
            "2020-01-02T12:00:00",
        ] {
            entries.push(Crafted {
                name: format!("null_date[{null}] date[{date}]"),
                rows: format!(
                    r#"<table:table-row><table:table-cell office:value-type="date" office:date-value="{date}"/></table:table-row>"#
                ),
                settings: format!(
                    r#"<table:calculation-settings><table:null-date table:value-type="date" table:date-value="{null}"/></table:calculation-settings>"#
                ),
                range: "A1:A1",
                renamed: false,
                declarations: "",
                raw: None,
                extra: Vec::new(),
            });
        }
    }
    entries
}

/// Repeats and matrices at the edge of the sheet, read where the edge is.
fn edge_entries() -> Vec<Crafted> {
    let row = |cells: &str| format!("<table:table-row>{cells}</table:table-row>");
    let empty =
        |count: u32| format!(r#"<table:table-cell table:number-columns-repeated="{count}"/>"#);
    let matrix = |columns: u32, rows: u32| {
        format!(
            r#"<table:table-cell table:formula="of:=1+1" table:number-matrix-columns-spanned="{columns}" table:number-matrix-rows-spanned="{rows}"/>"#
        )
    };
    let tall = |rows: u32, cell: &str| {
        format!(
            r#"<table:table-row table:number-rows-repeated="{rows}"><table:table-cell/></table:table-row><table:table-row>{cell}</table:table-row>"#
        )
    };
    let mut entries = vec![
        entry(
            "columns_repeated_past_the_edge",
            row(&format!(
                r#"{}<table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="5"/>"#,
                empty(16382)
            )),
            "XFB1:XFD1",
        ),
        entry(
            "rows_repeated_past_the_edge",
            format!(
                r#"<table:table-row table:number-rows-repeated="1048574"><table:table-cell/></table:table-row><table:table-row table:number-rows-repeated="5">{}</table:table-row>"#,
                float("1")
            ),
            "A1048574:A1048576",
        ),
    ];
    for (name, columns, rows) in [
        ("last_column", 1, 1),
        ("past_last_column", 2, 1),
        ("two_rows", 1, 2),
    ] {
        entries.push(entry(
            format!("matrix_at_the_edge[{name}]"),
            row(&format!("{}{}", empty(16383), matrix(columns, rows))),
            "XFC1:XFD2",
        ));
    }
    for (name, rows) in [("last_row", 1), ("past_last_row", 2)] {
        entries.push(entry(
            format!("matrix_at_the_edge[{name}]"),
            tall(1_048_575, &matrix(1, rows)),
            "A1048575:B1048576",
        ));
    }
    entries
}

/// Documents that are not well-formed, which `LibreOffice` refuses to load.
fn malformed_entries() -> Vec<Crafted> {
    let rows = r#"<table:table-row><table:table-cell office:value-type="float" office:value="1"/><table:table-cell office:value-type="string"><text:p>a</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell office:value-type="float" office:value="2"/></table:table-row>"#;
    let full = content_xml(rows, "", "");
    let second_row =
        r#"<table:table-row><table:table-cell office:value-type="float" office:value="2""#;
    let cut_at =
        |marker: &str, keep: usize| full[..full.find(marker).unwrap_or(0) + keep].to_owned();
    let documents = [
        ("well_formed", full.clone()),
        ("table_not_closed", full.replace("</table:table>", "")),
        (
            "root_not_closed",
            full.replace("</office:document-content>", ""),
        ),
        ("cut_after_a_row", cut_at(second_row, 0)),
        ("cut_inside_a_tag", cut_at("office:value=\"2\"", 0)),
        ("cut_inside_a_paragraph", cut_at("a</text:p>", 1)),
        (
            "mismatched_end_tag",
            full.replace("a</text:p>", "a</text:q>"),
        ),
        (
            "extra_end_tag",
            full.replace("a</text:p>", "a</text:p></text:p>"),
        ),
        (
            "stray_end_tag_before_the_table",
            full.replace(
                "<table:table table:name",
                "</table:foo><table:table table:name",
            ),
        ),
        (
            "undefined_entity",
            full.replace("<text:p>a", "<text:p>&bogus;a"),
        ),
        ("two_roots", format!("{full}{full}")),
        ("unfinished_tag_after_the_root", format!("{full}<junk")),
        ("text_after_the_root", format!("{full} text")),
        ("whitespace_after_the_root", format!("{full}\n  \n")),
    ];
    documents
        .into_iter()
        .map(|(name, document)| Crafted {
            raw: Some(document),
            ..entry(name, "", "A1:B2")
        })
        .collect()
}

const MATRICES: &[(&str, &str, &str)] = &[
    ("wide", "3", "1"),
    ("single", "1", "1"),
    ("square", "2", "2"),
    ("zero_columns", "0", "1"),
    ("negative", "-1", "1"),
    ("text", "x", "1"),
    ("huge_rows", "3", "99999999999"),
    ("past_columns", "99999", "1"),
    ("prefix", "2x", " 1"),
    ("tall", "1", "4"),
    ("empty_columns", "", "1"),
    ("all_columns", "16384", "1"),
    ("past_all_columns", "16385", "1"),
    ("all_rows", "1", "1048576"),
    ("past_all_rows", "1", "1048577"),
    ("columns_20000", "20000", "1"),
    ("columns_32767", "32767", "1"),
    ("columns_32768", "32768", "1"),
    ("columns_65535", "65535", "1"),
    ("columns_65536", "65536", "1"),
    ("columns_99999", "99999", "1"),
    ("rows_1100000", "1", "1100000"),
    ("rows_2000000", "1", "2000000"),
    ("rows_16777215", "1", "16777215"),
    ("rows_16777216", "1", "16777216"),
    ("rows_99999999", "1", "99999999"),
    ("rows_2147483647", "1", "2147483647"),
];

fn matrix_entries() -> Vec<Crafted> {
    let mut entries = Vec::new();
    for (name, columns, rows) in MATRICES {
        entries.push(entry(
            format!("matrix_{name}"),
            format!(
                r#"<table:table-row><table:table-cell table:formula="of:=1+1" table:number-matrix-columns-spanned="{columns}" table:number-matrix-rows-spanned="{rows}"/></table:table-row>"#
            ),
            "A1:D5",
        ));
    }
    for (name, cell) in [
        (
            "matrix_only_columns",
            r#"<table:table-cell table:formula="of:=1+1" table:number-matrix-columns-spanned="2"/>"#,
        ),
        (
            "matrix_only_rows",
            r#"<table:table-cell table:formula="of:=1+1" table:number-matrix-rows-spanned="2"/>"#,
        ),
        (
            "matrix_without_formula",
            r#"<table:table-cell office:value-type="float" office:value="4" table:number-matrix-columns-spanned="2" table:number-matrix-rows-spanned="1"/>"#,
        ),
        (
            "spanned_is_not_matrix",
            r#"<table:table-cell table:formula="of:=1+1" table:number-columns-spanned="2"/><table:covered-table-cell/>"#,
        ),
    ] {
        entries.push(single(name, cell));
    }
    entries.push(entry(
        "matrix_over_cell",
        format!(
            r#"<table:table-row><table:table-cell table:formula="of:=1+1" table:number-matrix-columns-spanned="2" table:number-matrix-rows-spanned="1"/>{}</table:table-row>"#,
            float("9")
        ),
        "A1:D2",
    ));
    entries.push(entry(
        "matrix_covered_values",
        r#"<table:table-row><table:table-cell table:formula="of:=1+1" table:number-matrix-columns-spanned="2" table:number-matrix-rows-spanned="2"/><table:covered-table-cell office:value-type="float" office:value="4"/></table:table-row><table:table-row><table:covered-table-cell office:value-type="float" office:value="5"/><table:covered-table-cell office:value-type="float" office:value="6"/></table:table-row>"#,
        "A1:D3",
    ));
    entries
}

/// Cell values of hand-written tables read as the oracle gives them.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn typed_cell_values_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    let entries = [scalar_entries(), date_entries(), typing_entries()].concat();
    assert_reads_as_the_oracle("scalar", &entries)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn repeats_and_matrices_at_the_edge_of_the_sheet_are_read_as_the_oracle_reads_them()
-> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("edge", &edge_entries())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn malformed_documents_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("malformed", &malformed_entries())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn external_links_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("external", &external_link_entries())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn basic_libraries_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("basic", &basic_library_entries())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn functions_with_text_results_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>>
{
    assert_reads_as_the_oracle("functions", &function_entries())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn hidden_tables_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("visibility", &visibility_entries())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn renamed_namespace_prefixes_are_resolved_by_uri_as_the_oracle_resolves_them()
-> Result<(), Box<dyn StdError>> {
    let entries: Vec<Crafted> = [string_entries(), formula_entries(), repeat_entries()]
        .concat()
        .into_iter()
        .step_by(5)
        .map(|entry| Crafted {
            renamed: true,
            ..entry
        })
        .collect();
    assert_reads_as_the_oracle("renamed", &entries)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn dates_follow_the_null_date_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("date_system", &date_system_entries())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn string_cells_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("string", &string_entries())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn rows_columns_and_repeats_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    let entries = [
        layout_entries(),
        ignored_structure_entries(),
        repeat_entries(),
    ]
    .concat();
    assert_reads_as_the_oracle("layout", &entries)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn formula_cells_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("formula", &formula_entries())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn matrix_formulas_fill_their_area_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("matrix", &matrix_entries())
}

/// The Basic libraries that the oracle saves in a document are the ones it holds when it
/// loads the document again.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_basic_libraries_the_oracle_saves_are_the_ones_it_loads_again()
-> Result<(), Box<dyn StdError>> {
    let path = format!("{DIR}/saved_basic.ods");
    let module = |library: &str, name: &str, source: &str| Op::AddBasicModule {
        library: library.to_owned(),
        module: name.to_owned(),
        source: source.to_owned(),
    };
    let case = Case {
        name: "saved".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: std::collections::BTreeMap::new(),
        }],
        ops: vec![
            module("Lib1", "Mod1", "Sub Main\nEnd Sub\n"),
            module("Lib1", "Mod2", "Function F()\n F = 1\nEnd Function\n"),
            module("Other", "Mod3", "Sub Other\nEnd Sub\n"),
            Op::SaveAs {
                format: Format::Ods,
                path: path.clone(),
                filter_options: None,
            },
            Op::Open {
                path: path.clone(),
                filter: None,
            },
        ],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:A1".to_owned(),
        }],
    };
    let observed = oracle::run(&[case])?.into_observed()?;
    let workbook = sheetrs_ods::read(File::open(&path)?)?;
    let mut ours: Vec<(String, String)> = workbook
        .macro_modules()
        .iter()
        .map(|module| (module.library.clone(), module.name.clone()))
        .collect();
    ours.sort();
    assert_eq!(ours, observed[0].basic_modules);
    assert_eq!(ours.len(), 3);
    Ok(())
}

/// Two tables, `S1` and `S2`, of one cell each; `global` goes after them as the names of the
/// document and `local` inside `S2`.
fn named_document(global: &str, local: &str) -> String {
    let cell = r#"<table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row>"#;
    let body = format!(
        r#"<table:table table:name="S1">{cell}</table:table><table:table table:name="S2">{cell}{local}</table:table>{global}"#
    );
    document_xml("", &body)
}

fn names_of(content: &str) -> String {
    format!("<table:named-expressions>{content}</table:named-expressions>")
}

fn named_range(name: &str, address: &str) -> String {
    format!(
        r#"<table:named-range table:name="{name}" table:base-cell-address="$S1.$A$1" table:cell-range-address="{address}"/>"#
    )
}

fn named_expression(name: &str, text: &str) -> String {
    format!(
        r#"<table:named-expression table:name="{name}" table:base-cell-address="$S1.$A$1" table:expression="{text}"/>"#
    )
}

/// A case of names: its name, the names of the document and the names of table `S2`.
type NameCase = (&'static str, String, String);

/// Names of the document and of a table, defined as ranges and as expressions.
fn scope_name_cases() -> Vec<NameCase> {
    vec![
        (
            "range",
            names_of(&named_range("G", "$S1.$A$1")),
            String::new(),
        ),
        (
            "area",
            names_of(&named_range("G", "$S1.$A$1:$B$2")),
            String::new(),
        ),
        (
            "expression",
            names_of(&named_expression("K", "1+2")),
            String::new(),
        ),
        (
            "local_range",
            String::new(),
            names_of(&named_range("L", "$S2.$A$1")),
        ),
        (
            "local_expression",
            String::new(),
            names_of(&named_expression("L", "$S2.$A$1+1")),
        ),
        (
            "same_name_in_two_scopes",
            names_of(&named_range("D", "$S1.$A$1")),
            names_of(&named_range("D", "$S2.$A$1")),
        ),
        (
            "name_of_a_name",
            names_of(&format!(
                "{}{}",
                named_range("N1", "$S1.$A$1"),
                named_expression("N2", "N1+1")
            )),
            String::new(),
        ),
    ]
}

/// Names that repeat, that are missing, or that the format gives a purpose.
fn odd_name_cases() -> Vec<NameCase> {
    let usable = |name: &str, usage: &str| {
        names_of(&format!(
            r#"<table:named-range table:name="{name}" table:base-cell-address="$S1.$A$1" table:cell-range-address="$S1.$A$1:$B$2" table:range-usable-as="{usage}"/>"#
        ))
    };
    vec![
        (
            "case_repeats",
            names_of(&format!(
                "{}{}{}",
                named_range("Bb", "$S1.$A$1"),
                named_range("bB", "$S1.$A$2"),
                named_range("BB", "$S1.$A$3")
            )),
            String::new(),
        ),
        (
            "range_and_expression_repeat",
            names_of(&format!(
                "{}{}",
                named_range("Z", "$S1.$A$1"),
                named_expression("z", "1")
            )),
            String::new(),
        ),
        ("print_range", usable("P", "print-range"), String::new()),
        ("filter_range", usable("F", "filter"), String::new()),
        (
            "without_a_name",
            names_of(r#"<table:named-range table:cell-range-address="$S1.$A$1"/>"#),
            String::new(),
        ),
        (
            "empty_name",
            names_of(&named_range("", "$S1.$A$1")),
            String::new(),
        ),
        (
            "external_range",
            names_of(&named_range("X", "$'file:///other.ods'#$S1.$A$1")),
            String::new(),
        ),
        (
            "expression_with_equal_sign",
            names_of(&named_expression("EQ", "=$S1.$A$1")),
            String::new(),
        ),
    ]
}

fn name_entries() -> Vec<Crafted> {
    scope_name_cases()
        .into_iter()
        .chain(odd_name_cases())
        .map(|(name, global, local)| Crafted {
            raw: Some(named_document(&global, &local)),
            ..entry(name, "", "A1:A1")
        })
        .collect()
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn defined_names_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>> {
    assert_reads_as_the_oracle("names", &name_entries())
}

fn constant_cell(value: Value) -> Cell {
    Cell {
        value,
        formula: None,
        stale: false,
    }
}

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

fn open_formula_workbook() -> sheetrs_core::Workbook {
    let mut workbook = sheetrs_core::Workbook::new();
    workbook.set_formula_grammar(sheetrs_core::FormulaGrammar::OpenFormula);
    workbook
}

fn number_workbook() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let mut workbook = open_formula_workbook();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, number) in [
        0.3,
        1e15,
        1e21,
        1.5e-5,
        -2.5e300,
        0.333_333_333_333_333,
        5e-324,
    ]
    .iter()
    .enumerate()
    {
        sheet.set(
            at(u32::try_from(row)?, 0),
            &constant_cell(Value::Number(*number)),
        )?;
    }
    sheet.finish();
    Ok(workbook)
}

const WRITTEN_TEXTS: [&str; 13] = [
    "plain",
    " lead",
    "trail ",
    "two  spaces",
    "   three",
    "tab\there",
    "line\nbreak",
    "a & b < c > \"d\"",
    "\u{e9}\u{f1} \u{1f600}",
    "a\n\nb",
    "trailing\n",
    "\n",
    "  ",
];

fn text_workbook() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let mut workbook = open_formula_workbook();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, text) in WRITTEN_TEXTS.iter().enumerate() {
        sheet.set(
            at(u32::try_from(row)?, 0),
            &constant_cell(Value::Text((*text).into())),
        )?;
    }
    sheet.finish();
    Ok(workbook)
}

fn kinds_workbook() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let mut workbook = open_formula_workbook();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(0, 0), &constant_cell(Value::Bool(true)))?;
    sheet.set(at(0, 3), &constant_cell(Value::Bool(false)))?;
    sheet.set(at(3, 1), &constant_cell(Value::Number(7.0)))?;
    sheet.set(
        at(3, 2),
        &constant_cell(Value::Error(sheetrs_core::ErrorKind::Na)),
    )?;
    sheet.set(
        at(5, 0),
        &Cell {
            value: Value::Number(3.0),
            formula: Some(sheetrs_core::Formula::Text("of:=1+2".to_owned())),
            stale: false,
        },
    )?;
    sheet.finish();
    Ok(workbook)
}

fn written_package(
    name: &str,
    workbook: &sheetrs_core::Workbook,
    range: &str,
) -> Result<Package, Box<dyn StdError>> {
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(workbook, &mut bytes)?;
    Ok(Package {
        name: name.to_owned(),
        bytes: bytes.into_inner(),
        sheet: "S1".to_owned(),
        range: range.to_owned(),
    })
}

/// `LibreOffice` loads what the writer produces as the reader reads it.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_loads_the_workbooks_the_writer_writes_as_the_reader_reads_them()
-> Result<(), Box<dyn StdError>> {
    let packages = vec![
        written_package("numbers", &number_workbook()?, "A1:A7")?,
        written_package("texts", &text_workbook()?, "A1:A13")?,
        written_package("kinds_and_gaps", &kinds_workbook()?, "A1:D6")?,
    ];
    crafted::assert_reads_as_the_oracle(
        DIR,
        "written",
        "ods",
        None,
        &packages,
        |path| Ok(sheetrs_ods::read(File::open(path)?)?),
        |_: &CellValue, _: Option<&Cell>| Leniency::FormulaOptional,
    )
}

/// The workbooks that the writer makes, each with the workbook that the reader gets back from them.
type Written<K> = Vec<(K, sheetrs_core::Workbook, sheetrs_core::Workbook)>;

fn written_and_read_again() -> Result<Written<&'static str>, Box<dyn StdError>> {
    let mut pairs = Vec::new();
    for (name, workbook) in [
        ("numbers", number_workbook()?),
        ("texts", text_workbook()?),
        ("kinds", kinds_workbook()?),
    ] {
        let mut bytes = std::io::Cursor::new(Vec::new());
        sheetrs_ods::write(&workbook, &mut bytes)?;
        let again = sheetrs_ods::read(std::io::Cursor::new(bytes.into_inner()))?;
        pairs.push((name, workbook, again));
    }
    Ok(pairs)
}

fn is_error(cell: &sheetrs_core::CellView<'_>) -> bool {
    matches!(cell.value, sheetrs_core::ValueRef::Error(_))
}

/// What the writer writes the reader reads back, cell by cell.
#[test]
fn the_reader_reads_back_the_values_the_writer_writes() -> Result<(), Box<dyn StdError>> {
    for (name, workbook, again) in written_and_read_again()? {
        let before = workbook.sheet("S1").ok_or("sheet")?;
        let after = again.sheet("S1").ok_or("sheet")?;
        let skipped: Vec<_> = before
            .cells()
            .filter(|(_, cell)| is_error(cell))
            .map(|(pos, _)| pos)
            .collect();
        let without_errors = |sheet: sheetrs_core::SheetView<'_>| {
            sheet
                .cells()
                .filter(|(pos, _)| !skipped.contains(pos))
                .map(|(pos, cell)| (pos, cell.to_cell().value))
                .collect::<Vec<_>>()
        };
        assert_eq!(without_errors(before), without_errors(after), "{name}");
    }
    Ok(())
}

// An error is the result of a formula that the reader leaves to be calculated again.
#[test]
fn the_errors_the_writer_writes_are_read_back_to_be_calculated_again()
-> Result<(), Box<dyn StdError>> {
    for (name, workbook, again) in written_and_read_again()? {
        let before = workbook.sheet("S1").ok_or("sheet")?;
        let after = again.sheet("S1").ok_or("sheet")?;
        let errors = before
            .cells()
            .filter(|(_, cell)| is_error(cell))
            .all(|(pos, _)| after.get(pos).is_some_and(|cell| cell.stale));
        assert!(errors, "{name}");
    }
    Ok(())
}

/// The `office:value` attributes of the first table of an ODS package, in order.
fn stored_values(bytes: Vec<u8>) -> Result<Vec<String>, Box<dyn StdError>> {
    use std::io::Read as _;
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes))?;
    let mut text = String::new();
    archive.by_name("content.xml")?.read_to_string(&mut text)?;
    Ok(text
        .split(r#"office:value=""#)
        .skip(1)
        .filter_map(|part| part.split('"').next().map(str::to_owned))
        .collect())
}

/// Numbers are stored as `LibreOffice` stores them in `office:value`.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn numbers_are_stored_as_the_oracle_stores_them() -> Result<(), Box<dyn StdError>> {
    let mut state: u64 = 0x9E37_79B9_7F4A_7C15;
    let mut next = move || {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        state
    };
    let mut numbers = vec![
        0.1 + 0.2,
        1e15,
        1e16,
        1e-4,
        1e-5,
        1e-9,
        1e-10,
        f64::MAX,
        5e-324,
        1.0 / 3.0,
        -0.0,
    ];
    for digits in 1_usize..=17 {
        for exponent in -16_i32..=18 {
            let mantissa: String = (0..digits)
                .map(|place| {
                    let digit = u8::try_from(next() % 10).unwrap_or(0);
                    char::from(b'0' + if place == 0 { digit.max(1) } else { digit })
                })
                .collect();
            if let Ok(number) =
                format!("{}.{}e{exponent}", &mantissa[..1], &mantissa[1..]).parse::<f64>()
            {
                numbers.push(number);
            }
        }
    }
    let cells: std::collections::BTreeMap<String, sheetrs_testkit::case::CellInput> = numbers
        .iter()
        .enumerate()
        .map(|(row, number)| {
            (
                format!("A{}", row + 1),
                sheetrs_testkit::case::CellInput::Number(*number),
            )
        })
        .collect();
    let path = format!("{DIR}/stored_numbers.ods");
    let case = Case {
        name: "stored_numbers".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells,
        }],
        ops: vec![sheetrs_testkit::case::Op::SaveAs {
            format: Format::Ods,
            path: path.clone(),
            filter_options: None,
        }],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:A1".to_owned(),
        }],
    };
    oracle::run(&[case])?.into_observed()?;
    let theirs = stored_values(std::fs::read(&path)?)?;
    let mut workbook = open_formula_workbook();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, number) in numbers.iter().enumerate() {
        sheet.set(
            at(u32::try_from(row)?, 0),
            &constant_cell(Value::Number(*number)),
        )?;
    }
    sheet.finish();
    let mut written = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    let ours = stored_values(written.into_inner())?;
    let differences: Vec<String> = numbers
        .iter()
        .zip(theirs.iter().zip(&ours))
        .filter(|(_, (a, b))| a != b)
        .map(|(number, (a, b))| format!("{number:?}: oracle {a}, written {b}"))
        .collect();
    assert!(
        differences.is_empty(),
        "\n{}",
        differences
            .iter()
            .take(25)
            .cloned()
            .collect::<Vec<_>>()
            .join("\n")
    );
    assert_eq!(theirs.len(), ours.len());
    Ok(())
}

fn named_workbook(
    system: sheetrs_core::DateSystem,
    visibility: sheetrs_core::Visibility,
) -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let mut workbook = open_formula_workbook();
    workbook.set_date_system(system);
    for (name, visible) in [
        ("S1", sheetrs_core::Visibility::Visible),
        ("S2", visibility),
    ] {
        let mut sheet = workbook.sheet_builder(name);
        sheet.set_visibility(visible);
        sheet.set(at(0, 0), &constant_cell(Value::Number(1.0)))?;
        sheet.finish();
    }
    for (name, scope, expression) in [
        ("G", None, "$S1.$A$1"),
        ("Area", None, "$S1.$A$1:$B$2"),
        ("K", None, "1+2"),
        ("L", Some(1), "$S2.$A$1+1"),
        ("D", None, "$S1.$A$1"),
        ("D", Some(1), "$S2.$A$1"),
    ] {
        workbook.define_name_replacing(sheetrs_core::NamedExpression {
            name: name.to_owned(),
            scope,
            expression: expression.to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
    }
    Ok(workbook)
}

/// Names, hidden tables and the date system are loaded from a written package as they are read.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_loads_the_names_tables_and_date_system_of_a_written_package_as_they_are_read()
-> Result<(), Box<dyn StdError>> {
    use sheetrs_core::{DateSystem, Visibility};
    let packages = vec![
        written_package(
            "names",
            &named_workbook(DateSystem::Date1900, Visibility::Visible)?,
            "A1:A1",
        )?,
        written_package(
            "hidden_table",
            &named_workbook(DateSystem::Date1900, Visibility::Hidden)?,
            "A1:A1",
        )?,
        written_package(
            "date_1904",
            &named_workbook(DateSystem::Date1904, Visibility::Visible)?,
            "A1:A1",
        )?,
        written_package(
            "custom_date",
            &named_workbook(DateSystem::Custom { zero: -10_000 }, Visibility::Visible)?,
            "A1:A1",
        )?,
    ];
    crafted::assert_reads_as_the_oracle(
        DIR,
        "written_names",
        "ods",
        None,
        &packages,
        |path| Ok(sheetrs_ods::read(File::open(path)?)?),
        |_: &CellValue, _: Option<&Cell>| Leniency::FormulaOptional,
    )
}

/// What the writer writes the reader reads back: names, tables and the date system.
/// The workbook of `named_workbook` for each date system, with the one the reader gets back.
fn named_and_read_again() -> Result<Written<sheetrs_core::DateSystem>, Box<dyn StdError>> {
    use sheetrs_core::{DateSystem, Visibility};
    let mut pairs = Vec::new();
    for system in [
        DateSystem::Date1900,
        DateSystem::Date1904,
        DateSystem::Custom { zero: -10_000 },
    ] {
        let workbook = named_workbook(system, Visibility::Hidden)?;
        let mut bytes = std::io::Cursor::new(Vec::new());
        sheetrs_ods::write(&workbook, &mut bytes)?;
        let again = sheetrs_ods::read(std::io::Cursor::new(bytes.into_inner()))?;
        pairs.push((system, workbook, again));
    }
    Ok(pairs)
}

#[test]
fn the_reader_reads_back_the_names_the_writer_writes() -> Result<(), Box<dyn StdError>> {
    let sorted = |workbook: &sheetrs_core::Workbook| {
        let mut names = workbook.names().to_vec();
        names.sort_by(|a, b| (a.scope, &a.name).cmp(&(b.scope, &b.name)));
        names
    };
    for (system, workbook, again) in named_and_read_again()? {
        assert_eq!(sorted(&again), sorted(&workbook), "{system:?}");
    }
    Ok(())
}

#[test]
fn the_reader_reads_back_the_date_system_the_writer_writes() -> Result<(), Box<dyn StdError>> {
    for (system, _, again) in named_and_read_again()? {
        assert_eq!(again.date_system(), system);
    }
    Ok(())
}

#[test]
fn the_reader_reads_back_the_visibility_of_the_tables_the_writer_writes()
-> Result<(), Box<dyn StdError>> {
    use sheetrs_core::Visibility;
    for (system, _, again) in named_and_read_again()? {
        let states: Vec<_> = again.sheets().map(|sheet| sheet.visibility()).collect();
        assert_eq!(
            states,
            [Visibility::Visible, Visibility::Hidden],
            "{system:?}"
        );
    }
    Ok(())
}

fn matrix_workbook() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let mut workbook = open_formula_workbook();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.fill_array(at(0, 0), at(1, 1), "of:=1+1")?;
    sheet.finish();
    Ok(workbook)
}

fn odd_text_workbook() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let mut workbook = open_formula_workbook();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(at(0, 0), &constant_cell(Value::Text("a\u{1}b".into())))?;
    sheet.set(
        at(1, 0),
        &constant_cell(Value::Text("a\u{b}b\u{fffe}c".into())),
    )?;
    sheet.set(
        at(2, 0),
        &Cell {
            value: Value::Error(sheetrs_core::ErrorKind::Other("#<x>".into())),
            formula: None,
            stale: false,
        },
    )?;
    sheet.finish();
    Ok(workbook)
}

/// `LibreOffice` loads a matrix and text with characters that XML does not allow as the reader
/// does, and drops those characters as it does when it saves.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_loads_written_matrices_and_odd_texts_as_the_reader_reads_them()
-> Result<(), Box<dyn StdError>> {
    let packages = vec![
        written_package("matrix", &matrix_workbook()?, "A1:B2")?,
        written_package("odd_text", &odd_text_workbook()?, "A1:A3")?,
    ];
    crafted::assert_reads_as_the_oracle(
        DIR,
        "written_odd",
        "ods",
        None,
        &packages,
        |path| Ok(sheetrs_ods::read(File::open(path)?)?),
        |_: &CellValue, _: Option<&Cell>| Leniency::FormulaOptional,
    )
}

fn written_matrix_content() -> Result<String, Box<dyn StdError>> {
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(&matrix_workbook()?, &mut bytes)?;
    stored_content(bytes.into_inner())
}

/// A matrix is written as one formula that spans its area, and the characters that XML does not
/// allow are left out.
#[test]
fn a_matrix_is_written_as_one_formula() -> Result<(), Box<dyn StdError>> {
    let content = written_matrix_content()?;
    assert_eq!(content.matches("table:formula=").count(), 1, "{content}");
    Ok(())
}

/// A matrix is written as one formula that spans its area, and the characters that XML does not
/// allow are left out.
#[test]
fn a_matrix_is_written_with_its_span() -> Result<(), Box<dyn StdError>> {
    let content = written_matrix_content()?;
    assert!(content.contains(
        r#"table:number-matrix-columns-spanned="2" table:number-matrix-rows-spanned="2""#
    ));
    Ok(())
}

/// A matrix is written as one formula that spans its area, and the characters that XML does not
/// allow are left out.
#[test]
fn a_matrix_is_written_with_its_other_cells_covered() -> Result<(), Box<dyn StdError>> {
    let content = written_matrix_content()?;
    assert_eq!(
        content.matches("<table:covered-table-cell").count(),
        3,
        "{content}"
    );
    Ok(())
}

/// A matrix is written as one formula that spans its area, and the characters that XML does not
/// allow are left out.
#[test]
fn a_written_matrix_is_read_as_one_array_area() -> Result<(), Box<dyn StdError>> {
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(&matrix_workbook()?, &mut bytes)?;
    let again = sheetrs_ods::read(std::io::Cursor::new(bytes.into_inner()))?;
    let sheet = again.sheet("S1").ok_or("sheet")?;
    assert_eq!(sheet.array_areas(), [(at(0, 0), at(1, 1))]);
    Ok(())
}

fn written_odd_text() -> Result<String, Box<dyn StdError>> {
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(&odd_text_workbook()?, &mut bytes)?;
    stored_content(bytes.into_inner())
}

/// A matrix is written as one formula that spans its area, and the characters that XML does not
/// allow are left out.
#[test]
fn the_characters_xml_refuses_are_left_out_of_a_text() -> Result<(), Box<dyn StdError>> {
    let content = written_odd_text()?;
    assert!(content.contains("<text:p>ab</text:p>"), "{content}");
    Ok(())
}

/// A matrix is written as one formula that spans its area, and the characters that XML does not
/// allow are left out.
#[test]
fn the_characters_xml_refuses_are_left_out_of_a_text_with_other_characters()
-> Result<(), Box<dyn StdError>> {
    let content = written_odd_text()?;
    assert!(content.contains("<text:p>abc</text:p>"), "{content}");
    Ok(())
}

/// A matrix is written as one formula that spans its area, and the characters that XML does not
/// allow are left out.
#[test]
fn the_characters_xml_refuses_are_left_out_of_an_error_text() -> Result<(), Box<dyn StdError>> {
    let content = written_odd_text()?;
    assert!(content.contains("<text:p>#VALUE!</text:p>"), "{content}");
    Ok(())
}

fn stored_content(bytes: Vec<u8>) -> Result<String, Box<dyn StdError>> {
    use std::io::Read as _;
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes))?;
    let mut text = String::new();
    archive.by_name("content.xml")?.read_to_string(&mut text)?;
    Ok(text)
}

/// The names of a workbook in the grammar of XLSX are written as ODS saves them.
#[test]
fn names_in_the_xlsx_grammar_are_written_as_the_office_saves_them() -> Result<(), Box<dyn StdError>>
{
    let mut workbook = sheetrs_core::Workbook::new();
    workbook.sheet_builder("S1").finish();
    for (name, expression) in [("Area", "S1!$A$1:$B$2"), ("Twice", "SUM(S1!$A$1)*2")] {
        workbook.define_name_replacing(sheetrs_core::NamedExpression {
            name: name.to_owned(),
            scope: None,
            expression: expression.to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
    }
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let content = stored_content(bytes.into_inner())?;
    assert!(
        content.contains(r#"table:cell-range-address="$'S1'.$A$1:.$B$2""#),
        "{content}"
    );
    assert!(content.contains("SUM([$'S1'.$A$1])*2"), "{content}");
    Ok(())
}

fn text_cell(text: &str) -> CellInput {
    CellInput::Text(text.to_owned())
}

/// A workbook saved by the oracle: two tables with numbers, text and formulas, backgrounds and
/// names of both scopes.
fn saved_by_office(path: &str) -> Result<(), Box<dyn StdError>> {
    let sheet = |name: &str, cells: &[(&str, CellInput)]| SheetSpec {
        name: name.to_owned(),
        cells: cells
            .iter()
            .map(|(address, input)| ((*address).to_owned(), input.clone()))
            .collect(),
    };
    let read = |name: &str| Read {
        sheet: name.to_owned(),
        range: "A1:C3".to_owned(),
    };
    let case = Case {
        name: "saved".to_owned(),
        sheets: vec![
            sheet(
                "First",
                &[
                    ("A1", CellInput::Number(1.5)),
                    ("B1", text_cell("text")),
                    ("A2", text_cell("=A1*2")),
                    ("C3", CellInput::Number(-4.0)),
                ],
            ),
            sheet(
                "Second",
                &[("A1", text_cell("=First.A1+1")), ("B2", text_cell("other"))],
            ),
        ],
        ops: vec![
            Op::SetBackground {
                sheet: "First".to_owned(),
                range: "A1:B1".to_owned(),
                color: 0x00FF_0000,
            },
            Op::AddName {
                name: "Global".to_owned(),
                expression: "$First.$A$1:$B$2".to_owned(),
                sheet: None,
            },
            Op::AddName {
                name: "Local".to_owned(),
                expression: "$Second.$A$1".to_owned(),
                sheet: Some("Second".to_owned()),
            },
            Op::SaveAs {
                format: Format::Ods,
                path: path.to_owned(),
                filter_options: None,
            },
        ],
        reads: vec![read("First"), read("Second")],
    };
    oracle::run(&[case])?.into_observed()?;
    Ok(())
}

/// What the oracle loads from a workbook.
#[derive(Debug, PartialEq)]
struct Loaded {
    reads: String,
    names: String,
    sheets: Vec<String>,
}

/// What the oracle loads from the workbooks at `paths`.
fn loaded_by_office(paths: &[&str]) -> Result<Vec<Loaded>, Box<dyn StdError>> {
    let cases: Vec<Case> = paths
        .iter()
        .enumerate()
        .map(|(index, path)| Case {
            name: format!("open{index}"),
            sheets: vec![SheetSpec {
                name: "Scratch".to_owned(),
                cells: std::collections::BTreeMap::new(),
            }],
            ops: vec![Op::Open {
                path: (*path).to_owned(),
                filter: None,
            }],
            reads: ["First", "Second"]
                .map(|name| Read {
                    sheet: name.to_owned(),
                    range: "A1:C3".to_owned(),
                })
                .to_vec(),
        })
        .collect();
    Ok(oracle::run(&cases)?
        .into_observed()?
        .into_iter()
        .map(|observed| Loaded {
            reads: format!("{:?}", observed.reads),
            names: format!("{:?}", observed.named_ranges),
            sheets: observed
                .sheets
                .into_iter()
                .map(|sheet| sheet.name)
                .collect(),
        })
        .collect())
}

/// The package `bytes` with the version its manifest declares changed to `version`.
fn with_manifest_version(bytes: &[u8], version: &str) -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut source = zip::ZipArchive::new(std::io::Cursor::new(bytes))?;
    let mut target = zip::write::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for index in 0..source.len() {
        let mut file = source.by_index(index)?;
        if file.is_dir() {
            continue;
        }
        let name = file.name()?.into_owned();
        let mut content = Vec::new();
        file.read_to_end(&mut content)?;
        if name == "META-INF/manifest.xml" {
            let text = String::from_utf8(content)?.replace(
                r#"manifest:version="1.4""#,
                &format!(r#"manifest:version="{version}""#),
            );
            content = text.into_bytes();
        }
        let method = if name == "mimetype" {
            zip::CompressionMethod::Stored
        } else {
            zip::CompressionMethod::Deflated
        };
        target.start_file(
            name,
            zip::write::SimpleFileOptions::default().compression_method(method),
        )?;
        target.write_all(&content)?;
    }
    Ok(target.finish()?.into_inner())
}

/// A package the writer starts, with a formula in it, loads with the formula it was given.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_written_package_loads_with_the_formula_it_was_given() -> Result<(), Box<dyn StdError>> {
    let mut workbook = open_formula_workbook();
    let mut first = workbook.sheet_builder("First");
    first.set(at(0, 0), &constant_cell(Value::Number(1.5)))?;
    first.set(
        at(1, 0),
        &Cell {
            value: Value::Number(3.0),
            formula: Some(sheetrs_core::Formula::Text("of:=[.A1]*2".to_owned())),
            stale: false,
        },
    )?;
    first.finish();
    workbook.sheet_builder("Second").finish();
    let path = format!("{DIR}/written_formulas.ods");
    sheetrs_ods::write(&workbook, File::create(&path)?)?;
    let loaded = loaded_by_office(&[&path])?.remove(0);
    assert!(
        loaded
            .reads
            .contains(r#"Number { v: 3.0, formula: Some("=A1*2") }"#),
        "{}",
        loaded.reads
    );
    Ok(())
}

fn saved_package_and_baseline() -> Result<(Vec<u8>, String, Loaded), Box<dyn StdError>> {
    let original = format!("{DIR}/rewrite_original.ods");
    saved_by_office(&original)?;
    let saved = std::fs::read(&original)?;
    let baseline = loaded_by_office(&[&original])?.remove(0);
    Ok((saved, original, baseline))
}

/// What the oracle loads from the package of `saved` with its manifest at `version`, after a
/// sheet is added.
fn loaded_after_adding_a_sheet(saved: &[u8], version: &str) -> Result<Loaded, Box<dyn StdError>> {
    let mut workbook =
        sheetrs_ods::read(std::io::Cursor::new(with_manifest_version(saved, version)?))?;
    workbook.add_sheet("Third", 2);
    let added = format!("{DIR}/rewrite_added_{version}.ods");
    sheetrs_ods::write(&workbook, File::create(&added)?)?;
    Ok(loaded_by_office(&[&added])?.remove(0))
}

/// A package that `LibreOffice` saved loads, after it is read and written, as it did: with the
/// workbook as it was read, and with a sheet added so that `content.xml` is written from the
/// model. `content.xml` states the version that the manifest declares, whichever it is.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn a_package_the_oracle_saved_loads_as_it_did_after_being_read_and_written()
-> Result<(), Box<dyn StdError>> {
    let (_, original, baseline) = saved_package_and_baseline()?;
    let unchanged = format!("{DIR}/rewrite_unchanged.ods");
    let workbook = sheetrs_ods::read(File::open(&original)?)?;
    sheetrs_ods::write(&workbook, File::create(&unchanged)?)?;
    assert_eq!(loaded_by_office(&[&unchanged])?.remove(0), baseline);
    Ok(())
}

/// A manifest that declares another version is what a package of another producer has.
/// A package that `LibreOffice` saved loads, after it is read and written, as it did: with the
/// workbook as it was read, and with a sheet added so that `content.xml` is written from the
/// model. `content.xml` states the version that the manifest declares, whichever it is.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_reads_of_a_package_with_a_sheet_added_are_those_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let (saved, _, baseline) = saved_package_and_baseline()?;
    for version in ["1.2", "1.3", "1.4"] {
        let loaded = loaded_after_adding_a_sheet(&saved, version)?;
        assert_eq!(loaded.reads, baseline.reads, "manifest {version}");
    }
    Ok(())
}

/// A package that `LibreOffice` saved loads, after it is read and written, as it did: with the
/// workbook as it was read, and with a sheet added so that `content.xml` is written from the
/// model. `content.xml` states the version that the manifest declares, whichever it is.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_names_of_a_package_with_a_sheet_added_are_those_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let (saved, _, baseline) = saved_package_and_baseline()?;
    for version in ["1.2", "1.3", "1.4"] {
        let loaded = loaded_after_adding_a_sheet(&saved, version)?;
        assert_eq!(loaded.names, baseline.names, "manifest {version}");
    }
    Ok(())
}

/// A package that `LibreOffice` saved loads, after it is read and written, as it did: with the
/// workbook as it was read, and with a sheet added so that `content.xml` is written from the
/// model. `content.xml` states the version that the manifest declares, whichever it is.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_sheets_of_a_package_with_a_sheet_added_are_those_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let (saved, _, _) = saved_package_and_baseline()?;
    for version in ["1.2", "1.3", "1.4"] {
        let loaded = loaded_after_adding_a_sheet(&saved, version)?;
        assert_eq!(
            loaded.sheets,
            ["First", "Second", "Third"],
            "manifest {version}"
        );
    }
    Ok(())
}
