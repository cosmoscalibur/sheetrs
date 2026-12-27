use std::error::Error as StdError;
use std::io::{Cursor, Write};

use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

use sheetrs_core::{CellPos, DateSystem, LineVisibility, Value, Visibility};
use sheetrs_ods::{Error, read};

mod common;
use common::{content_xml, document, package_with};

type TestResult = Result<(), Box<dyn StdError>>;

/// A package that has a `mimetype` and nothing else.
fn package_without_content() -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    writer.start_file("mimetype", options)?;
    writer.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    Ok(writer.finish()?)
}

fn at(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

#[test]
fn tables_keep_order_names_visibility() -> TestResult {
    let content = document(
        r#"<style:style style:name="ta1" style:family="table"><style:table-properties table:display="true"/></style:style><style:style style:name="ta2" style:family="table"><style:table-properties table:display="false"/></style:style>"#,
        r#"<table:table table:name="First" table:style-name="ta1"/><table:table table:name="Second" table:style-name="ta2"/><table:table table:name="Third"/>"#,
    );
    let workbook = read(package_with(&content, &[])?)?;
    let sheets: Vec<_> = workbook
        .sheets()
        .map(|sheet| (sheet.name().to_owned(), sheet.visibility()))
        .collect();
    assert_eq!(
        sheets,
        [
            ("First".to_owned(), Visibility::Visible),
            ("Second".to_owned(), Visibility::Hidden),
            ("Third".to_owned(), Visibility::Visible),
        ]
    );
    Ok(())
}

/// The office renames such a table as it loads it and leaves the formulas that read it, which are
/// `#REF!` there.
#[test]
fn a_formula_that_reads_a_renamed_table_keeps_the_name_of_the_file() -> TestResult {
    let content = document(
        "",
        r#"<table:table table:name="a/b"/><table:table table:name="main"><table:table-row><table:table-cell table:formula="of:=[$'a/b'.A1]" office:value-type="float" office:value="1"/></table:table-row></table:table>"#,
    );
    let workbook = read(package_with(&content, &[])?)?;
    let names: Vec<&str> = workbook.sheets().map(|sheet| sheet.name()).collect();
    assert_eq!(names, ["Sheet1", "main"]);
    let cell = workbook
        .sheet("main")
        .and_then(|sheet| sheet.get(at(0, 0)))
        .map(|view| view.to_cell())
        .ok_or("cell")?;
    assert_eq!(
        cell.formula,
        Some(sheetrs_core::Formula::Text("of:=[$'a/b'.A1]".to_owned()))
    );
    Ok(())
}

#[test]
fn the_null_date_picks_the_date_system() -> TestResult {
    for (null, expected) in [
        ("1899-12-30", DateSystem::Date1900),
        ("1904-01-01", DateSystem::Date1904),
        ("1970-01-01", DateSystem::Custom { zero: 0 }),
        ("not a date", DateSystem::Date1900),
    ] {
        let settings = format!(
            r#"<table:calculation-settings><table:null-date table:date-value="{null}"/></table:calculation-settings>"#
        );
        let workbook = read(package_with(&content_xml("", &settings, ""), &[])?)?;
        assert_eq!(workbook.date_system(), expected, "{null}");
    }
    Ok(())
}

#[test]
fn a_formula_cell_keeps_the_text_of_its_attribute() -> TestResult {
    let rows = r#"<table:table-row><table:table-cell table:style-name="ce1" table:formula="of:=SUM([.B1];2)" office:value-type="float" office:value="5"/></table:table-row>"#;
    let workbook = read(package_with(&content_xml(rows, "", ""), &[])?)?;
    let cell = workbook
        .sheet("S1")
        .and_then(|sheet| sheet.get(at(0, 0)))
        .map(|view| view.to_cell())
        .ok_or("cell")?;
    assert_eq!(
        cell.formula,
        Some(sheetrs_core::Formula::Text("of:=SUM([.B1];2)".to_owned()))
    );
    Ok(())
}

#[test]
fn a_formula_cell_keeps_its_cached_result_and_is_not_calculated_again() -> TestResult {
    let rows = r#"<table:table-row><table:table-cell table:style-name="ce1" table:formula="of:=SUM([.B1];2)" office:value-type="float" office:value="5"/></table:table-row>"#;
    let workbook = read(package_with(&content_xml(rows, "", ""), &[])?)?;
    let cell = workbook
        .sheet("S1")
        .and_then(|sheet| sheet.get(at(0, 0)))
        .map(|view| view.to_cell())
        .ok_or("cell")?;
    assert_eq!(cell.value, Value::Number(5.0));
    assert!(!cell.stale);
    Ok(())
}

/// Whether the cell of a formula in a file is there and, when it is, has a formula and has to be calculated again.
fn read_formula_cell(
    formula: &str,
    declarations: &str,
) -> Result<Option<(bool, bool)>, Box<dyn StdError>> {
    let rows = format!(
        r#"<table:table-row><table:table-cell table:style-name="ce1" table:formula="{formula}" office:value-type="float" office:value="5"/></table:table-row>"#
    );
    let workbook = read(package_with(&content_xml(&rows, "", declarations), &[])?)?;
    Ok(workbook
        .sheet("S1")
        .and_then(|sheet| sheet.get(at(0, 0)))
        .map(|cell| (cell.formula.is_some(), cell.stale)))
}

const GRAMMARS: &str =
    r#"xmlns:oooc="http://openoffice.org/2004/calc" xmlns:bar="urn:example:other""#;

#[test]
fn an_open_formula_that_compiles_keeps_its_result() -> TestResult {
    assert_eq!(read_formula_cell("of:=1+1", "")?, Some((true, false)));
    assert_eq!(read_formula_cell("of:=SUM(1;2", "")?, Some((true, false)));
    Ok(())
}

#[test]
fn an_open_formula_that_cannot_be_compiled_is_calculated_again() -> TestResult {
    assert_eq!(read_formula_cell("of:=1+", "")?, Some((true, true)));
    assert_eq!(read_formula_cell("of:=SIN()", "")?, Some((true, true)));
    Ok(())
}

#[test]
fn a_prefix_is_a_grammar_when_the_document_declares_it_for_one_by_its_namespace() -> TestResult {
    assert_eq!(read_formula_cell("oooc:=1+1", "")?, Some((true, true)));
    assert_eq!(
        read_formula_cell("oooc:=1+1", GRAMMARS)?,
        Some((true, false))
    );
    assert_eq!(read_formula_cell("bar:=1+1", GRAMMARS)?, Some((true, true)));
    Ok(())
}

#[test]
fn a_closing_bracket_that_closes_none_is_an_operand_in_open_formula() -> TestResult {
    assert_eq!(read_formula_cell("of:=]", "")?, Some((true, false)));
    Ok(())
}

#[test]
fn a_closing_bracket_that_closes_none_is_an_error_in_the_office_grammar() -> TestResult {
    assert_eq!(read_formula_cell("oooc:=]", GRAMMARS)?, Some((true, true)));
    Ok(())
}

#[test]
fn the_prefix_of_a_grammar_alone_leaves_the_cell_empty() -> TestResult {
    assert_eq!(read_formula_cell("of:", "")?, None);
    assert_eq!(read_formula_cell("oooc:", GRAMMARS)?, None);
    Ok(())
}

/// Whether the formula `1+1`, with the style and the attributes given, is read as one to calculate again.
fn is_stale(style: &str, attributes: &str) -> Result<bool, Box<dyn StdError>> {
    let rows = format!(
        r#"<table:table-row><table:table-cell {style} table:formula="of:=1+1" {attributes}/></table:table-row>"#
    );
    let workbook = read(package_with(&content_xml(&rows, "", ""), &[])?)?;
    Ok(workbook
        .sheet("S1")
        .and_then(|sheet| sheet.get(at(0, 0)))
        .ok_or("cell")?
        .stale)
}

const STYLED: &str = r#"table:style-name="ce1""#;

#[test]
fn the_cached_number_of_a_cell_with_a_style_is_kept() -> TestResult {
    for kind in ["float", "percentage", "currency"] {
        assert!(
            !is_stale(
                STYLED,
                &format!(r#"office:value-type="{kind}" office:value="2""#)
            )?,
            "{kind}"
        );
    }
    Ok(())
}

#[test]
fn the_cached_text_is_kept_with_or_without_a_style() -> TestResult {
    let text = r#"office:value-type="string" office:string-value="a""#;
    assert!(!is_stale("", text)?);
    assert!(!is_stale(STYLED, text)?);
    Ok(())
}

#[test]
fn the_cached_number_of_a_cell_without_a_style_is_calculated_again() -> TestResult {
    assert!(is_stale(
        "",
        r#"office:value-type="float" office:value="2""#
    )?);
    assert!(is_stale(
        "",
        r#"office:value-type="percentage" office:value="2""#
    )?);
    Ok(())
}

#[test]
fn a_cached_boolean_is_calculated_again() -> TestResult {
    assert!(is_stale(
        STYLED,
        r#"office:value-type="boolean" office:boolean-value="true""#
    )?);
    Ok(())
}

#[test]
fn a_cached_date_is_calculated_again() -> TestResult {
    assert!(is_stale(
        STYLED,
        r#"office:value-type="date" office:date-value="2020-01-01""#
    )?);
    Ok(())
}

#[test]
fn a_cached_float_without_a_value_is_calculated_again() -> TestResult {
    assert!(is_stale(STYLED, r#"office:value-type="float""#)?);
    Ok(())
}

#[test]
fn an_absent_cached_result_is_calculated_again() -> TestResult {
    assert!(is_stale(STYLED, "")?);
    Ok(())
}

#[test]
fn repeated_rows_stop_at_the_last_row() -> TestResult {
    let rows = r#"<table:table-row table:number-rows-repeated="2000000"><table:table-cell office:value-type="float" office:value="1"/></table:table-row>"#;
    let workbook = read(package_with(&content_xml(rows, "", ""), &[])?)?;
    assert_eq!(
        workbook.sheet("S1").map(|sheet| sheet.len()),
        Some(usize::try_from(sheetrs_core::MAX_ROWS)?)
    );
    Ok(())
}

#[test]
fn a_package_without_content_is_reported() {
    let package = package_without_content().expect("a package");
    assert!(matches!(read(package), Err(Error::MissingPart(part)) if part == "content.xml"));
}

fn paragraph_cell(inner: &str) -> String {
    format!(
        r#"<table:table-row><table:table-cell office:value-type="string"><text:p>{inner}</text:p></table:table-cell></table:table-row>"#
    )
}

/// A document whose `depth` paragraphs are nested, well formed: every element is closed, so only
/// the depth can stop the reader.
fn read_nested(depth: usize) -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let nested = format!("{}x{}", "<text:x>".repeat(depth), "</text:x>".repeat(depth));
    read(package_with(
        &content_xml(&paragraph_cell(&nested), "", ""),
        &[],
    )?)
    .map_err(Box::<dyn StdError>::from)
}

#[test]
fn a_document_nested_within_the_limit_is_read() -> TestResult {
    let workbook = read_nested(200)?;
    assert_eq!(
        workbook
            .sheet("S1")
            .and_then(|sheet| sheet.get(at(0, 0)))
            .map(|view| view.to_cell().value),
        Some(Value::Text("x".into()))
    );
    Ok(())
}

#[test]
fn unbounded_nesting_refused() -> TestResult {
    let Err(refused) = read_nested(100_000) else {
        return Err("a document nested 100000 deep was read".into());
    };
    assert!(
        matches!(refused.downcast_ref(), Some(Error::Malformed { reason, .. }) if reason == "elements nested too deeply"),
        "{refused}"
    );
    Ok(())
}

#[test]
fn unbounded_spaces_refused() -> TestResult {
    let spaces = r#"<text:s text:c="16000000"/>"#.repeat(3);
    let outcome = read(package_with(
        &content_xml(&paragraph_cell(&spaces), "", ""),
        &[],
    )?);
    assert!(
        matches!(outcome, Err(Error::Malformed { reason, .. }) if reason == "the text of a paragraph is too long")
    );
    Ok(())
}

#[test]
fn table_repeat_past_cap_refused() -> TestResult {
    let rows = r#"<table:table-row table:number-rows-repeated="1048576"><table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="200"/></table:table-row>"#;
    let outcome = read(package_with(&content_xml(rows, "", ""), &[])?);
    assert!(matches!(outcome, Err(Error::TooManyCells(_))));
    Ok(())
}

#[test]
fn truncated_document_refused() -> TestResult {
    let content = content_xml(&paragraph_cell("a"), "", "");
    let cut = content.replace("</table:table>", "");
    assert!(matches!(
        read(package_with(&cut, &[])?),
        Err(Error::Xml { .. })
    ));
    Ok(())
}

#[test]
fn a_blocked_spill_of_one_cell_is_a_dynamic_array() -> TestResult {
    let content = document(
        "",
        r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:=[.B1:.B3]" table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="1" office:value-type="string" office:string-value="" calcext:value-type="error"><text:p>#SPILL!</text:p></table:table-cell><table:table-cell table:formula="of:=[.B1:.B3]" table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="1" office:value-type="float" office:value="1" calcext:value-type="float"><text:p>1</text:p></table:table-cell></table:table-row></table:table>"#,
    );
    let workbook = read(package_with(&content, &[])?)?;
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    assert_eq!(sheet.dynamic_arrays(), [at(0, 0)]);
    Ok(())
}

/// The workbook of a table with lines of each visibility, size and repetition.
fn workbook_of_lines() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let styles = concat!(
        r#"<style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="2.5cm" style:use-optimal-column-width="false"/></style:style>"#,
        r#"<style:style style:name="co2" style:family="table-column"><style:table-column-properties style:column-width="2.258cm" style:use-optimal-column-width="true"/></style:style>"#,
        r#"<style:style style:name="ro1" style:family="table-row"><style:table-row-properties style:row-height="1cm" style:use-optimal-row-height="false"/></style:style>"#,
        r#"<style:style style:name="ro2" style:family="table-row"><style:table-row-properties style:row-height="0.452cm" style:use-optimal-row-height="true"/></style:style>"#,
    );
    let tables = concat!(
        r#"<table:table table:name="S1">"#,
        r#"<table:table-columns><table:table-column table:style-name="co2" table:number-columns-repeated="2"/></table:table-columns>"#,
        r#"<table:table-column table:style-name="co1" table:visibility="collapse"/>"#,
        r#"<table:table-column table:style-name="co2" table:visibility="filter" table:number-columns-repeated="2"/>"#,
        r#"<table:table-column table:visibility="visible" table:number-columns-repeated="1000"/>"#,
        r#"<table:table-row table:style-name="ro2" table:number-rows-repeated="3"><table:table-cell office:value-type="float" office:value="1"/></table:table-row>"#,
        r#"<table:table-row table:style-name="ro1" table:visibility="collapse" table:number-rows-repeated="2"/>"#,
        r#"<table:table-row table:visibility="filter"><table:table-cell/></table:table-row>"#,
        r#"</table:table>"#,
    );
    Ok(read(package_with(&document(styles, tables), &[])?)?)
}

#[test]
fn columns_keep_their_visibility_and_sizes() -> TestResult {
    let workbook = workbook_of_lines()?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let columns: Vec<_> = sheet
        .column_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.visibility, attrs.size, attrs.custom))
        .collect();
    assert_eq!(
        columns,
        [
            (
                2,
                2,
                LineVisibility::Hidden,
                Some(sheetrs_core::Size::Points(2.5 * 72.0 / 2.54)),
                true
            ),
            (3, 4, LineVisibility::Hidden, None, false),
        ]
    );
    Ok(())
}

#[test]
fn rows_keep_their_visibility_and_sizes() -> TestResult {
    let workbook = workbook_of_lines()?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let rows: Vec<_> = sheet
        .row_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.visibility, attrs.size.is_some()))
        .collect();
    assert_eq!(
        rows,
        [
            (3, 4, LineVisibility::Hidden, true),
            (5, 5, LineVisibility::Filtered, false)
        ]
    );
    Ok(())
}

#[test]
fn spans_of_cells_are_merged_areas() -> TestResult {
    let rows = concat!(
        r#"<table:table-row><table:table-cell office:value-type="float" office:value="1" table:number-columns-spanned="3" table:number-rows-spanned="2"/><table:covered-table-cell table:number-columns-repeated="2"/></table:table-row>"#,
        r#"<table:table-row><table:covered-table-cell table:number-columns-repeated="3"/></table:table-row>"#,
        r#"<table:table-row><table:table-cell/><table:table-cell office:value-type="float" office:value="2" table:number-columns-spanned="2"/><table:covered-table-cell/></table:table-row>"#,
    );
    let workbook = read(package_with(&content_xml(rows, "", ""), &[])?)?;
    let sheet = workbook.sheet("S1").ok_or("sheet")?;
    assert_eq!(
        sheet.merged_areas(),
        [(at(0, 0), at(1, 2)), (at(2, 1), at(2, 2))]
    );
    Ok(())
}

#[test]
fn a_row_without_cells_before_content_does_not_take_the_style_of_its_column() -> TestResult {
    let content = document(
        r#"<number:percentage-style style:name="N1"><number:number number:decimal-places="0" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style><style:style style:name="ce1" style:family="table-cell" style:data-style-name="N1"/>"#,
        r#"<table:table table:name="S1"><table:table-column table:default-cell-style-name="ce1"/><table:table-row table:number-rows-repeated="2"/><table:table-row><table:table-cell/></table:table-row><table:table-row/></table:table>"#,
    );
    let workbook = read(package_with(&content, &[])?)?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let styles: Vec<_> = sheet
        .row_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.style))
        .collect();
    assert_eq!(styles, vec![(0, 1, Some(0))]);
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    bytes.set_position(0);
    let again = sheetrs_ods::read(bytes)?;
    for (row, format) in [(0, "General"), (2, "0%")] {
        assert_eq!(again.number_format_of(0, at(row, 0)), format, "row {row}");
    }
    Ok(())
}

#[test]
fn a_row_without_cells_takes_the_format_of_the_default_style() -> TestResult {
    let styles = r#"<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"><office:styles><number:number-style style:name="N3"><number:number number:decimal-places="3" number:min-decimal-places="3" number:min-integer-digits="1"/></number:number-style><style:style style:name="Default" style:family="table-cell" style:data-style-name="N3"/></office:styles></office:document-styles>"#;
    let content = document(
        r#"<number:percentage-style style:name="N1"><number:number number:decimal-places="0" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style><style:style style:name="ce1" style:family="table-cell" style:data-style-name="N1"/>"#,
        r#"<table:table table:name="S1"><table:table-column table:default-cell-style-name="ce1"/><table:table-row/><table:table-row><table:table-cell/></table:table-row></table:table>"#,
    );
    let extra = [("styles.xml".to_owned(), styles.to_owned())];
    let workbook = read(package_with(&content, &extra)?)?;
    assert_eq!(workbook.number_format_of(0, at(0, 0)), "0.000");
    assert_eq!(workbook.number_format_of(0, at(1, 0)), "0%");
    Ok(())
}
