use std::error::Error as StdError;
use std::io::{Cursor, Write};

use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

use sheetrs_core::{CellPos, DateSystem, Value, Visibility};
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
fn tables_keep_order_names_and_visibility() -> TestResult {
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
        let workbook = read(package_with(&content_xml("", &settings), &[])?)?;
        assert_eq!(workbook.date_system(), expected, "{null}");
    }
    Ok(())
}

#[test]
fn a_cell_with_a_formula_keeps_the_text_of_its_attribute() -> TestResult {
    let rows = r#"<table:table-row><table:table-cell table:formula="of:=SUM([.B1];2)" office:value-type="float" office:value="5"/></table:table-row>"#;
    let workbook = read(package_with(&content_xml(rows, ""), &[])?)?;
    let cell = workbook
        .sheet("S1")
        .and_then(|sheet| sheet.get(at(0, 0)))
        .map(|view| view.to_cell())
        .ok_or("cell")?;
    assert_eq!(cell.value, Value::Number(5.0));
    assert_eq!(
        cell.formula,
        Some(sheetrs_core::Formula::Text("of:=SUM([.B1];2)".to_owned()))
    );
    assert!(!cell.stale);
    Ok(())
}

#[test]
fn only_the_text_and_the_numbers_cached_with_a_formula_are_kept() -> TestResult {
    let cell_of = |attributes: &str| -> Result<bool, Box<dyn StdError>> {
        let rows = format!(
            r#"<table:table-row><table:table-cell table:formula="of:=1+1" {attributes}/></table:table-row>"#
        );
        let workbook = read(package_with(&content_xml(&rows, ""), &[])?)?;
        Ok(workbook
            .sheet("S1")
            .and_then(|sheet| sheet.get(at(0, 0)))
            .ok_or("cell")?
            .stale)
    };
    assert!(!cell_of(r#"office:value-type="float" office:value="2""#)?);
    assert!(!cell_of(
        r#"office:value-type="percentage" office:value="2""#
    )?);
    assert!(!cell_of(
        r#"office:value-type="currency" office:value="2""#
    )?);
    assert!(!cell_of(
        r#"office:value-type="string" office:string-value="a""#
    )?);
    assert!(cell_of(
        r#"office:value-type="boolean" office:boolean-value="true""#
    )?);
    assert!(cell_of(
        r#"office:value-type="date" office:date-value="2020-01-01""#
    )?);
    assert!(cell_of(r#"office:value-type="float""#)?);
    assert!(cell_of("")?);
    Ok(())
}

#[test]
fn rows_repeated_a_million_times_stop_at_the_last_row_of_the_sheet() -> TestResult {
    let rows = r#"<table:table-row table:number-rows-repeated="2000000"><table:table-cell office:value-type="float" office:value="1"/></table:table-row>"#;
    let workbook = read(package_with(&content_xml(rows, ""), &[])?)?;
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

#[test]
fn input_that_is_not_a_zip_package_is_rejected() {
    assert!(matches!(
        read(Cursor::new(b"not a package".to_vec())),
        Err(Error::Zip(_))
    ));
}

fn paragraph_cell(inner: &str) -> String {
    format!(
        r#"<table:table-row><table:table-cell office:value-type="string"><text:p>{inner}</text:p></table:table-cell></table:table-row>"#
    )
}

#[test]
fn elements_nested_without_limit_in_a_paragraph_are_refused() -> TestResult {
    let nested = "<text:x>".repeat(100_000);
    let rows = paragraph_cell(&nested);
    let outcome = read(package_with(&content_xml(&rows, ""), &[])?);
    // The document is not well-formed either, but the nesting is what stops the reader first.
    assert!(matches!(outcome, Err(Error::Malformed { .. })));
    Ok(())
}

#[test]
fn a_paragraph_that_grows_through_spaces_without_limit_is_refused() -> TestResult {
    let spaces = r#"<text:s text:c="16000000"/>"#.repeat(3);
    let outcome = read(package_with(
        &content_xml(&paragraph_cell(&spaces), ""),
        &[],
    )?);
    assert!(matches!(outcome, Err(Error::Malformed { .. })));
    Ok(())
}

#[test]
fn a_table_that_repeats_to_more_cells_than_the_reader_writes_is_refused() -> TestResult {
    let rows = r#"<table:table-row table:number-rows-repeated="1048576"><table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="100"/></table:table-row>"#;
    let outcome = read(package_with(&content_xml(rows, ""), &[])?);
    assert!(matches!(outcome, Err(Error::TooManyCells(_))));
    Ok(())
}

#[test]
fn a_document_that_is_cut_short_is_refused() -> TestResult {
    let content = content_xml(&paragraph_cell("a"), "");
    let cut = content.replace("</table:table>", "");
    assert!(matches!(
        read(package_with(&cut, &[])?),
        Err(Error::Malformed { .. } | Error::Xml { .. })
    ));
    Ok(())
}

#[test]
fn a_one_cell_matrix_that_caches_a_blocked_spill_is_dynamic() -> TestResult {
    let content = document(
        "",
        r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:=[.B1:.B3]" table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="1" office:value-type="string" office:string-value="" calcext:value-type="error"><text:p>#SPILL!</text:p></table:table-cell><table:table-cell table:formula="of:=[.B1:.B3]" table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="1" office:value-type="float" office:value="1" calcext:value-type="float"><text:p>1</text:p></table:table-cell></table:table-row></table:table>"#,
    );
    let workbook = read(package_with(&content, &[])?)?;
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    assert_eq!(sheet.dynamic_arrays(), [at(0, 0)]);
    Ok(())
}

#[test]
fn rows_and_columns_keep_their_visibility_and_the_sizes_that_were_set() -> TestResult {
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
    let workbook = read(package_with(&document(styles, tables), &[])?)?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let columns: Vec<_> = sheet
        .column_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.hidden, attrs.size, attrs.custom))
        .collect();
    assert_eq!(
        columns,
        [
            (
                2,
                2,
                true,
                Some(sheetrs_core::Size::Points(2.5 * 72.0 / 2.54)),
                true
            ),
            (3, 4, true, None, false),
        ]
    );
    let rows: Vec<_> = sheet
        .row_attrs()
        .map(|(first, last, attrs)| (first, last, attrs.hidden, attrs.size.is_some()))
        .collect();
    assert_eq!(rows, [(3, 4, true, true), (5, 5, true, false)]);
    Ok(())
}
