//! A formula reads the line breaks of the text of a cell of an ODS as the oracle does: it loses them when the
//! default style of the cells wraps text and keeps them when the document says nothing of it.

use std::error::Error as StdError;
use std::io::{Cursor, Write as _};

use sheetrs_core::{CellPos, Value};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};
use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

const CONTENT: &str = r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3"><office:body><office:spreadsheet><table:table table:name="S1"><table:table-row><table:table-cell office:value-type="string"><text:p>a</text:p><text:p>b</text:p></table:table-cell><table:table-cell table:formula="of:=LEN([.A1])" office:value-type="float" office:value="0"/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#;

/// The package with `styles`, a `styles.xml` whose default style of cells has `properties`, when there is one.
fn package(styles: Option<&str>) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    writer.start_file("mimetype", stored)?;
    writer.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    writer.start_file("content.xml", stored)?;
    writer.write_all(CONTENT.as_bytes())?;
    if let Some(properties) = styles {
        writer.start_file("styles.xml", stored)?;
        writer.write_all(
            format!(
                r#"<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:styles><style:default-style style:family="table-cell">{properties}</style:default-style></office:styles></office:document-styles>"#
            )
            .as_bytes(),
        )?;
    }
    let mut bytes = writer.finish()?;
    bytes.set_position(0);
    Ok(bytes)
}

fn length_read(styles: Option<&str>) -> Result<Value, Box<dyn StdError>> {
    let workbook = sheetrs_ods::read(package(styles)?)?;
    let expression = parse(
        "LEN(A1)",
        Dialect::Ooxml,
        Context {
            names: &[],
            sheets: None,
        },
    )?;
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 5, col: 5 },
        now: 46_000.5,
        resolver: None,
    };
    Ok(evaluate(&expression, &site))
}

const WRAPS: &str = r#"<style:table-cell-properties fo:wrap-option="wrap"/>"#;

#[test]
fn line_breaks_are_lost_when_the_default_style_wraps() -> Result<(), Box<dyn StdError>> {
    assert_eq!(length_read(Some(WRAPS))?, Value::Number(2.0));
    Ok(())
}

#[test]
fn line_breaks_are_kept_when_the_default_style_does_not_wrap() -> Result<(), Box<dyn StdError>> {
    let no_wrap = r#"<style:table-cell-properties fo:wrap-option="no-wrap"/>"#;
    assert_eq!(length_read(Some(no_wrap))?, Value::Number(3.0));
    Ok(())
}

#[test]
fn line_breaks_are_kept_when_the_default_style_says_nothing_of_wrapping()
-> Result<(), Box<dyn StdError>> {
    let silent = r#"<style:text-properties fo:font-size="10pt"/>"#;
    assert_eq!(length_read(Some(silent))?, Value::Number(3.0));
    Ok(())
}

#[test]
fn line_breaks_are_kept_without_a_default_style() -> Result<(), Box<dyn StdError>> {
    assert_eq!(length_read(None)?, Value::Number(3.0));
    Ok(())
}
