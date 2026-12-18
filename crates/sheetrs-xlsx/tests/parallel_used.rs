//! A plain worksheet of several megabytes is read in blocks, not in one piece: what
//! `blocks_read_as_one_piece_*` compares would be the same if the parallel reader always gave up.
//! The tests serialize their reads, which they count in the same process.

use std::error::Error as StdError;
use std::io::{Cursor, Write};
use std::sync::{Mutex, PoisonError};

use sheetrs_xlsx::{read_parallel, worksheets_read_in_blocks};
use zip::write::{SimpleFileOptions, ZipWriter};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// Serializes the reads in blocks of the tests of this file, which count them in the same process.
static COUNTING: Mutex<()> = Mutex::new(());

fn package(rows: &str) -> Result<Vec<u8>, Box<dyn StdError>> {
    let parts = [
        ("[Content_Types].xml", "<Types/>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#),
        ),
    ];
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in parts {
        writer.start_file(name, SimpleFileOptions::default())?;
        writer.write_all(content.as_bytes())?;
    }
    Ok(writer.finish()?.into_inner())
}

fn row(n: u32) -> String {
    format!(
        r#"<row r="{n}"><c r="A{n}"><v>{n}</v></c><c r="B{n}" t="inlineStr"><is><t>t{n}</t></is></c></row>"#
    )
}

#[test]
fn plain_worksheet_read_in_blocks() -> Result<(), Box<dyn StdError>> {
    // A target without threads reads every part in one piece.
    if cfg!(target_family = "wasm") {
        return Ok(());
    }
    let rows: String = (1..=26_000).map(row).collect();
    let _counting = COUNTING.lock().unwrap_or_else(PoisonError::into_inner);
    let before = worksheets_read_in_blocks();
    read_parallel(Cursor::new(package(&rows)?), 2)?;
    assert_eq!(worksheets_read_in_blocks(), before + 1);
    Ok(())
}

#[test]
fn a_worksheet_that_has_to_be_read_in_one_piece_is_not_counted() -> Result<(), Box<dyn StdError>> {
    let rows: String = (1..=26_000).map(row).collect();
    let nested =
        format!("{rows}<row r=\"30000\"><c r=\"A30000\"><v>1</v></c><row r=\"30001\"/></row>");
    let _counting = COUNTING.lock().unwrap_or_else(PoisonError::into_inner);
    let before = worksheets_read_in_blocks();
    read_parallel(Cursor::new(package(&nested)?), 2)?;
    assert_eq!(worksheets_read_in_blocks(), before);
    Ok(())
}
