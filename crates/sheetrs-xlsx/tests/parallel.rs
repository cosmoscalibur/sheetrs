use std::error::Error as StdError;
use std::fmt::Write as _;
use std::io::Cursor;

use std::sync::{Mutex, PoisonError};

use sheetrs_xlsx::{read, read_parallel, worksheets_read_in_blocks};

mod common;
use common::single_sheet_package_with;

/// How many worksheets are read in blocks when their blocks can be: a WASM target has no threads, so it reads each
/// worksheet in one piece.
const READ_IN_BLOCKS: usize = if cfg!(target_family = "wasm") { 0 } else { 1 };

/// Serializes the reads in blocks of the tests of this file, which count them in the same process.
static COUNTING: Mutex<()> = Mutex::new(());

/// Reads `package` in blocks on `workers` threads: the workbook, and how many worksheets were read
/// in blocks, a worksheet that had to be read in one piece not being counted.
fn read_counted(
    package: &[u8],
    workers: usize,
) -> Result<(sheetrs_core::Workbook, usize), Box<dyn StdError>> {
    let _counting = COUNTING.lock().unwrap_or_else(PoisonError::into_inner);
    let before = worksheets_read_in_blocks();
    let workbook = read_parallel(Cursor::new(package.to_vec()), workers)?;
    Ok((workbook, worksheets_read_in_blocks() - before))
}

fn row(n: u32) -> String {
    format!(
        r#"<row r="{n}"><c r="A{n}"><v>{n}</v></c><c r="B{n}" t="str"><f>A{n}*2</f><v>x{n}</v></c><c r="C{n}" t="inlineStr"><is><t>t{n}</t></is></c></row>"#
    )
}

/// A worksheet of several megabytes, so that it is cut into many blocks of rows.
fn large_rows(count: u32) -> String {
    (1..=count).map(row).collect()
}

const WORKER_COUNTS: [usize; 3] = [2, 3, 8];

#[test]
fn a_plain_worksheet_is_read_in_blocks() -> Result<(), Box<dyn StdError>> {
    let package = single_sheet_package_with(&large_rows(80_000), None, "")?.into_inner();
    for workers in WORKER_COUNTS {
        let (_, in_blocks) = read_counted(&package, workers)?;
        assert_eq!(in_blocks, READ_IN_BLOCKS, "{workers} workers");
    }
    Ok(())
}

#[test]
fn the_parallel_reader_reads_what_the_sequential_one_reads() -> Result<(), Box<dyn StdError>> {
    let package = single_sheet_package_with(&large_rows(80_000), None, "")?.into_inner();
    let sequential = read(Cursor::new(package.clone()))?;
    for workers in WORKER_COUNTS {
        let (parallel, _) = read_counted(&package, workers)?;
        assert_eq!(parallel.sheets().len(), sequential.sheets().len());
        for (left, right) in parallel.sheets().zip(sequential.sheets()) {
            assert_eq!(left.name(), right.name());
            assert_eq!(left.len(), 240_000, "{workers} workers");
            assert!(left.cells().eq(right.cells()), "{workers} workers");
        }
    }
    Ok(())
}

fn row_in_group(n: u32, anchor_ref: &str) -> String {
    let formula = if n == 1 {
        format!(r#"<f t="shared" ref="{anchor_ref}" si="0">A1*2</f>"#)
    } else {
        r#"<f t="shared" si="0"/>"#.to_owned()
    };
    format!(r#"<row r="{n}"><c r="A{n}"><v>{n}</v></c><c r="B{n}">{formula}<v>0</v></c></row>"#)
}

fn same_cells(left: &sheetrs_core::Workbook, right: &sheetrs_core::Workbook) -> bool {
    left.sheets().len() == right.sheets().len()
        && left
            .sheets()
            .zip(right.sheets())
            .all(|(a, b)| a.len() == b.len() && a.cells().eq(b.cells()))
}

#[test]
fn shared_group_spanning_blocks_whole() -> Result<(), Box<dyn StdError>> {
    for anchor_ref in ["B1:B80000", "zz"] {
        let rows: String = (1..=80_000).map(|n| row_in_group(n, anchor_ref)).collect();
        let package = single_sheet_package_with(&rows, None, "")?.into_inner();
        let sequential = read(Cursor::new(package.clone()))?;
        for workers in [2, 8] {
            let (parallel, in_blocks) = read_counted(&package, workers)?;
            assert_eq!(
                in_blocks, READ_IN_BLOCKS,
                "a shared group that spans blocks is read in blocks, {workers} workers"
            );

            assert!(same_cells(&sequential, &parallel), "{anchor_ref} {workers}");
        }
        let cells = sequential.sheets().next().map_or(0, |sheet| sheet.len());
        assert_eq!(cells, if anchor_ref == "zz" { 80_000 } else { 160_000 });
    }
    Ok(())
}

#[test]
fn a_repeated_address_across_blocks_is_read_sequentially() -> Result<(), Box<dyn StdError>> {
    let rows = format!(
        "{}{}",
        large_rows(80_000),
        r#"<row r="3"><c r="A3"><f>1+1</f><v>2</v></c></row>"#
    );
    let package = single_sheet_package_with(&rows, None, "")?.into_inner();
    let sequential = read(Cursor::new(package.clone()))?;
    for workers in [2, 8] {
        let (parallel, in_blocks) = read_counted(&package, workers)?;
        assert_eq!(
            in_blocks, 0,
            "a cell at an address of an earlier block is read in one piece, {workers} workers"
        );

        assert!(same_cells(&sequential, &parallel), "{workers} workers");
    }
    Ok(())
}

#[test]
fn array_formula_across_blocks_matches_sequential() -> Result<(), Box<dyn StdError>> {
    let rows = format!(
        "{}{}",
        r#"<row r="1"><c r="D1"><f t="array" ref="D1:D80000">1+1</f></c></row>"#,
        (2..=80_000).map(row).collect::<String>()
    );
    let package = single_sheet_package_with(&rows, None, "")?.into_inner();
    let sequential = read(Cursor::new(package.clone()))?;
    for workers in [2, 8] {
        let (parallel, in_blocks) = read_counted(&package, workers)?;
        assert_eq!(
            in_blocks, READ_IN_BLOCKS,
            "an array formula that spans blocks is read in blocks, {workers} workers"
        );

        assert!(same_cells(&sequential, &parallel), "{workers} workers");
    }
    assert_eq!(
        sequential.sheets().next().map_or(0, |sheet| sheet.len()),
        80_000 * 4 - 3
    );
    Ok(())
}

#[test]
fn unaddressed_rows_are_read_sequentially() -> Result<(), Box<dyn StdError>> {
    let mut rows = String::new();
    for n in 1..=40_000 {
        write!(
            rows,
            r#"<row><c t="inlineStr"><is><t>t{n}</t></is></c><c><v>{n}</v></c></row>"#
        )?;
    }
    let package = single_sheet_package_with(&rows, None, "")?.into_inner();
    let sequential = read(Cursor::new(package.clone()))?;
    assert_eq!(
        sequential.sheets().next().map_or(0, |sheet| sheet.len()),
        80_000
    );
    for workers in [2, 8] {
        let (parallel, in_blocks) = read_counted(&package, workers)?;
        assert_eq!(
            in_blocks, 0,
            "rows without an address are read in one piece, {workers} workers"
        );

        assert!(same_cells(&sequential, &parallel), "{workers} workers");
    }
    Ok(())
}
