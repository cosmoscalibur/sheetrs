//! The formulas that `LibreOffice` calculates as `Err:522` after a hard recalculation, next to the
//! circular references that the graph finds without calculating.

use std::collections::BTreeSet;
use std::io::Cursor;

use sheetrs_calc::{Clock, Options, find_circular_references, recalculate};
use sheetrs_core::CellPos;
use sheetrs_testkit::case::{Case, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;
use sheetrs_testkit::stale::{Book, Content, model_cell, oracle_cell, package};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

/// The cells of `S1`, row by row in column `A` and the cells they read in column `B`.
const CELLS: &[(&str, Content<'static>)] = &[
    // A loop of two formulas, and a formula that reads itself.
    ("A1", Content::Formula("B1+1")),
    ("B1", Content::Formula("A1+1")),
    ("A2", Content::Formula("A2")),
    // A loop through a range, another sheet and a defined name.
    ("A3", Content::Formula("SUM(B3:B4)")),
    ("B3", Content::Number(1.0)),
    ("B4", Content::Formula("A3")),
    ("A4", Content::Formula("S2!A1+1")),
    ("A5", Content::Formula("own+1")),
    // A branch that reads the cell and is not taken.
    ("A6", Content::Formula("IF(1,5,A6)")),
    // A lookup that finds its key before it reaches the cell.
    ("A7", Content::Formula("MATCH(1,B7:B9,0)")),
    ("B7", Content::Number(1.0)),
    ("B9", Content::Formula("A7")),
    // References that `INDIRECT` and `OFFSET` make when they are calculated.
    ("A8", Content::Formula("INDIRECT(\"A8\")")),
    ("A9", Content::Formula("OFFSET(A9,0,0)")),
    ("A10", Content::Formula("SUM(OFFSET(B10,0,-1))")),
    // Functions that look at the place of the cell.
    ("A11", Content::Formula("ROW(A11)+COLUMNS(A11:B11)")),
];

/// The cells that the oracle and the graph tell apart, as `(cell, calculated as Err:522 by the
/// oracle)`: the graph reads every reference of a formula, whatever branch or lookup reads it, and
/// does not know where `INDIRECT` and `OFFSET` point.
const APART: &[(&str, bool)] = &[
    ("A6", false),
    ("A7", false),
    ("B9", false),
    ("A8", true),
    ("A10", true),
];

/// The address of `pos`, for cells of the first columns.
fn address(pos: CellPos) -> String {
    let letter = char::from(b'A' + u8::try_from(pos.col).unwrap_or(25));
    format!("{letter}{}", pos.row + 1)
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn circular_references_are_the_ones_the_oracle_finds() -> TestResult {
    let bytes = package(&Book {
        generator: Some("Microsoft Excel"),
        sheets: &[("S1", CELLS), ("S2", &[("A1", Content::Formula("S1!A4"))])],
        names: &[("own", "S1!$A$5")],
    })?;
    let path = format!("{DIR}/circular.xlsx");
    std::fs::write(&path, &bytes)?;
    let case = Case {
        name: "circular".to_owned(),
        sheets: vec![SheetSpec {
            name: "Dummy".to_owned(),
            cells: std::collections::BTreeMap::new(),
        }],
        ops: vec![Op::Open { path, filter: None }, Op::RecalculateHard],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:B11".to_owned(),
        }],
    };
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    let found: BTreeSet<String> = find_circular_references(&workbook)
        .into_iter()
        .flatten()
        .filter(|(sheet, _)| *sheet == 0)
        .map(|(_, pos)| address(pos))
        .collect();
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(45_000.0),
            all: true,
        },
    )?;
    let mut differences = Vec::new();
    for (row, line) in observed.reads[0].cells.iter().enumerate() {
        for (col, cell) in line.iter().enumerate() {
            let pos = CellPos {
                row: u32::try_from(row)?,
                col: u32::try_from(col)?,
            };
            let at = address(pos);
            let theirs = oracle_cell(cell);
            let ours = model_cell(&workbook, "S1", pos);
            if ours != theirs {
                differences.push(format!("{at}: oracle {theirs}, calculated {ours}"));
            }
            let circular = theirs == "e:Err:522";
            let expected =
                APART
                    .iter()
                    .find(|(apart, _)| *apart == at)
                    .map_or(circular, |(_, oracle)| {
                        assert_eq!(*oracle, circular, "{at}: oracle {theirs}");
                        !circular
                    });
            if found.contains(&at) != expected {
                differences.push(format!(
                    "{at}: oracle {theirs}, found {}",
                    found.contains(&at)
                ));
            }
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}
