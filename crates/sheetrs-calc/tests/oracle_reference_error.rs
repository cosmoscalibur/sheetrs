//! The error of a reference that a sheet name goes before is the one `LibreOffice` calculates.

use std::io::Cursor;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::CellPos;
use sheetrs_testkit::case::{Case, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;
use sheetrs_testkit::stale::{Book, Content, column_letters, model_cell, oracle_cell, package};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

/// Formulas of `S1`, in column `A`: the error of a reference that follows the name of a sheet that is
/// there, of one that is not, and the functions that tell the two apart.
const FORMULAS: &[&str] = &[
    "S2!#REF!",
    "Missing!#REF!",
    "'Hoja 3'!#REF!",
    "S2!#REF!+1",
    "Missing!#REF!+1",
    "SUM(Missing!#REF!,1)",
    "IFERROR(Missing!#REF!,5)",
    "ERROR.TYPE(Missing!#REF!)",
    "ERROR.TYPE(S2!#REF!)",
    "ISERROR(Missing!#REF!)",
    "SUM(S1:S2!#REF!)",
    "#REF!",
    "#REF!+1",
];

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn sheet_reference_error_names_missing_sheet() -> TestResult {
    let cells: Vec<(String, Content<'static>)> = (1_u32..)
        .zip(FORMULAS)
        .map(|(row, text)| (format!("A{row}"), Content::Formula(text)))
        .collect();
    let view: Vec<(&str, Content<'static>)> = cells
        .iter()
        .map(|(address, content)| (address.as_str(), *content))
        .collect();
    let bytes = package(&Book {
        generator: Some("Microsoft Excel"),
        sheets: &[("S1", &view), ("S2", &[])],
        names: &[],
    })?;
    let path = format!("{DIR}/reference_error.xlsx");
    std::fs::write(&path, &bytes)?;
    let case = Case {
        name: "reference_error".to_owned(),
        sheets: vec![SheetSpec {
            name: "Dummy".to_owned(),
            cells: std::collections::BTreeMap::new(),
        }],
        ops: vec![Op::Open { path, filter: None }, Op::RecalculateHard],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: format!("A1:A{}", FORMULAS.len()),
        }],
    };
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(45_000.0),
            all: true,
        },
    )?;
    let mut found = Vec::new();
    for (row, line) in observed.reads[0].cells.iter().enumerate() {
        let pos = CellPos {
            row: u32::try_from(row)?,
            col: 0,
        };
        let (ours, theirs) = (model_cell(&workbook, "S1", pos), oracle_cell(&line[0]));
        if ours != theirs {
            found.push(format!(
                "{}{}: {}: oracle {theirs}, model {ours}",
                column_letters(0),
                row + 1,
                FORMULAS[row]
            ));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
