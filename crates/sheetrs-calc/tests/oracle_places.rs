//! A formula that names a cell only for its place is calculated again when the cell changes, in the
//! oracle and in the engine: the cached value of the package is replaced and the formula that reads
//! another cell keeps it.

use std::collections::BTreeMap;
use std::io::Cursor;

use sheetrs_calc::{Clock, Dependencies};
use sheetrs_core::CellPos;
use sheetrs_testkit::case::{Case, CellInput, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;
use sheetrs_testkit::stale::{Book, Content, model_cell, oracle_cell, package};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn position_readers_calculate_as_the_oracle_after_a_cell_changes() -> TestResult {
    let formulas = [
        "ROW(A5)",
        "COLUMN(A5)",
        "ROWS(A5:C6)",
        "COLUMNS(A5:C6)",
        "_xlfn.ISFORMULA(A5)",
        "_xlfn.FORMULATEXT(A5)",
        "SUM(D1)",
    ];
    let cells: Vec<(String, Content<'static>)> =
        std::iter::once(("A5".to_owned(), Content::Number(1.0)))
            .chain(
                (1_u32..)
                    .zip(formulas)
                    .map(|(row, text)| (format!("B{row}"), Content::Formula(text))),
            )
            .collect();
    let view: Vec<(&str, Content<'static>)> = cells
        .iter()
        .map(|(address, content)| (address.as_str(), *content))
        .collect();
    let bytes = package(&Book {
        generator: Some("Microsoft Excel"),
        sheets: &[("S1", &view)],
        names: &[],
    })?;
    let path = format!("{DIR}/position_readers.xlsx");
    std::fs::write(&path, &bytes)?;
    let case = Case {
        name: "position_readers".to_owned(),
        sheets: vec![SheetSpec {
            name: "Dummy".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: vec![
            Op::Open { path, filter: None },
            Op::SetCells {
                sheet: "S1".to_owned(),
                cells: BTreeMap::from([("A5".to_owned(), CellInput::Text("=1+1".to_owned()))]),
            },
        ],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: format!("B1:B{}", formulas.len()),
        }],
    };
    let observed = oracle::run(&[case])?.into_observed()?.remove(0);
    let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    let changed = CellPos { row: 4, col: 0 };
    workbook.set_formula_text(0, changed, "1+1", false)?;
    Dependencies::of(&workbook).recalculate_changed(
        &mut workbook,
        &[(0, changed, changed)],
        Clock::Fixed(45_000.0),
    )?;
    let mut found = Vec::new();
    for (row, line) in observed.reads[0].cells.iter().enumerate() {
        let pos = CellPos {
            row: u32::try_from(row)?,
            col: 1,
        };
        let (ours, theirs) = (model_cell(&workbook, "S1", pos), oracle_cell(&line[0]));
        if ours != theirs {
            found.push(format!("{}: oracle {theirs}, model {ours}", formulas[row]));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
