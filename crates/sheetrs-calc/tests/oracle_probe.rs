//! A tool to ask the oracle for the bits of formulas, to try an algorithm against them offline. It
//! reads the formulas (grammar of the oracle, one per line; a line `CELL<TAB>content` sets a cell of the sheet
//! and its value is reported) from the file that `SHEETRS_PROBE_IN` names
//! and writes `formula`, a tab and the result (`n:` and the hexadecimal bits of a number, `e:` and an
//! error, `s:` and a text) to the file that `SHEETRS_PROBE_OUT` names. It checks nothing of the engine.

use std::collections::BTreeMap;
use std::fmt::Write as _;

use sheetrs_testkit::case::{Case, CellInput, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;
use sheetrs_testkit::stale::oracle_cell;

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn probe_formulas() -> Result<(), Box<dyn std::error::Error>> {
    let (Ok(input), Ok(output)) = (
        std::env::var("SHEETRS_PROBE_IN"),
        std::env::var("SHEETRS_PROBE_OUT"),
    ) else {
        return Ok(());
    };
    let formulas: Vec<String> = std::fs::read_to_string(input)?
        .lines()
        .filter(|line| !line.is_empty())
        .map(str::to_owned)
        .collect();
    let mut report = String::new();
    // Lines with a tab are cells of their own; the others are formulas in column A, in chunks.
    let (explicit, plain): (Vec<&String>, Vec<&String>) =
        formulas.iter().partition(|line| line.contains('\t'));
    if !explicit.is_empty() {
        let mut cells: BTreeMap<String, CellInput> = BTreeMap::new();
        let mut order = Vec::new();
        for line in &explicit {
            let (at, content) = line.split_once('\t').ok_or("cell")?;
            let input = content
                .parse::<f64>()
                .map_or_else(|_| CellInput::Text(content.to_owned()), CellInput::Number);
            cells.insert(at.to_owned(), input);
            order.push(at.to_owned());
        }
        let reads = order
            .iter()
            .map(|at| Read {
                sheet: "S1".to_owned(),
                range: at.clone(),
            })
            .collect();
        let case = Case {
            name: "probe_cells".to_owned(),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells,
            }],
            ops: vec![Op::RecalculateHard],
            reads,
        };
        let observed = oracle::run(&[case])?.into_observed()?.remove(0);
        for (at, read) in order.iter().zip(&observed.reads) {
            writeln!(report, "{at}\t{}", oracle_cell(&read.cells[0][0]))?;
        }
    }
    let formulas: Vec<String> = plain.into_iter().cloned().collect();
    for (index, chunk) in formulas.chunks(3000).enumerate() {
        let cells: BTreeMap<String, CellInput> = chunk
            .iter()
            .enumerate()
            .map(|(row, text)| (format!("A{}", row + 1), CellInput::Text(text.clone())))
            .collect();
        let case = Case {
            name: format!("probe{index}"),
            sheets: vec![SheetSpec {
                name: "S1".to_owned(),
                cells,
            }],
            ops: vec![Op::RecalculateHard],
            reads: vec![Read {
                sheet: "S1".to_owned(),
                range: format!("A1:A{}", chunk.len()),
            }],
        };
        let observed = oracle::run(&[case])?.into_observed()?.remove(0);
        for (text, line) in chunk.iter().zip(&observed.reads[0].cells) {
            writeln!(report, "{text}\t{}", oracle_cell(&line[0]))?;
        }
    }
    std::fs::write(output, report)?;
    Ok(())
}
