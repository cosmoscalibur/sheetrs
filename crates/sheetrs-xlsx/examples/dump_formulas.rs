//! Prints the formula of every cell of an XLSX workbook, written as `LibreOffice` writes it:
//! `dump_formulas <workbook>` prints `sheet`, `row`, `column` and the formula, separated by tabs.

use std::fs::File;
use std::io::{BufWriter, Write};

use sheetrs_core::{FormulaRef, SheetView, Workbook};
use sheetrs_formula::{Context, Dialect, parse, print, shift};

fn formula_text(
    sheet: SheetView<'_>,
    pos: sheetrs_core::CellPos,
    formula: FormulaRef<'_>,
    context: Context<'_>,
) -> Option<String> {
    let (text, rows, columns) = match formula {
        FormulaRef::Text(text) => (text, 0, 0),
        FormulaRef::Shared { index } => {
            let anchor = sheet.shared_anchor(index)?;
            let FormulaRef::Text(text) = sheet.get(anchor)?.formula? else {
                return None;
            };
            (
                text,
                i64::from(pos.row) - i64::from(anchor.row),
                i64::from(pos.col) - i64::from(anchor.col),
            )
        }
    };
    Some(match parse(text, Dialect::Ooxml, context) {
        Ok(expression) => print(&shift(&expression, rows, columns), Dialect::Ooxml),
        Err(_) => text.to_owned(),
    })
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let path = std::env::args()
        .nth(1)
        .ok_or("usage: dump_formulas <workbook>")?;
    let workbook: Workbook = sheetrs_xlsx::read(File::open(path)?)?;
    let names: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let mut out = BufWriter::new(std::io::stdout().lock());
    for (index, sheet) in workbook.sheets().enumerate() {
        for (pos, cell) in sheet.cells_by_column() {
            let text = cell
                .formula
                .and_then(|formula| formula_text(sheet, pos, formula, context));
            if let Some(text) = text {
                writeln!(
                    out,
                    "{index}\t{}\t{}\t{}",
                    pos.row,
                    pos.col,
                    text.replace('\n', "\\n").replace('\r', "\\r")
                )?;
            }
        }
    }
    Ok(())
}
