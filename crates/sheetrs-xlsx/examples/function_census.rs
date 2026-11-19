//! Counts the functions the formulas of XLSX workbooks call:
//! `function_census <workbook>...` prints, for each function, the number of workbooks that call it
//! and the number of cells whose formula calls it, separated by tabs, most used first.

use std::collections::{BTreeMap, BTreeSet};
use std::fs::File;

use sheetrs_core::{FormulaRef, Workbook};
use sheetrs_formula::ast::{Expr, Function, Kind};
use sheetrs_formula::{Context, Dialect, parse};

fn walk(expression: &Expr, found: &mut BTreeSet<String>) {
    match &expression.kind {
        Kind::Call {
            function,
            arguments,
            ..
        } => {
            let name = match function {
                Function::Known(name) => name.clone(),
                Function::UserDefined(name) => format!("(user) {name}"),
                Function::Unknown(name) => format!("(unknown) {name}"),
            };
            found.insert(name);
            for argument in arguments {
                walk(&argument.value, found);
            }
        }
        Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => {
            walk(inner, found);
        }
        Kind::Binary { left, right, .. } => {
            walk(left, found);
            walk(right, found);
        }
        Kind::Array(rows, _) => {
            for (item, _) in rows.iter().flatten() {
                walk(item, found);
            }
        }
        _ => {}
    }
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut books: BTreeMap<String, usize> = BTreeMap::new();
    let mut cells: BTreeMap<String, usize> = BTreeMap::new();
    let mut unread = 0_usize;
    for path in std::env::args().skip(1) {
        let workbook: Workbook = sheetrs_xlsx::read(File::open(path)?)?;
        let names: Vec<&str> = workbook.names().iter().map(|n| n.name.as_str()).collect();
        let context = Context { names: &names };
        let mut in_book = BTreeSet::new();
        let mut per_text: BTreeMap<&str, usize> = BTreeMap::new();
        for sheet in workbook.sheets() {
            for (_, cell) in sheet.cells_by_column() {
                let text = match cell.formula {
                    Some(FormulaRef::Text(text)) => Some(text),
                    Some(FormulaRef::Shared { index }) => sheet
                        .shared_anchor(index)
                        .and_then(|anchor| sheet.get(anchor))
                        .and_then(|anchor| match anchor.formula {
                            Some(FormulaRef::Text(text)) => Some(text),
                            _ => None,
                        }),
                    None => None,
                };
                if let Some(text) = text {
                    *per_text.entry(text).or_default() += 1;
                }
            }
        }
        for (text, count) in per_text {
            let mut found = BTreeSet::new();
            match parse(text, Dialect::Ooxml, context) {
                Ok(expression) => walk(&expression, &mut found),
                Err(_) => unread += count,
            }
            for name in found {
                *cells.entry(name.clone()).or_default() += count;
                in_book.insert(name);
            }
        }
        for name in in_book {
            *books.entry(name).or_default() += 1;
        }
    }
    let mut rows: Vec<(&String, &usize)> = cells.iter().collect();
    rows.sort_by(|a, b| b.1.cmp(a.1).then(a.0.cmp(b.0)));
    for (name, count) in rows {
        println!("{name}\t{}\t{count}", books[name]);
    }
    eprintln!("cells whose formula is not read: {unread}");
    Ok(())
}
