//! Counts the functions the formulas of XLSX workbooks call:
//! `function_census [--inside <FUNCTION>] <workbook>...` prints, for each function, the number of
//! workbooks that call it and the number of cells whose formula calls it, separated by tabs, most
//! used first. With `--inside`, it counts the functions and operators that appear in the arguments
//! of that function instead.

use std::collections::{BTreeMap, BTreeSet};
use std::fs::File;

use sheetrs_core::{FormulaRef, Workbook};
use sheetrs_formula::ast::{Expr, Function, Kind};
use sheetrs_formula::{Context, Dialect, parse};

fn walk(expression: &Expr, found: &mut BTreeSet<String>, inside: Option<&str>, within: bool) {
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
            let entering = inside.is_some_and(|wanted| wanted == name);
            if inside.is_none() {
                found.insert(name);
            } else if within {
                found.insert(format!("call {name}"));
            }
            for argument in arguments {
                walk(&argument.value, found, inside, within || entering);
            }
        }
        Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => {
            if inside.is_some() && within {
                found.insert(
                    match expression.kind {
                        Kind::Unary(..) => "unary",
                        Kind::Percent(..) => "percent",
                        _ => "group",
                    }
                    .to_owned(),
                );
            }
            walk(inner, found, inside, within);
        }
        Kind::Chain { first, links } => {
            walk(first, found, inside, within);
            for link in links {
                if inside.is_some() && within {
                    found.insert(format!("operator {:?}", link.operator));
                }
                walk(&link.operand, found, inside, within);
            }
        }
        Kind::Array(rows, _) => {
            for (item, _) in rows.iter().flatten() {
                walk(item, found, inside, within);
            }
        }
        Kind::Reference(_) if inside.is_some() && within => {
            found.insert("reference".to_owned());
        }
        Kind::Name { .. } if inside.is_some() && within => {
            found.insert("name".to_owned());
        }
        _ => {}
    }
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut books: BTreeMap<String, usize> = BTreeMap::new();
    let mut cells: BTreeMap<String, usize> = BTreeMap::new();
    let mut unread = 0_usize;
    let mut arguments: Vec<String> = std::env::args().skip(1).collect();
    let inside = if arguments.first().map(String::as_str) == Some("--inside") {
        arguments.remove(0);
        if arguments.is_empty() {
            return Err("--inside needs the name of a function".into());
        }
        Some(arguments.remove(0))
    } else {
        None
    };
    for path in arguments {
        let workbook: Workbook = sheetrs_xlsx::read(File::open(path)?)?;
        let names: Vec<&str> = workbook.names().iter().map(|n| n.name.as_str()).collect();
        let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
        let context = Context {
            names: &names,
            sheets: Some(&sheets),
        };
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
                Ok(expression) => walk(&expression, &mut found, inside.as_deref(), false),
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
