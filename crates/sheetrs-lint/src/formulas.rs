//! The formulas of a workbook as the rules read them: each one as text in the grammar of XLSX with its `=`,
//! whatever the file wrote, so that the counts of the rules do not depend on the format.

use std::collections::HashMap;

use sheetrs_core::{CellPos, FormulaGrammar, FormulaRef, Workbook};
use sheetrs_formula::ast::Expr;
use sheetrs_formula::{Context, Dialect, parse, print, shift};

/// Calls `visit` with the sheet, the place and the text of each formula: the text in the grammar of XLSX when the model
/// reads the formula, and the text as the file wrote it, with its `=`, when it does not, because the rules that
/// read text exist to catch what is badly written.
pub(crate) fn each(workbook: &Workbook, mut visit: impl FnMut(usize, CellPos, &str)) {
    each_entry(workbook, |sheet, pos, tree, raw| match tree {
        Some((_, text)) => visit(sheet, pos, text),
        None => visit(sheet, pos, &format!("={raw}")),
    });
}

/// Like [`each`], with the tree of the formula too, for the formulas that the model reads.
pub(crate) fn each_tree(workbook: &Workbook, mut visit: impl FnMut(usize, CellPos, &Expr, &str)) {
    each_entry(workbook, |sheet, pos, tree, _| {
        if let Some((expression, text)) = tree {
            visit(sheet, pos, expression, text);
        }
    });
}

/// Calls `visit` with the sheet, the place, the tree and the text of the formula when the model reads it, and its text
/// as the file wrote it, without `of:=`.
fn each_entry(
    workbook: &Workbook,
    mut visit: impl FnMut(usize, CellPos, Option<(&Expr, &str)>, &str),
) {
    let dialect = match workbook.formula_grammar() {
        FormulaGrammar::OpenFormula => Dialect::OpenFormula,
        FormulaGrammar::Ooxml | FormulaGrammar::Native => Dialect::Ooxml,
    };
    let names: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let body = |text: &str| -> Option<Expr> {
        parse(
            unprefixed(dialect, text)?,
            dialect,
            Context { names: &names },
        )
        .ok()
    };
    for (sheet, view) in workbook.sheets().enumerate() {
        let mut groups: HashMap<u32, Option<(Expr, CellPos)>> = HashMap::new();
        for (pos, cell) in view.cells() {
            let (expression, raw) = match cell.formula {
                None => continue,
                Some(FormulaRef::Text(text)) => (body(text), text),
                Some(FormulaRef::Shared { index }) => {
                    let anchor = view.shared_anchor(index);
                    let raw = match anchor.and_then(|anchor| view.get(anchor)?.formula) {
                        Some(FormulaRef::Text(text)) => text,
                        _ => "",
                    };
                    let shifted = groups
                        .entry(index)
                        .or_insert_with(|| Some((body(raw)?, anchor?)))
                        .as_ref()
                        .map(|(base, anchor)| {
                            shift(
                                base,
                                i64::from(pos.row) - i64::from(anchor.row),
                                i64::from(pos.col) - i64::from(anchor.col),
                            )
                        });
                    (shifted, raw)
                }
            };
            let raw = unprefixed(dialect, raw).unwrap_or(raw);
            match expression {
                Some(expression) => {
                    let text = format!("={}", print(&expression, Dialect::Ooxml));
                    visit(sheet, pos, Some((&expression, &text)), raw);
                }
                None => visit(sheet, pos, None, raw),
            }
        }
    }
}

/// The text of a formula without the prefix that ODS gives it.
fn unprefixed(dialect: Dialect, text: &str) -> Option<&str> {
    match dialect {
        Dialect::Ooxml => Some(text),
        Dialect::OpenFormula => text.strip_prefix("of:="),
    }
}

/// Calls `visit` with `expression` and with every expression inside it, each before what it holds, in the order
/// of the text.
pub(crate) fn walk<'a>(expression: &'a Expr, visit: &mut impl FnMut(&'a Expr)) {
    use sheetrs_formula::ast::Kind;
    visit(expression);
    match &expression.kind {
        Kind::Call { arguments, .. } => {
            for argument in arguments {
                walk(&argument.value, visit);
            }
        }
        Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => {
            walk(inner, visit);
        }
        Kind::Binary { left, right, .. } => {
            walk(left, visit);
            walk(right, visit);
        }
        Kind::Array(rows, _) => {
            for (item, _) in rows.iter().flatten() {
                walk(item, visit);
            }
        }
        _ => {}
    }
}

/// The text with what is inside string literals and quoted sheet names replaced by spaces, the quotes kept, so that
/// what is left is code.
pub(crate) fn mask_quoted(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut quote: Option<char> = None;
    for character in text.chars() {
        match quote {
            Some(open) if character == open => {
                out.push(character);
                quote = None;
            }
            Some(_) => out.push(' '),
            None => {
                out.push(character);
                if character == '"' || character == '\'' {
                    quote = Some(character);
                }
            }
        }
    }
    out
}
