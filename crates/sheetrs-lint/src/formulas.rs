//! The formulas of a workbook as the rules read them: each one as text in the grammar of XLSX with its `=`,
//! whatever the file wrote, so that the counts of the rules do not depend on the format.

use std::collections::HashMap;

use sheetrs_core::{CellPos, FormulaGrammar, FormulaRef, Workbook};
use sheetrs_formula::ast::Expr;
use sheetrs_formula::{Context, Dialect, parse, print, shift};

/// Calls `visit` with the sheet, the place and the text of each formula that the model can read. A formula whose
/// text is not read is not visited.
pub(crate) fn each(workbook: &Workbook, mut visit: impl FnMut(usize, CellPos, &str)) {
    each_tree(workbook, |sheet, pos, _, text| visit(sheet, pos, text));
}

/// Like [`each`], with the tree of the formula too.
pub(crate) fn each_tree(workbook: &Workbook, mut visit: impl FnMut(usize, CellPos, &Expr, &str)) {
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
        let body = match dialect {
            Dialect::Ooxml => text,
            Dialect::OpenFormula => text.strip_prefix("of:=")?,
        };
        parse(body, dialect, Context { names: &names }).ok()
    };
    for (sheet, view) in workbook.sheets().enumerate() {
        let mut groups: HashMap<u32, Option<(Expr, CellPos)>> = HashMap::new();
        for (pos, cell) in view.cells() {
            let expression = match cell.formula {
                None => continue,
                Some(FormulaRef::Text(text)) => body(text),
                Some(FormulaRef::Shared { index }) => groups
                    .entry(index)
                    .or_insert_with(|| {
                        let anchor = view.shared_anchor(index)?;
                        let Some(FormulaRef::Text(text)) = view.get(anchor)?.formula else {
                            return None;
                        };
                        Some((body(text)?, anchor))
                    })
                    .as_ref()
                    .map(|(base, anchor)| {
                        shift(
                            base,
                            i64::from(pos.row) - i64::from(anchor.row),
                            i64::from(pos.col) - i64::from(anchor.col),
                        )
                    }),
            };
            if let Some(expression) = expression {
                let text = format!("={}", print(&expression, Dialect::Ooxml));
                visit(sheet, pos, &expression, &text);
            }
        }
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
