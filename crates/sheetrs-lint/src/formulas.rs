//! The formulas of a workbook as the rules read them: each one as text in the grammar of XLSX with its `=`,
//! whatever the file wrote, so that the counts of the rules do not depend on the format.

use std::collections::HashMap;

use sheetrs_core::{CellPos, FormulaGrammar, FormulaRef, Workbook};
use sheetrs_formula::ast::Expr;
use sheetrs_formula::{
    Context, Defined, Dialect, parse_as_loaded, parse_name_as_loaded, print, restore_formula, shift,
};

/// A formula of a workbook as the rules read it.
pub struct FormulaCell<'a> {
    /// The sheet, by index.
    pub sheet: usize,
    /// The cell.
    pub pos: CellPos,
    /// The cell whose text the file wrote for this formula: the cell itself, or the first cell of the shared formula
    /// that it belongs to, whose text is the one that `text` holds when the model does not read the formula.
    pub origin: CellPos,
    /// The tree, when the model reads the formula.
    pub tree: Option<&'a Expr>,
    /// The text with its `=`: in the grammar of XLSX when the model reads the formula, and as the file wrote it when
    /// it does not or its parentheses are left open, because the rules that read text exist to catch what is badly written.
    pub text: &'a str,
    /// The workbook the formula is in, for the checks that ask it about the formula (the documents it reads).
    pub workbook: &'a Workbook,
}

/// The names of `workbook` whose expressions can be read, as the walk of what a formula reads takes them.
pub(crate) fn defined_names(workbook: &Workbook) -> Vec<Defined> {
    let dialect = dialect_of(workbook);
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
    workbook
        .names()
        .iter()
        .filter_map(|name| {
            Some(Defined {
                name: name.name.clone(),
                scope: name.scope,
                base: name.base,
                expression: parse_name_as_loaded(&name.expression, dialect, context).ok()?,
            })
        })
        .collect()
}

/// The grammar of the formulas of `workbook`.
pub(crate) fn dialect_of(workbook: &Workbook) -> Dialect {
    match workbook.formula_grammar() {
        FormulaGrammar::OpenFormula => Dialect::OpenFormula,
        FormulaGrammar::Ooxml | FormulaGrammar::Native => Dialect::Ooxml,
    }
}

/// Calls `visit` with each formula of `workbook`, sheet by sheet and in the order of the cells of a sheet. Each
/// formula is parsed once and dropped after `visit` returns.
pub fn visit_formulas(workbook: &Workbook, mut visit: impl FnMut(&FormulaCell<'_>)) {
    let dialect = dialect_of(workbook);
    let names: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let body = |text: &str| -> Option<Expr> {
        parse_as_loaded(
            unprefixed(dialect, text)?,
            dialect,
            Context {
                names: &names,
                sheets: Some(&sheets),
            },
        )
        .ok()
    };
    for (sheet, view) in workbook.sheets().enumerate() {
        let mut groups: HashMap<u32, Option<(Expr, CellPos)>> = HashMap::new();
        for (pos, cell) in view.cells() {
            let (expression, raw, origin) = match cell.formula {
                None => continue,
                Some(FormulaRef::Text(text)) => (body(text), text, pos),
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
                    (shifted, raw, anchor.unwrap_or(pos))
                }
            };
            let written = unprefixed(dialect, raw).unwrap_or(raw);
            let text = match &expression {
                Some(expression) if restore_formula(written).is_none() => {
                    format!("={}", print(expression, Dialect::Ooxml))
                }
                _ => format!("={written}"),
            };
            visit(&FormulaCell {
                workbook,
                sheet,
                pos,
                origin,
                tree: expression.as_ref(),
                text: &text,
            });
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
        Kind::Chain { first, links } => {
            walk(first, visit);
            for link in links {
                walk(&link.operand, visit);
            }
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
