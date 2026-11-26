//! The text of the formulas of a sheet, each cell on its own.

use std::borrow::Cow;
use std::collections::HashMap;

use sheetrs_core::{CellPos, FormulaGrammar, FormulaRef, SheetView, Workbook};
use sheetrs_formula::ast::{Expr, Kind};
use sheetrs_formula::{Context, Dialect, parse, print, shift};

use crate::Error;

/// The grammar that the formulas of the workbook are written in.
pub(crate) fn dialect(workbook: &Workbook) -> Dialect {
    match workbook.formula_grammar() {
        FormulaGrammar::OpenFormula => Dialect::OpenFormula,
        FormulaGrammar::Ooxml | FormulaGrammar::Native => Dialect::Ooxml,
    }
}

/// The text of a formula without the `of:=` that ODS gives it.
pub(crate) fn body(dialect: Dialect, text: &str) -> Option<&str> {
    match dialect {
        Dialect::Ooxml => Some(text),
        Dialect::OpenFormula => text.strip_prefix("of:="),
    }
}

/// The expression with the `#REF!` that stands alone read as the error of a reference that is not
/// there, as a deletion leaves it in the formulas it writes, and not as a name that is not found.
/// A formula that went through two deletions is read the second time as the first one left it.
pub(crate) fn keep_reference_errors(mut expression: Expr) -> Expr {
    fn walk(expression: &mut Expr) {
        match &mut expression.kind {
            Kind::Error(text) if text == "#REF!" => expression.kind = Kind::ReferenceError(None),
            Kind::Call { arguments, .. } => {
                for argument in arguments {
                    walk(&mut argument.value);
                }
            }
            Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => walk(inner),
            Kind::Binary { left, right, .. } => {
                walk(left);
                walk(right);
            }
            Kind::Array(rows, _) => {
                for (item, _) in rows.iter_mut().flatten() {
                    walk(item);
                }
            }
            _ => {}
        }
    }
    walk(&mut expression);
    expression
}

/// The text of a formula from its expression, with the prefix of its grammar.
pub(crate) fn text_of(dialect: Dialect, expression: &Expr) -> String {
    let written = print(expression, dialect);
    match dialect {
        Dialect::Ooxml => written,
        Dialect::OpenFormula => format!("of:={written}"),
    }
}

/// Reads the formulas of a sheet as text cell by cell, the shared ones written out.
pub(crate) struct Reader<'a> {
    dialect: Dialect,
    names: &'a [&'a str],
    groups: HashMap<u32, Option<Expr>>,
}

impl<'a> Reader<'a> {
    pub(crate) fn new(dialect: Dialect, names: &'a [&'a str]) -> Self {
        Self {
            dialect,
            names,
            groups: HashMap::new(),
        }
    }

    /// The text of the formula of the cell at `pos`, and whether it was shared.
    pub(crate) fn text(
        &mut self,
        view: &SheetView<'_>,
        pos: CellPos,
        formula: FormulaRef<'_>,
    ) -> Option<(String, bool)> {
        self.text_in(view, pos, formula)
            .map(|(text, shared)| (text.into_owned(), shared))
    }

    /// Like [`Reader::text`], borrowing the text of a formula that is not shared.
    pub(crate) fn text_in<'t>(
        &mut self,
        view: &SheetView<'_>,
        pos: CellPos,
        formula: FormulaRef<'t>,
    ) -> Option<(Cow<'t, str>, bool)> {
        match formula {
            FormulaRef::Text(text) => Some((Cow::Borrowed(text), false)),
            FormulaRef::Shared { index } => {
                let anchor = view.shared_anchor(index)?;
                let (dialect, names) = (self.dialect, self.names);
                let base = self.groups.entry(index).or_insert_with(|| {
                    let FormulaRef::Text(text) = view.get(anchor)?.formula? else {
                        return None;
                    };
                    parse(body(dialect, text)?, dialect, Context { names }).ok()
                });
                let moved = shift(
                    base.as_ref()?,
                    i64::from(pos.row) - i64::from(anchor.row),
                    i64::from(pos.col) - i64::from(anchor.col),
                );
                Some((Cow::Owned(text_of(dialect, &moved)), true))
            }
        }
    }
}

/// The number of columns whose shared formulas [`unshare`] reads before it writes them out.
const UNSHARE_BATCH_COLUMNS: u32 = 16;

/// Writes out the shared formulas of the sheet at index `index` as the text of each cell, so that
/// no cell depends on the text of another one. When one of them cannot be read it stops with an
/// error, and the cells written out until then hold the formula they held. The texts of a batch of
/// columns wait in one buffer, so the operation holds at most one batch on top of the formula
/// texts, instead of a `String` for each of the hundreds of thousands of members of a sheet.
pub(crate) fn unshare(workbook: &mut Workbook, index: usize) -> Result<(), Error> {
    let dialect = dialect(workbook);
    let names: Vec<String> = workbook
        .names()
        .iter()
        .map(|name| name.name.clone())
        .collect();
    let name_refs: Vec<&str> = names.iter().map(String::as_str).collect();
    let extent = workbook
        .sheets()
        .nth(index)
        .ok_or_else(|| Error::NoSuchSheet(String::new()))?
        .extent();
    let mut reader = Reader::new(dialect, &name_refs);
    // The texts of a batch and, for each cell, where its text ends.
    let mut texts = String::new();
    let mut members = Vec::new();
    if let Some((first, last)) = extent {
        for from in (first.col..=last.col).step_by(UNSHARE_BATCH_COLUMNS as usize) {
            let to = from.saturating_add(UNSHARE_BATCH_COLUMNS - 1).min(last.col);
            let view = workbook
                .sheets()
                .nth(index)
                .expect("the sheet was found for its extent");
            texts.clear();
            members.clear();
            for (pos, cell) in view.cells_in(
                CellPos { row: 0, col: from },
                CellPos {
                    row: u32::MAX,
                    col: to,
                },
            ) {
                let Some(formula @ FormulaRef::Shared { .. }) = cell.formula else {
                    continue;
                };
                let (text, _) = reader
                    .text(&view, pos, formula)
                    .ok_or(Error::SharedFormula)?;
                texts.push_str(&text);
                members.push((pos, texts.len()));
            }
            let mut start = 0;
            for &(pos, end) in &members {
                workbook.set_formula_text(index, pos, &texts[start..end], false)?;
                start = end;
            }
        }
    }
    workbook.drop_shared_groups(index)?;
    Ok(())
}
