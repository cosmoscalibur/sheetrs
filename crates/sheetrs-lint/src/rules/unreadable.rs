//! `sheetrs/unreadable-formula`: a rule of the project. A formula that the model cannot read does not calculate what
//! its text says, and the rules that read the tree of a formula pass over it, so it is reported by itself.

use sheetrs_core::{FormulaGrammar, Workbook};
use sheetrs_formula::{Context, Dialect, parse, print, restore_formula, shift};

use crate::{Config, FormulaCell, Rule, RuleId, Scope, Severity, Violation};

/// `sheetrs/unreadable-formula`: a formula that the model cannot read, a risk, one violation for each cell. When
/// `LibreOffice` reads the text once its open brace and parentheses are closed, the message gives that text, in the grammar of
/// XLSX and moved to the cell when the formula is shared.
#[derive(Default)]
pub struct UnreadableFormula {
    /// The grammar of the formulas of the workbook.
    open_formula: bool,
    /// The defined names of the workbook.
    names: Vec<String>,
    /// The names of the sheets of the workbook.
    sheets: Vec<String>,
}

impl Rule for UnreadableFormula {
    fn id(&self) -> RuleId {
        "sheetrs/unreadable-formula"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, _: &mut Vec<Violation>) {
        self.open_formula = workbook.formula_grammar() == FormulaGrammar::OpenFormula;
        self.names = workbook
            .names()
            .iter()
            .map(|name| name.name.clone())
            .collect();
        self.sheets = workbook
            .sheets()
            .map(|view| view.name().to_owned())
            .collect();
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, found: &mut Vec<Violation>) {
        let restored = self.restore(formula);
        if formula.tree.is_some() && restored.is_none() {
            return;
        }
        let message = match restored {
            Some(restored) => format!(
                "The formula {} cannot be read; LibreOffice reads it as {restored}.",
                formula.text
            ),
            None => format!("The formula {} cannot be read.", formula.text),
        };
        found.push(Violation {
            rule: self.id(),
            scope: Scope::Cell(formula.sheet, formula.pos),
            severity: Severity::Risk,
            message,
        });
    }
}

impl UnreadableFormula {
    /// The text that `LibreOffice` reads for `formula`, in the grammar of XLSX, when the model reads it too: the text
    /// itself when it is already that, else the tree printed, which moves a shared formula to its cell.
    fn restore(&self, formula: &FormulaCell<'_>) -> Option<String> {
        let dialect = if self.open_formula {
            Dialect::OpenFormula
        } else {
            Dialect::Ooxml
        };
        let names: Vec<&str> = self.names.iter().map(String::as_str).collect();
        let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
        let restored = restore_formula(formula.text)?;
        let tree = parse(
            &restored,
            dialect,
            Context {
                names: &names,
                sheets: Some(&sheets),
            },
        )
        .ok()?;
        if dialect == Dialect::Ooxml && formula.pos == formula.origin {
            return Some(restored);
        }
        let moved = shift(
            &tree,
            i64::from(formula.pos.row) - i64::from(formula.origin.row),
            i64::from(formula.pos.col) - i64::from(formula.origin.col),
        );
        Some(format!("={}", print(&moved, Dialect::Ooxml)))
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellPos, Formula, Value};

    use super::*;
    use crate::Linter;

    fn found(formulas: &[(u32, &str)]) -> Vec<(Scope, String)> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        for (row, text) in formulas {
            sheet
                .set(
                    CellPos { row: *row, col: 1 },
                    &Cell {
                        value: Value::Number(0.0),
                        formula: Some(Formula::Text((*text).to_owned())),
                        stale: false,
                    },
                )
                .expect("cell");
        }
        sheet.finish();
        Linter::new(Config::default())
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == "sheetrs/unreadable-formula")
            .map(|violation| (violation.scope, violation.message.clone()))
            .collect()
    }

    #[test]
    fn an_unreadable_formula_is_reported_with_what_the_office_reads() {
        let cell = |row| Scope::Cell(0, CellPos { row, col: 1 });
        assert_eq!(
            found(&[
                (0, "SUM(A20:A22"),
                (1, "A20+"),
                (2, "SUM(A1:A2)"),
                (3, "IF(A20>0,\"a(\",A21"),
                (4, "ROUND(A20+"),
                (5, "A20))"),
                (6, "SUM("),
                (7, "SUM(A20:A22,)"),
                (8, "A20 A21"),
            ]),
            [
                (
                    cell(0),
                    "The formula =SUM(A20:A22 cannot be read; LibreOffice reads it as =SUM(A20:A22)."
                        .to_owned()
                ),
                (cell(1), "The formula =A20+ cannot be read.".to_owned()),
                (
                    cell(3),
                    "The formula =IF(A20>0,\"a(\",A21 cannot be read; LibreOffice reads it as =IF(A20>0,\"a(\",A21)."
                        .to_owned()
                ),
                (cell(4), "The formula =ROUND(A20+ cannot be read.".to_owned()),
                (cell(5), "The formula =A20)) cannot be read.".to_owned()),
                (
                    cell(6),
                    "The formula =SUM( cannot be read; LibreOffice reads it as =SUM().".to_owned()
                ),
            ]
        );
    }

    /// The messages of the rule of the unreadable formula for `workbook`.
    fn unreadable_messages(workbook: &Workbook) -> Vec<String> {
        Linter::new(Config::default())
            .lint(workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == "sheetrs/unreadable-formula")
            .map(|violation| violation.message.clone())
            .collect()
    }

    /// A sheet whose cells B1 and B2 are an anchor `SUM(A20:A22` and a shared member of it.
    fn shared_workbook() -> Workbook {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        let anchor = CellPos { row: 0, col: 1 };
        sheet.set_shared_anchor(0, anchor);
        for row in 0..2 {
            let formula = if row == 0 {
                Formula::Text("SUM(A20:A22".to_owned())
            } else {
                Formula::Shared { index: 0 }
            };
            sheet
                .set(
                    CellPos { row, col: 1 },
                    &Cell {
                        value: Value::Number(0.0),
                        formula: Some(formula),
                        stale: false,
                    },
                )
                .expect("cell");
        }
        sheet.finish();
        workbook
    }

    /// A workbook of the grammar of ODS whose cell B1 is `SUM([.A20:.A22];[$S1.A1]`.
    fn open_formula_workbook() -> Workbook {
        let anchor = CellPos { row: 0, col: 1 };
        let mut ods = Workbook::new();
        ods.set_formula_grammar(FormulaGrammar::OpenFormula);
        let mut sheet = ods.sheet_builder("S1");
        sheet
            .set(
                anchor,
                &Cell {
                    value: Value::Number(0.0),
                    formula: Some(Formula::Text("of:=SUM([.A20:.A22];[$S1.A1]".to_owned())),
                    stale: false,
                },
            )
            .expect("cell");
        sheet.finish();
        ods
    }

    #[test]
    fn a_shared_formula_is_restored_at_each_cell() {
        assert_eq!(
            unreadable_messages(&shared_workbook()),
            [
                "The formula =SUM(A20:A22 cannot be read; LibreOffice reads it as =SUM(A20:A22).",
                "The formula =SUM(A20:A22 cannot be read; LibreOffice reads it as =SUM(A21:A23).",
            ]
        );
    }

    #[test]
    fn an_ods_formula_is_restored_in_the_grammar_of_xlsx() {
        assert_eq!(
            unreadable_messages(&open_formula_workbook()),
            [
                "The formula =SUM([.A20:.A22];[$S1.A1] cannot be read; LibreOffice reads it as =SUM(A20:A22,'S1'!A1)."
            ]
        );
    }

    #[test]
    fn a_formula_with_a_parenthesis_open_is_read_by_the_other_rules() {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        sheet
            .set(
                CellPos { row: 0, col: 1 },
                &Cell {
                    value: Value::Number(0.0),
                    formula: Some(Formula::Text("SUM(A1*1.19".to_owned())),
                    stale: false,
                },
            )
            .expect("cell");
        sheet.finish();
        let report = Linter::new(Config::default()).lint(&workbook);
        let rules: Vec<_> = report
            .violations()
            .iter()
            .map(|violation| violation.rule)
            .collect();
        assert!(rules.contains(&"sheetrs/unreadable-formula"), "{rules:?}");
        assert!(
            rules.iter().any(|rule| rule.contains("hardcoded")),
            "{rules:?}"
        );
    }
}
