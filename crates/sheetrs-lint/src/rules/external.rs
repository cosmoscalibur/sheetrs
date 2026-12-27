//! The checks of `PerfectXL` about what the workbook reads from other workbooks, in formulas and in names.

use sheetrs_core::Workbook;

use crate::{Config, FormulaCell, Rule, RuleId, Scope, Severity, Violation};

/// The checks of `PerfectXL` over links to other workbooks, each its own rule: `perfectxl/formula-with-external-reference`
/// (an observation for a formula that reads another workbook, a weakness when it reads two or more documents) and
/// `perfectxl/defined-name-with-external-reference` (an observation for a name that does). The source says "two or more
/// external references" and the model gives the documents that a formula reads, each once, so two documents are the
/// count. Pivot tables and charts are not in the model.
pub struct ExternalReferences;

impl Rule for ExternalReferences {
    fn id(&self) -> RuleId {
        "perfectxl/formula-with-external-reference"
    }

    fn ids(&self) -> Vec<RuleId> {
        vec![
            "perfectxl/formula-with-external-reference",
            "perfectxl/defined-name-with-external-reference",
        ]
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        if workbook.external_links().is_empty() {
            return;
        }
        for name in workbook.names() {
            if !workbook.external_links_in(&name.expression).is_empty() {
                found.push(Violation {
                    rule: "perfectxl/defined-name-with-external-reference",
                    scope: Scope::Book,
                    severity: Severity::Observation,
                    message: format!("The defined name {} reads another workbook.", name.name),
                });
            }
        }
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, found: &mut Vec<Violation>) {
        if formula.workbook.external_links().is_empty() {
            return;
        }
        let documents = formula.workbook.external_links_in(formula.text).len();
        if documents > 0 {
            found.push(Violation {
                rule: "perfectxl/formula-with-external-reference",
                scope: Scope::Cell(formula.sheet, formula.pos),
                severity: if documents >= 2 {
                    Severity::Weakness
                } else {
                    Severity::Observation
                },
                message: format!("The formula reads {documents} other workbook(s)."),
            });
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellPos, Formula, NamedExpression, Value};

    use super::*;
    use crate::Linter;

    #[test]
    fn a_formula_and_a_name_that_read_other_workbooks_are_reported() {
        let mut workbook = Workbook::new();
        workbook.add_numbered_external_link(1, "a.xlsx");
        workbook.add_numbered_external_link(2, "b.xlsx");
        workbook.define_name(NamedExpression {
            name: "Rate".to_owned(),
            scope: None,
            expression: "[1]Sheet1!$A$1".to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
        let mut sheet = workbook.sheet_builder("Data");
        for (row, text) in [
            (0, "[1]Sheet1!A1+1"),
            (1, "[1]Sheet1!A1+[2]Sheet1!A1"),
            (2, "1+1"),
        ] {
            sheet
                .set(
                    CellPos { row, col: 0 },
                    &Cell {
                        value: Value::Number(0.0),
                        formula: Some(Formula::Text(text.to_owned())),
                        stale: false,
                    },
                )
                .expect("cell");
        }
        sheet.finish();
        let found: Vec<(&str, Severity)> = Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule.contains("external-reference"))
            .map(|violation| (violation.rule, violation.severity))
            .collect();
        assert_eq!(
            found,
            [
                (
                    "perfectxl/defined-name-with-external-reference",
                    Severity::Observation
                ),
                (
                    "perfectxl/formula-with-external-reference",
                    Severity::Observation
                ),
                (
                    "perfectxl/formula-with-external-reference",
                    Severity::Weakness
                ),
            ]
        );
    }
}
