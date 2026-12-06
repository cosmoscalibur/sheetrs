//! The circular references of a workbook, read without calculating it: the clusters of formulas that read each other,
//! the hidden ones included.

use sheetrs_calc::find_circular_references;
use sheetrs_core::{ErrorKind, ValueRef, Workbook};

use crate::groups::text;
use crate::{Config, Rule, RuleId, Scope, Severity, Violation};

/// The texts of the errors that the office gives to a formula that reads itself and to one that does not converge.
const LOOP_ERRORS: &[&str] = &["Err:522", "Err:523"];

/// `perfectxl/circular-reference`: formulas that read each other, directly or through others, a risk. `PerfectXL` finds
/// the visible circular references and the hidden ones, those that only close when a branch is taken (`=IF(D4>0,100,E4)`
/// in `E4`), and it does so with iterative calculation on too, so the rule reads the formulas and not the values: a
/// formula reads the cells its text names, in every branch, and a cluster of formulas that read each other is one
/// circular reference whatever the cache says. One violation for each cluster, at its first formula (by sheet, row and
/// column), with the formulas it has, the sheets it spans and how many of them cache the error of a loop (`Err:522`
/// or `Err:523`: the executed case; Excel stores the last number instead). Read-only: it costs the graph of the reads
/// of the workbook, which a calculation builds first.
pub struct CircularReference;

impl Rule for CircularReference {
    fn id(&self) -> RuleId {
        "perfectxl/circular-reference"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for group in find_circular_references(workbook) {
            let Some(&(sheet, first)) = group.first() else {
                continue;
            };
            let sheets = {
                let mut seen: Vec<usize> = group.iter().map(|(sheet, _)| *sheet).collect();
                seen.dedup();
                seen.len()
            };
            let cached = group
                .iter()
                .filter(|(sheet, pos)| {
                    workbook.sheets().nth(*sheet).is_some_and(|view| {
                        matches!(
                            view.get(*pos).map(|cell| cell.value),
                            Some(ValueRef::Error(ErrorKind::Other(text))) if LOOP_ERRORS.contains(&&*text)
                        )
                    })
                })
                .count();
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Cell(sheet, first),
                severity: Severity::Risk,
                message: format!(
                    "Circular reference of {} formulas from {} on {} sheet(s); {cached} cache a loop error.",
                    group.len(),
                    text(first, first),
                    sheets
                ),
            });
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellPos, Formula, Value};

    use super::*;
    use crate::Linter;

    fn found(cells: &[(u32, u32, &str, Value)], rule: &str) -> Vec<(Severity, String)> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        for (row, col, text, value) in cells {
            sheet
                .set(
                    CellPos {
                        row: *row,
                        col: *col,
                    },
                    &Cell {
                        value: value.clone(),
                        formula: Some(Formula::Text((*text).to_owned())),
                        stale: false,
                    },
                )
                .expect("cell");
        }
        sheet.finish();
        Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == rule)
            .map(|violation| (violation.severity, violation.message.clone()))
            .collect()
    }

    fn loop_error() -> Value {
        Value::Error(ErrorKind::Other("Err:522".into()))
    }

    #[test]
    fn a_cluster_is_one_risk_with_or_without_the_error_in_the_cache() {
        let with = [(0, 0, "B1", loop_error()), (0, 1, "A1", loop_error())];
        assert_eq!(
            found(&with, "perfectxl/circular-reference"),
            [(
                Severity::Risk,
                "Circular reference of 2 formulas from A1 on 1 sheet(s); 2 cache a loop error."
                    .to_owned()
            )]
        );
        let without = [
            (0, 0, "B1", Value::Number(0.0)),
            (0, 1, "A1", Value::Number(0.0)),
        ];
        assert_eq!(
            found(&without, "perfectxl/circular-reference"),
            [(
                Severity::Risk,
                "Circular reference of 2 formulas from A1 on 1 sheet(s); 0 cache a loop error."
                    .to_owned()
            )]
        );
    }

    #[test]
    fn a_hidden_circular_reference_in_a_branch_that_is_not_taken_is_reported() {
        // `=IF(D4>0,100,E4)` in E4 with D4 above zero: the loop is there and no error was ever calculated.
        let hidden = [(3, 4, "IF(D4>0,100,E4)", Value::Number(100.0))];
        assert_eq!(
            found(&hidden, "perfectxl/circular-reference"),
            [(
                Severity::Risk,
                "Circular reference of 1 formulas from E4 on 1 sheet(s); 0 cache a loop error."
                    .to_owned()
            )]
        );
    }

    #[test]
    fn formulas_that_do_not_read_each_other_are_no_circular_reference() {
        let cells = [
            (0, 0, "B1", Value::Number(1.0)),
            (0, 1, "1+1", Value::Number(2.0)),
        ];
        assert_eq!(found(&cells, "perfectxl/circular-reference"), []);
    }
}
