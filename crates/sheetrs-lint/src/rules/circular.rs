//! The circular references of a workbook, read without calculating it: the cells that cache the error of a loop, and
//! the clusters of formulas that read each other whether or not a value was ever calculated.

use sheetrs_calc::find_circular_references;
use sheetrs_core::{ErrorKind, ValueRef, Workbook};

use crate::groups::{report, text};
use crate::{Config, Rule, RuleId, Scope, Severity, Violation};

/// The texts of the errors that the office gives to a formula that reads itself and to one that does not converge.
const LOOP_ERRORS: &[&str] = &["Err:522", "Err:523"];

/// `perfectxl/circular-reference`: a formula whose cached value is the error of a loop (`Err:522` or `Err:523`): the
/// reference was calculated and failed, a risk. The cells that touch are one violation of the sheet. The rule reads
/// the cache that the file holds and calculates nothing, so a workbook whose loop was never calculated, or whose
/// file does not store the error (Excel stores the last number), is reported by [`CircularCluster`].
pub struct CircularReference;

impl Rule for CircularReference {
    fn id(&self) -> RuleId {
        "perfectxl/circular-reference"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut cells = Vec::new();
        for (sheet, view) in workbook.sheets().enumerate() {
            for (pos, cell) in view.cells() {
                if cell.formula.is_some()
                    && matches!(
                        cell.value,
                        ValueRef::Error(ErrorKind::Other(text)) if LOOP_ERRORS.contains(&&*text)
                    )
                {
                    cells.push((sheet, pos));
                }
            }
        }
        report(found, self.id(), Severity::Risk, &cells, |place| {
            format!("Circular references in range: {place}")
        });
    }
}

/// `sheetrs/circular-cluster`: formulas that read each other, directly or through others, whatever the cache says. A
/// formula reads the cells its text names, in every branch, so the cluster is a loop that the values decide: it is
/// an error when the branch that closes it is taken, and an iteration, or a number that nothing recalculates, when it
/// is not. The risk is that the result depends on the values at calculation and not on the formulas. One violation for
/// each cluster, a weakness, at the first formula of the cluster (the first by sheet, row and column), with how many
/// formulas it has, over how many sheets, and how many of them cache a loop error. The rule is read-only and costs a
/// graph of the reads of the workbook, which is what a calculation builds first.
pub struct CircularCluster;

impl Rule for CircularCluster {
    fn id(&self) -> RuleId {
        "sheetrs/circular-cluster"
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
                severity: Severity::Weakness,
                message: format!(
                    "Cluster of {} formulas that read each other, from {} on {} sheet(s); {cached} cache a loop error.",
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
    fn a_cached_loop_error_is_a_risk_and_only_that() {
        let cells = [
            (0, 0, "B1", loop_error()),
            (0, 1, "A1", loop_error()),
            (5, 0, "1+1", Value::Number(2.0)),
            (6, 0, "1/0", Value::Error(ErrorKind::DivZero)),
        ];
        assert_eq!(
            found(&cells, "perfectxl/circular-reference"),
            [(
                Severity::Risk,
                "Circular references in range: A1:B1".to_owned()
            )]
        );
    }

    #[test]
    fn a_cluster_is_one_weakness_with_or_without_the_error_in_the_cache() {
        let with = [(0, 0, "B1", loop_error()), (0, 1, "A1", loop_error())];
        assert_eq!(
            found(&with, "sheetrs/circular-cluster"),
            [(
                Severity::Weakness,
                "Cluster of 2 formulas that read each other, from A1 on 1 sheet(s); 2 cache a loop error."
                    .to_owned()
            )]
        );
        // A loop through a branch that is not taken: no error was calculated, and the cluster is still there.
        let branch = [(0, 0, "IF(1,2,A1)", Value::Number(2.0))];
        assert_eq!(found(&branch, "perfectxl/circular-reference"), []);
        assert_eq!(
            found(&branch, "sheetrs/circular-cluster"),
            [(
                Severity::Weakness,
                "Cluster of 1 formulas that read each other, from A1 on 1 sheet(s); 0 cache a loop error."
                    .to_owned()
            )]
        );
    }

    #[test]
    fn formulas_that_do_not_read_each_other_are_no_cluster() {
        let cells = [
            (0, 0, "B1", Value::Number(1.0)),
            (0, 1, "1+1", Value::Number(2.0)),
        ];
        assert_eq!(found(&cells, "sheetrs/circular-cluster"), []);
    }
}
