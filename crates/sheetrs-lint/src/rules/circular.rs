//! `perfectxl/circular-reference`: the formulas that the calculation of the workbook finds reading themselves.

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::Workbook;

use crate::groups::report;
use crate::{Config, Rule, RuleId, Severity, Violation};

/// `perfectxl/circular-reference`: a formula that reads itself, directly or through other formulas, a risk. The
/// workbook is calculated in a copy, with every formula due, and the formulas that the calculation gives as circular
/// are reported; the copy is the cost of the check (a second workbook in memory and one calculation), which the
/// workbook that is linted never sees. The calculation follows the formulas that are evaluated, as the office does, so
/// a formula that only reads itself in a branch that is not taken is not circular. The static groups that
/// `sheetrs_calc::find_circular_references` gives are a superset of these and are not what the rule reports. The
/// cells that touch are one violation of the sheet. A workbook that cannot be calculated reports nothing.
pub struct CircularReference;

impl Rule for CircularReference {
    fn id(&self) -> RuleId {
        "perfectxl/circular-reference"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut copy = workbook.clone();
        let options = Options {
            now: Clock::Fixed(0.0),
            all: true,
        };
        let Ok(calculated) = recalculate(&mut copy, options) else {
            return;
        };
        report(
            found,
            self.id(),
            Severity::Risk,
            &calculated.circular_at,
            |place| format!("Circular references in range: {place}"),
        );
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellPos, Formula, Value};

    use super::*;
    use crate::Linter;

    fn messages(formulas: &[(u32, u32, &str)]) -> Vec<String> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        for (row, col, text) in formulas {
            sheet
                .set(
                    CellPos {
                        row: *row,
                        col: *col,
                    },
                    &Cell {
                        value: Value::Number(0.0),
                        formula: Some(Formula::Text((*text).to_owned())),
                        stale: true,
                    },
                )
                .expect("cell");
        }
        sheet.finish();
        Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == "perfectxl/circular-reference")
            .map(|violation| violation.message.clone())
            .collect()
    }

    #[test]
    fn formulas_that_read_each_other_are_reported_and_the_rest_are_not() {
        assert_eq!(
            messages(&[(0, 0, "B1"), (0, 1, "A1"), (5, 0, "1+1")]),
            ["Circular references in range: A1:B1"]
        );
        assert_eq!(
            messages(&[(0, 0, "A1")]),
            ["Circular references in range: A1"]
        );
    }

    #[test]
    fn a_branch_that_is_not_taken_is_not_circular() {
        assert_eq!(messages(&[(0, 0, "IF(1,2,A1)")]), Vec::<String>::new());
    }
}
