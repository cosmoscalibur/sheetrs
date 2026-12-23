//! The rules about formulas that are fragile or slow: volatile functions and tests for the empty text.
//!
//! Both report a place and not a cell: the cells that touch by a side and have the same finding are one
//! violation of the sheet, with the box that holds them.

use sheetrs_core::{CalculationMode, CellPos, Workbook};

use crate::formulas::mask_quoted;
use crate::{
    Config, FormulaCell, Rule, RuleId, Scope, Severity, Violation, groups, groups::report,
};

/// The functions that `perfectxl/volatile-function` looks for, in the order a cell is attributed to them.
const VOLATILE: &[&str] = &["NOW", "TODAY", "RAND", "RANDARRAY", "RANDBETWEEN"];

/// `perfectxl/volatile-function`: a call of a volatile function (the list of `VOLATILE`) outside string literals and quoted sheet names, and not as the end of a longer or
/// prefixed name. A cell with several is attributed to the first of the list. A weakness for `NOW` and `TODAY`
/// when the workbook is calculated only on demand, and an observation otherwise.
#[derive(Default)]
pub struct VolatileFunction {
    /// The cells of each function of `VOLATILE`.
    cells: [Vec<(usize, CellPos)>; VOLATILE.len()],
}

impl Rule for VolatileFunction {
    fn id(&self) -> RuleId {
        "perfectxl/volatile-function"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        let masked = mask_quoted(formula.text).to_ascii_uppercase();
        if let Some(which) = VOLATILE.iter().position(|name| calls(&masked, name)) {
            self.cells[which].push((formula.sheet, formula.pos));
        }
    }

    fn finish(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let manual = workbook.settings().calculation == CalculationMode::Manual;
        for (name, cells) in VOLATILE.iter().zip(&std::mem::take(&mut self.cells)) {
            // A clock that only changes on demand shows a time that may be long past.
            let severity = if manual && matches!(*name, "NOW" | "TODAY") {
                Severity::Weakness
            } else {
                Severity::Observation
            };
            report(found, self.id(), severity, cells, |place| {
                format!(
                    "Volatile function {name}() found in range: {place}. Consider alternatives for better performance."
                )
            });
        }
    }
}

/// `sheetrs/empty-string-test`: a test of a cell against the empty text, `=""` or `<>""` (spaces allowed after the operator), or
/// `LEN(...)` compared with `0` (the argument has no closing parenthesis). The match is textual and the
/// reversed order (`""=A1`) is not matched.
#[derive(Default)]
pub struct EmptyStringTest {
    /// The cells that test against the empty text.
    cells: Vec<(usize, CellPos)>,
}

impl Rule for EmptyStringTest {
    fn id(&self) -> RuleId {
        "sheetrs/empty-string-test"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        if tests_empty(&formula.text.to_ascii_uppercase()) {
            self.cells.push((formula.sheet, formula.pos));
        }
    }

    fn finish(&mut self, _: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let cells = std::mem::take(&mut self.cells);
        report(found, self.id(), Severity::Observation, &cells, |place| {
            format!(
                "Empty string test (=\"\" or LEN()=0) found in range: {place}. Consider using ISBLANK() for better readability."
            )
        });
    }
}

/// `perfectxl/legacy-array-formula`: an array formula entered as a block (Ctrl+Shift+Enter), fixed to its cells and easy to edit wrongly.
/// The blocks that overlap or touch by a side are one violation of the sheet, with their box; the cells of a block
/// are not listed. A dynamic array, which spills by itself, is not one.
pub struct LegacyArray;

impl Rule for LegacyArray {
    fn id(&self) -> RuleId {
        "perfectxl/legacy-array-formula"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for (sheet, view) in workbook.sheets().enumerate() {
            let dynamic: Vec<CellPos> = view
                .dynamic_arrays()
                .iter()
                .chain(view.declared_dynamic_arrays())
                .copied()
                .collect();
            let areas: Vec<(CellPos, CellPos)> = view
                .array_areas()
                .iter()
                .filter(|(first, _)| !dynamic.contains(first))
                .copied()
                .collect();
            for (first, last) in groups::area_boxes(&areas) {
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Range(sheet, first, last),
                    severity: Severity::Weakness,
                    message: format!(
                        "Legacy array formula (CSE) found in range: {}. Convert to dynamic array.",
                        groups::text(first, last)
                    ),
                });
            }
        }
    }
}

/// Whether the upper-case code has a call of `name`, which is not the end of a longer name.
fn calls(code: &str, name: &str) -> bool {
    let call = format!("{name}(");
    code.match_indices(&call).any(|(at, _)| {
        !code[..at]
            .chars()
            .next_back()
            .is_some_and(|before| before.is_ascii_alphanumeric() || matches!(before, '_' | '.'))
    })
}

/// Whether the upper-case text tests against the empty text.
fn tests_empty(code: &str) -> bool {
    let compares =
        |at: usize, operator: &str| code[at + operator.len()..].trim_start().starts_with("\"\"");
    let against_empty = code.match_indices('=').any(|(at, _)| compares(at, "="))
        || code.match_indices("<>").any(|(at, _)| compares(at, "<>"));
    against_empty
        || code.match_indices("LEN(").any(|(at, _)| {
            let rest = &code[at + 4..];
            rest.find(')').is_some_and(|close| {
                let after = rest[close + 1..].trim_start();
                ["<>", "=", ">", "<"]
                    .iter()
                    .find_map(|operator| after.strip_prefix(operator))
                    .is_some_and(|tail| tail.trim_start().starts_with('0'))
            })
        })
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, Formula, Value};

    use super::*;
    use crate::Linter;

    fn book(formulas: &[(u32, u32, &str)]) -> Workbook {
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
                        stale: false,
                    },
                )
                .expect("cell");
        }
        sheet.finish();
        workbook
    }

    fn messages(workbook: &Workbook, rule: RuleId) -> Vec<String> {
        Linter::default()
            .lint(workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == rule)
            .map(|violation| violation.message.clone())
            .collect()
    }

    #[test]
    fn volatile_cells_that_touch_are_one_violation_with_their_box() {
        let workbook = book(&[
            (0, 0, "NOW()"),
            (1, 0, "NOW()+1"),
            (1, 1, "TODAY()"),
            (7, 3, "NOW()"),
        ]);
        assert_eq!(
            messages(&workbook, "perfectxl/volatile-function"),
            [
                "Volatile function NOW() found in range: A1:A2. Consider alternatives for better performance.",
                "Volatile function NOW() found in range: D8. Consider alternatives for better performance.",
                "Volatile function TODAY() found in range: B2. Consider alternatives for better performance.",
            ]
        );
    }

    #[test]
    fn a_cell_goes_to_the_first_function_of_the_list_and_prefixes_do_not_count() {
        let workbook = book(&[(0, 0, "TODAY()+NOW()"), (1, 0, "MYNOW()+B1")]);
        assert_eq!(
            messages(&workbook, "perfectxl/volatile-function"),
            [
                "Volatile function NOW() found in range: A1. Consider alternatives for better performance."
            ]
        );
    }

    #[test]
    fn a_name_inside_a_string_is_not_a_call() {
        let workbook = book(&[(0, 0, "\"NOW()\"&A2")]);
        assert_eq!(
            messages(&workbook, "perfectxl/volatile-function"),
            Vec::<String>::new()
        );
    }

    #[test]
    fn the_empty_text_tests_are_found() {
        for text in [
            "IF(A2=\"\",1,0)",
            "IF(A2<>\"\",1,0)",
            "IF(A2= \"\",1,0)",
            "IF(LEN(A2)=0,1,0)",
            "IF(LEN(A2)>0,1,0)",
            "IF(LEN(A2) <> 0,1,0)",
        ] {
            assert!(tests_empty(&text.to_ascii_uppercase()), "{text}");
        }
    }

    #[test]
    fn what_is_no_empty_text_test_is_not_found() {
        for text in [
            "IF(ISBLANK(A2),1,0)",
            "IF(\"\"=A2,1,0)",
            "IF(LEN(TRIM(A2))=0,1,0)",
            "A2&\"\"",
            "IF(LEN(A2)=5,1,0)",
        ] {
            assert!(!tests_empty(&text.to_ascii_uppercase()), "{text}");
        }
    }

    #[test]
    fn the_cells_with_an_empty_test_are_grouped_by_sheet() {
        let workbook = book(&[(0, 0, "A2=\"\""), (1, 0, "LEN(B2)=0")]);
        assert_eq!(
            messages(&workbook, "sheetrs/empty-string-test"),
            [
                "Empty string test (=\"\" or LEN()=0) found in range: A1:A2. Consider using ISBLANK() for better readability."
            ]
        );
    }

    #[test]
    fn array_blocks_that_touch_are_one_violation_and_a_dynamic_array_is_not_legacy() {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        let at = |row, col| CellPos { row, col };
        sheet
            .fill_array(at(0, 0), at(1, 0), "SUM(B1:B3)")
            .expect("array");
        sheet
            .fill_array(at(2, 0), at(2, 1), "B1:B2")
            .expect("array");
        sheet
            .fill_array(at(8, 0), at(8, 0), "SEQUENCE(3)")
            .expect("array");
        sheet.mark_dynamic_array(at(8, 0));
        sheet
            .fill_array(at(10, 0), at(10, 0), "SEQUENCE(3)")
            .expect("array");
        sheet.mark_declared_dynamic_array(at(10, 0));
        sheet.finish();
        assert_eq!(
            messages(&workbook, "perfectxl/legacy-array-formula"),
            ["Legacy array formula (CSE) found in range: A1:B3. Convert to dynamic array."]
        );
    }
}
