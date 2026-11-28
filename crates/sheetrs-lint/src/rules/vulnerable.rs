//! The rules about formulas that are fragile or slow: volatile functions and tests for the empty text.
//!
//! Both report a place and not a cell: the cells that touch by a side and have the same finding are one
//! violation of the sheet, with the box that holds them.

use sheetrs_core::{CellPos, Workbook};

use crate::{Config, Rule, RuleId, Severity, Violation, formulas, groups::report};

/// The functions that `VUL602` looks for, in the order a cell is attributed to them.
const VOLATILE: [&str; 8] = [
    "NOW",
    "TODAY",
    "RAND",
    "RANDBETWEEN",
    "OFFSET",
    "INDIRECT",
    "INFO",
    "CELL",
];

/// `VUL602`: a call of a volatile function (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `OFFSET`, `INDIRECT`, `INFO`
/// and `CELL`: a fixed list) outside string literals and quoted sheet names, and not as the end of a longer or
/// prefixed name. A cell with several is attributed to the first of the list.
pub struct VolatileFunction;

impl Rule for VolatileFunction {
    fn id(&self) -> RuleId {
        "VUL602"
    }

    fn check(&self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut cells: Vec<Vec<(usize, CellPos)>> = vec![Vec::new(); VOLATILE.len()];
        formulas::each(workbook, |sheet, pos, text| {
            let masked = mask(text).to_ascii_uppercase();
            if let Some(which) = VOLATILE.iter().position(|name| calls(&masked, name)) {
                cells[which].push((sheet, pos));
            }
        });
        for (name, cells) in VOLATILE.iter().zip(&cells) {
            report(found, self.id(), Severity::Info, cells, |place| {
                format!(
                    "Volatile function {name}() found in range: {place}. Consider alternatives for better performance."
                )
            });
        }
    }
}

/// `VUL603`: a test of a cell against the empty text, `=""` or `<>""` (spaces allowed after the operator), or
/// `LEN(...)` compared with `0` (the argument has no closing parenthesis). The match is textual and the
/// reversed order (`""=A1`) is not matched.
pub struct EmptyStringTest;

impl Rule for EmptyStringTest {
    fn id(&self) -> RuleId {
        "VUL603"
    }

    fn check(&self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut cells = Vec::new();
        formulas::each(workbook, |sheet, pos, text| {
            if tests_empty(&text.to_ascii_uppercase()) {
                cells.push((sheet, pos));
            }
        });
        report(found, self.id(), Severity::Info, &cells, |place| {
            format!(
                "Empty string test (=\"\" or LEN()=0) found in range: {place}. Consider using ISBLANK() for better readability."
            )
        });
    }
}

/// The text with what is inside string literals and quoted sheet names replaced by spaces.
fn mask(text: &str) -> String {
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

/// `VUL605`: an array formula entered as a block (Ctrl+Shift+Enter), fixed to its cells and easy to edit wrongly.
/// The cells of each block are reported as a box with the blocks that touch it. A dynamic array, which spills by
/// itself, is not one.
pub struct LegacyArray;

impl Rule for LegacyArray {
    fn id(&self) -> RuleId {
        "VUL605"
    }

    fn check(&self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut cells = Vec::new();
        for (sheet, view) in workbook.sheets().enumerate() {
            let dynamic = view.dynamic_arrays();
            for (first, last) in view.array_areas() {
                if dynamic.contains(first) {
                    continue;
                }
                for row in first.row..=last.row {
                    for col in first.col..=last.col {
                        cells.push((sheet, CellPos { row, col }));
                    }
                }
            }
        }
        report(found, self.id(), Severity::Warning, &cells, |place| {
            format!("Legacy array formula (CSE) found in range: {place}. Convert to dynamic array.")
        });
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
            messages(&workbook, "VUL602"),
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
            messages(&workbook, "VUL602"),
            [
                "Volatile function NOW() found in range: A1. Consider alternatives for better performance."
            ]
        );
    }

    #[test]
    fn a_name_inside_a_string_is_not_a_call() {
        let workbook = book(&[(0, 0, "\"NOW()\"&A2")]);
        assert_eq!(messages(&workbook, "VUL602"), Vec::<String>::new());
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
            messages(&workbook, "VUL603"),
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
        sheet.finish();
        assert_eq!(
            messages(&workbook, "VUL605"),
            ["Legacy array formula (CSE) found in range: A1:B3. Convert to dynamic array."]
        );
    }
}
