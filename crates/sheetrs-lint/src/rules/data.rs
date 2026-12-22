//! The rules about the values that the cells store: text that is a number, text that is too long and text
//! that has spaces at its ends. They read the value of the cell, whether it is a constant or the result of a
//! formula, except where a rule says it reads constants only.

use sheetrs_core::{ValueRef, Workbook};

use crate::groups::report;
use crate::{Config, Rule, RuleId, Scope, Severity, Violation};

/// `perfectxl/excel-error`: a cell whose value is an error (`#DIV/0!`, `#N/A`, `#REF!`). The result of a formula is a risk and an
/// error stored as a constant is a weakness. Reported as a box of touching cells.
pub struct ErrorValue;

impl Rule for ErrorValue {
    fn id(&self) -> RuleId {
        "perfectxl/excel-error"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let (mut results, mut literals) = (Vec::new(), Vec::new());
        for (sheet, view) in workbook.sheets().enumerate() {
            for (pos, cell) in view.cells() {
                if matches!(cell.value, ValueRef::Error(_)) {
                    if cell.formula.is_some() {
                        results.push((sheet, pos));
                    } else {
                        literals.push((sheet, pos));
                    }
                }
            }
        }
        report(found, self.id(), Severity::Risk, &results, |place| {
            format!("Error values in range: {place}")
        });
        report(found, self.id(), Severity::Weakness, &literals, |place| {
            format!("Error values typed in range: {place}")
        });
    }
}

/// `sheetrs/number-stored-as-text`: a constant cell whose text is a number once trimmed (`'123`, `007`): `SUM` ignores it and a lookup
/// against a number fails. Text that a formula returns is a result and not stored data, and a number in a cell
/// formatted as text is a number; neither is reported. Reported as a box of touching cells.
pub struct NumberAsText;

impl Rule for NumberAsText {
    fn id(&self) -> RuleId {
        "sheetrs/number-stored-as-text"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut cells = Vec::new();
        for (sheet, view) in workbook.sheets().enumerate() {
            for (pos, cell) in view.cells() {
                if let (ValueRef::Text(text), None) = (cell.value, cell.formula)
                    // `inf` and `nan` parse as numbers and are not numbers for the office.
                    && text.chars().any(|character| character.is_ascii_digit())
                    && text.trim().parse::<f64>().is_ok()
                {
                    cells.push((sheet, pos));
                }
            }
        }
        report(found, self.id(), Severity::Weakness, &cells, |place| {
            format!("Numeric data stored as text in range: {place}")
        });
    }
}

/// `sheetrs/long-text`: a text longer than `max_text_length` characters (not bytes), a constant or a result. Numbers, dates,
/// booleans and errors are not measured. Reported as a box of touching cells, which can hold cells that are
/// not long.
pub struct LongText;

impl Rule for LongText {
    fn id(&self) -> RuleId {
        "sheetrs/long-text"
    }

    fn check(&mut self, workbook: &Workbook, config: &Config, found: &mut Vec<Violation>) {
        let mut cells = Vec::new();
        for (sheet, view) in workbook.sheets().enumerate() {
            let limit = config.of(view.name()).max_text_length;
            for (pos, cell) in view.cells() {
                if let ValueRef::Text(text) = cell.value
                    && text.chars().count() > limit
                {
                    cells.push((sheet, pos));
                }
            }
        }
        report(found, self.id(), Severity::Weakness, &cells, |place| {
            format!("Long text cells in range: {place}")
        });
    }
}

/// `perfectxl/unnecessary-space`: a text that begins or ends with an ASCII white-space character (space, tab, line feed, form feed or
/// carriage return) or that holds two spaces in a row, a constant or a result. A text of white space only, the
/// empty text and the other Unicode spaces (`U+00A0`) are not reported. An observation; the risk that the source
/// gives when a formula reads the cell needs the cells that each formula reads.
pub struct UnnecessarySpace;

impl Rule for UnnecessarySpace {
    fn id(&self) -> RuleId {
        "perfectxl/unnecessary-space"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for (sheet, view) in workbook.sheets().enumerate() {
            for (pos, cell) in view.cells() {
                let ValueRef::Text(text) = cell.value else {
                    continue;
                };
                let bytes = text.as_bytes();
                if !text.bytes().all(|byte| byte.is_ascii_whitespace())
                    && (bytes.first().is_some_and(u8::is_ascii_whitespace)
                        || bytes.last().is_some_and(u8::is_ascii_whitespace)
                        || text.contains("  "))
                {
                    found.push(Violation {
                        rule: self.id(),
                        scope: Scope::Cell(sheet, pos),
                        severity: Severity::Observation,
                        message: "Cell contains unnecessary whitespace".to_owned(),
                    });
                }
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellPos, Formula, Value};

    use super::*;
    use crate::Linter;

    fn text_cell(text: &str, formula: bool) -> Cell {
        Cell {
            value: Value::Text(text.into()),
            formula: formula.then(|| Formula::Text("A1".to_owned())),
            stale: false,
        }
    }

    fn book(cells: &[(u32, u32, Cell)]) -> Workbook {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        for (row, col, cell) in cells {
            sheet
                .set(
                    CellPos {
                        row: *row,
                        col: *col,
                    },
                    cell,
                )
                .expect("cell");
        }
        sheet.finish();
        workbook
    }

    fn messages(workbook: &Workbook, config: Config, rule: RuleId) -> Vec<String> {
        Linter::new(config)
            .lint(workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == rule)
            .map(|violation| violation.message.clone())
            .collect()
    }

    fn numbers_as_text() -> Vec<String> {
        let workbook = book(&[
            (0, 0, text_cell("007", false)),
            (1, 0, text_cell(" 12.5 ", false)),
            (2, 0, text_cell("1,5 kg", false)),
            (3, 0, text_cell("5", true)),
            (0, 3, text_cell("-3", false)),
            (4, 0, text_cell(" ", false)),
            (6, 0, text_cell("inf", false)),
            (7, 0, text_cell("NaN", false)),
        ]);
        messages(
            &workbook,
            Config::default(),
            "sheetrs/number-stored-as-text",
        )
    }

    #[test]
    fn text_that_is_a_number_is_reported_by_ranges() {
        assert_eq!(
            numbers_as_text(),
            [
                "Numeric data stored as text in range: A1:A2",
                "Numeric data stored as text in range: D1",
            ]
        );
    }

    #[test]
    fn a_text_longer_than_the_limit_counts_characters() {
        let config = Config {
            max_text_length: 3,
            ..Config::default()
        };
        let workbook = book(&[
            (0, 0, text_cell("ñññ", false)),
            (1, 0, text_cell("ññññ", false)),
            (2, 0, text_cell("abcde", true)),
        ]);
        assert_eq!(
            messages(&workbook, config, "sheetrs/long-text"),
            ["Long text cells in range: A2:A3"]
        );
    }

    #[test]
    fn spaces_at_the_ends_are_reported_by_cell() {
        let workbook = book(&[
            (0, 0, text_cell("North ", false)),
            (1, 0, text_cell("\tNorth", false)),
            (2, 0, text_cell("North  South", false)),
            (3, 0, text_cell("", false)),
            (4, 0, text_cell("   ", false)),
            (5, 0, text_cell("\u{a0}North", false)),
        ]);
        let found: Vec<_> = Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == "perfectxl/unnecessary-space")
            .map(|violation| violation.scope)
            .collect();
        assert_eq!(
            found,
            [
                Scope::Cell(0, CellPos { row: 0, col: 0 }),
                Scope::Cell(0, CellPos { row: 1, col: 0 }),
                Scope::Cell(0, CellPos { row: 2, col: 0 }),
            ]
        );
    }

    #[test]
    fn an_error_value_is_reported_whether_constant_or_result() {
        use sheetrs_core::ErrorKind;
        let error = |formula: bool| Cell {
            value: Value::Error(ErrorKind::DivZero),
            formula: formula.then(|| Formula::Text("1/0".to_owned())),
            stale: false,
        };
        let workbook = book(&[
            (0, 0, error(false)),
            (1, 0, error(true)),
            (5, 5, text_cell("#DIV/0!", false)),
        ]);
        assert_eq!(
            messages(&workbook, Config::default(), "perfectxl/excel-error"),
            [
                "Error values in range: A2",
                "Error values typed in range: A1"
            ]
        );
    }
}
