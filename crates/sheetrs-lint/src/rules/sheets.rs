//! The rules about the sheets of a workbook: how many, which are empty, how they are named and which
//! are hidden.

use sheetrs_core::{Visibility, Workbook};

use crate::{Config, Rule, RuleId, Scope, Severity, Violation};

/// `CPX501`: more sheets than `max_sheets`, a workbook that nobody can hold in mind. Every sheet counts,
/// whatever it holds.
pub struct ExcessiveSheetCount;

impl Rule for ExcessiveSheetCount {
    fn id(&self) -> RuleId {
        "CPX501"
    }

    fn check(&self, workbook: &Workbook, config: &Config, found: &mut Vec<Violation>) {
        let count = workbook.sheets().len();
        if count > config.max_sheets {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Book,
                severity: Severity::Warning,
                message: format!("Workbook has {count} sheets"),
            });
        }
    }
}

/// `REF303`: a sheet that stores no cell, not even a formatted blank one. Whether another sheet refers
/// to it is not looked at.
pub struct EmptySheet;

impl Rule for EmptySheet {
    fn id(&self) -> RuleId {
        "REF303"
    }

    fn check(&self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for (index, sheet) in workbook.sheets().enumerate() {
            if sheet.is_empty() {
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Sheet(index),
                    severity: Severity::Warning,
                    message: format!("Sheet '{}' is completely empty", sheet.name()),
                });
            }
        }
    }
}

/// `DATA701`: a sheet whose name, in lower case, holds one of the parts of `avoid_sheet_names` (`Sheet1`,
/// `Copy of Data`): the name says nothing about what the sheet holds. Parts are trimmed and in lower
/// case, an empty one is ignored, and a sheet is reported once however many parts match.
pub struct NonDescriptiveSheetName;

impl Rule for NonDescriptiveSheetName {
    fn id(&self) -> RuleId {
        "DATA701"
    }

    fn check(&self, workbook: &Workbook, config: &Config, found: &mut Vec<Violation>) {
        for (index, sheet) in workbook.sheets().enumerate() {
            let name = sheet.name().to_lowercase();
            let matched = config.avoid_sheet_names.iter().any(|part| {
                let part = part.trim().to_lowercase();
                !part.is_empty() && name.contains(&part)
            });
            if matched {
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Sheet(index),
                    severity: Severity::Warning,
                    message: format!("Non-descriptive sheet name '{}'", sheet.name()),
                });
            }
        }
    }
}

/// `HID901`: a hidden sheet, or one that the user cannot unhide from the menu. What the sheet holds is not
/// looked at.
pub struct HiddenSheet;

impl Rule for HiddenSheet {
    fn id(&self) -> RuleId {
        "HID901"
    }

    fn check(&self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for (index, sheet) in workbook.sheets().enumerate() {
            let message = match sheet.visibility() {
                Visibility::Visible => continue,
                Visibility::Hidden => format!("Hidden sheet: {}", sheet.name()),
                Visibility::VeryHidden => format!(
                    "Very hidden sheet: {} (it does not appear in the list of sheets to unhide)",
                    sheet.name()
                ),
            };
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Sheet(index),
                severity: Severity::Warning,
                message,
            });
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellPos, Value};

    use super::*;
    use crate::{Config, Linter};

    fn book(names: &[&str]) -> Workbook {
        let mut workbook = Workbook::new();
        for name in names {
            let mut sheet = workbook.sheet_builder(*name);
            sheet
                .set(
                    CellPos { row: 0, col: 0 },
                    &Cell {
                        value: Value::Number(1.0),
                        formula: None,
                        stale: false,
                    },
                )
                .expect("cell");
            sheet.finish();
        }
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

    #[test]
    fn too_many_sheets_are_reported_past_the_limit_only() {
        let workbook = book(&["Alpha", "Beta", "Gamma"]);
        let at_limit = Config {
            max_sheets: 3,
            ..Config::default()
        };
        assert_eq!(
            messages(&workbook, at_limit, "CPX501"),
            Vec::<String>::new()
        );
        let below = Config {
            max_sheets: 2,
            ..Config::default()
        };
        assert_eq!(
            messages(&workbook, below, "CPX501"),
            ["Workbook has 3 sheets"]
        );
    }

    #[test]
    fn a_sheet_with_no_cell_is_empty() {
        let mut workbook = book(&["Alpha"]);
        workbook.sheet_builder("Blank").finish();
        assert_eq!(
            messages(&workbook, Config::default(), "REF303"),
            ["Sheet 'Blank' is completely empty"]
        );
    }

    #[test]
    fn names_with_a_part_are_reported_once() {
        let workbook = book(&["Sheet1", "Copy of Sheet", "Analysis", "Worksheet"]);
        assert_eq!(
            messages(&workbook, Config::default(), "DATA701"),
            [
                "Non-descriptive sheet name 'Sheet1'",
                "Non-descriptive sheet name 'Copy of Sheet'",
                "Non-descriptive sheet name 'Worksheet'",
            ]
        );
    }

    #[test]
    fn parts_are_trimmed_and_an_empty_one_is_ignored() {
        let workbook = book(&["Draft plan", "Analysis"]);
        let config = Config {
            avoid_sheet_names: vec![" DRAFT ".to_owned(), String::new()],
            ..Config::default()
        };
        assert_eq!(
            messages(&workbook, config, "DATA701"),
            ["Non-descriptive sheet name 'Draft plan'"]
        );
        let none = Config {
            avoid_sheet_names: Vec::new(),
            ..Config::default()
        };
        assert_eq!(messages(&workbook, none, "DATA701"), Vec::<String>::new());
    }

    #[test]
    fn hidden_and_very_hidden_sheets_are_told_apart() {
        let mut workbook = book(&["Shown", "Away", "Gone"]);
        workbook
            .set_sheet_visibility(1, Visibility::Hidden)
            .expect("sheet");
        workbook
            .set_sheet_visibility(2, Visibility::VeryHidden)
            .expect("sheet");
        assert_eq!(
            messages(&workbook, Config::default(), "HID901"),
            [
                "Hidden sheet: Away",
                "Very hidden sheet: Gone (it does not appear in the list of sheets to unhide)",
            ]
        );
    }
}
