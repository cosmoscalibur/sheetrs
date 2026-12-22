//! The rules about the sheets of a workbook: how many, which are empty, how they are named and which
//! are hidden.

use sheetrs_core::{Visibility, Workbook};

use crate::{Config, Rule, RuleId, Scope, Severity, Violation};

/// `sheetrs/many-sheets`: more sheets than `max_sheets`, a workbook that nobody can hold in mind. Every sheet counts,
/// whatever it holds.
pub struct ExcessiveSheetCount;

impl Rule for ExcessiveSheetCount {
    fn id(&self) -> RuleId {
        "sheetrs/many-sheets"
    }

    fn check(&mut self, workbook: &Workbook, config: &Config, found: &mut Vec<Violation>) {
        let count = workbook.sheets().len();
        if count > config.max_sheets {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Book,
                severity: Severity::Weakness,
                message: format!("Workbook has {count} sheets"),
            });
        }
    }
}

/// `sheetrs/empty-sheet`: a sheet that stores no cell, not even a formatted blank one. Whether another sheet refers
/// to it is not looked at.
pub struct EmptySheet;

impl Rule for EmptySheet {
    fn id(&self) -> RuleId {
        "sheetrs/empty-sheet"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for (index, sheet) in workbook.sheets().enumerate() {
            if sheet.is_empty() {
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Sheet(index),
                    severity: Severity::Weakness,
                    message: format!("Sheet '{}' is completely empty", sheet.name()),
                });
            }
        }
    }
}

/// `sheetrs/non-descriptive-sheet-name`: a sheet whose name, in lower case, holds one of the parts of `avoid_sheet_names` (`Sheet1`,
/// `Copy of Data`): the name says nothing about what the sheet holds. Parts are trimmed and in lower
/// case, an empty one is ignored, and a sheet is reported once however many parts match.
pub struct NonDescriptiveSheetName;

impl Rule for NonDescriptiveSheetName {
    fn id(&self) -> RuleId {
        "sheetrs/non-descriptive-sheet-name"
    }

    fn check(&mut self, workbook: &Workbook, config: &Config, found: &mut Vec<Violation>) {
        for (index, sheet) in workbook.sheets().enumerate() {
            let name = sheet.name().to_lowercase();
            let matched = config
                .of(sheet.name())
                .avoid_sheet_names
                .iter()
                .any(|part| {
                    let part = part.trim().to_lowercase();
                    !part.is_empty() && name.contains(&part)
                });
            if matched {
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Sheet(index),
                    severity: Severity::Weakness,
                    message: format!("Non-descriptive sheet name '{}'", sheet.name()),
                });
            }
        }
    }
}

/// `sheetrs/similar-sheet-names`: sheets whose names are the same once lowercased and stripped of every character that is not a letter
/// or a digit (`Sheet1`, `sheet 1` and `Sheet-1`; `Data_2024` and `data2024`). One violation of the workbook for
/// each group of two or more, in the order of its first sheet, with the names of the group. Names that differ after
/// that, however close, and a name with no letters or digits that matches only another such name, are as they are.
pub struct SimilarSheetNames;

impl Rule for SimilarSheetNames {
    fn id(&self) -> RuleId {
        "sheetrs/similar-sheet-names"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut groups: Vec<(String, Vec<&str>)> = Vec::new();
        for sheet in workbook.sheets() {
            let key: String = sheet
                .name()
                .chars()
                .filter(|character| character.is_alphanumeric())
                .flat_map(char::to_lowercase)
                .collect();
            match groups.iter_mut().find(|(seen, _)| *seen == key) {
                Some((_, names)) => names.push(sheet.name()),
                None => groups.push((key, vec![sheet.name()])),
            }
        }
        for (_, names) in groups {
            if names.len() > 1 {
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Book,
                    severity: Severity::Weakness,
                    message: format!("Confusingly similar sheet names: {}", names.join(", ")),
                });
            }
        }
    }
}

/// `perfectxl/hidden-worksheet`: a hidden sheet, an observation, or one that the user cannot unhide from the menu, a risk. What the
/// sheet holds is not looked at.
pub struct HiddenSheet;

impl Rule for HiddenSheet {
    fn id(&self) -> RuleId {
        "perfectxl/hidden-worksheet"
    }

    fn ids(&self) -> Vec<RuleId> {
        vec![
            "perfectxl/hidden-worksheet",
            "perfectxl/very-hidden-worksheet",
        ]
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for (index, sheet) in workbook.sheets().enumerate() {
            let (rule, severity, message) = match sheet.visibility() {
                Visibility::Visible => continue,
                Visibility::Hidden => (
                    "perfectxl/hidden-worksheet",
                    Severity::Observation,
                    format!("Hidden sheet: {}", sheet.name()),
                ),
                Visibility::VeryHidden => (
                    "perfectxl/very-hidden-worksheet",
                    Severity::Risk,
                    format!(
                        "Very hidden sheet: {} (it does not appear in the list of sheets to unhide)",
                        sheet.name()
                    ),
                ),
            };
            found.push(Violation {
                rule,
                scope: Scope::Sheet(index),
                severity,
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
    fn sheets_at_the_limit_are_not_reported() {
        let workbook = book(&["Alpha", "Beta", "Gamma"]);
        let at_limit = Config {
            max_sheets: 3,
            ..Config::default()
        };
        assert_eq!(
            messages(&workbook, at_limit, "sheetrs/many-sheets"),
            Vec::<String>::new()
        );
    }

    #[test]
    fn too_many_sheets_are_reported_past_the_limit() {
        let workbook = book(&["Alpha", "Beta", "Gamma"]);
        let below = Config {
            max_sheets: 2,
            ..Config::default()
        };
        assert_eq!(
            messages(&workbook, below, "sheetrs/many-sheets"),
            ["Workbook has 3 sheets"]
        );
    }

    #[test]
    fn a_sheet_with_no_cell_is_empty() {
        let mut workbook = book(&["Alpha"]);
        workbook.sheet_builder("Blank").finish();
        assert_eq!(
            messages(&workbook, Config::default(), "sheetrs/empty-sheet"),
            ["Sheet 'Blank' is completely empty"]
        );
    }

    #[test]
    fn names_with_a_part_are_reported_once() {
        let workbook = book(&["Sheet1", "Copy of Sheet", "Analysis", "Worksheet"]);
        assert_eq!(
            messages(
                &workbook,
                Config::default(),
                "sheetrs/non-descriptive-sheet-name"
            ),
            [
                "Non-descriptive sheet name 'Sheet1'",
                "Non-descriptive sheet name 'Copy of Sheet'",
                "Non-descriptive sheet name 'Worksheet'",
            ]
        );
    }

    #[test]
    fn parts_are_trimmed() {
        let workbook = book(&["Draft plan", "Analysis"]);
        let config = Config {
            avoid_sheet_names: vec![" DRAFT ".to_owned()],
            ..Config::default()
        };
        assert_eq!(
            messages(&workbook, config, "sheetrs/non-descriptive-sheet-name"),
            ["Non-descriptive sheet name 'Draft plan'"]
        );
    }

    #[test]
    fn an_empty_part_is_ignored() {
        let workbook = book(&["Draft plan", "Analysis"]);
        let config = Config {
            avoid_sheet_names: vec![String::new()],
            ..Config::default()
        };
        assert_eq!(
            messages(&workbook, config, "sheetrs/non-descriptive-sheet-name"),
            Vec::<String>::new()
        );
    }

    #[test]
    fn no_parts_report_no_name() {
        let workbook = book(&["Draft plan", "Analysis"]);
        let none = Config {
            avoid_sheet_names: Vec::new(),
            ..Config::default()
        };
        assert_eq!(
            messages(&workbook, none, "sheetrs/non-descriptive-sheet-name"),
            Vec::<String>::new()
        );
    }

    #[test]
    fn a_hidden_sheet_is_told_apart_from_a_very_hidden_one() {
        let mut workbook = book(&["Shown", "Away", "Gone"]);
        workbook
            .set_sheet_visibility(1, Visibility::Hidden)
            .expect("sheet");
        workbook
            .set_sheet_visibility(2, Visibility::VeryHidden)
            .expect("sheet");
        assert_eq!(
            messages(&workbook, Config::default(), "perfectxl/hidden-worksheet"),
            ["Hidden sheet: Away"]
        );
    }

    #[test]
    fn a_very_hidden_sheet_is_told_apart_from_a_hidden_one() {
        let mut workbook = book(&["Shown", "Away", "Gone"]);
        workbook
            .set_sheet_visibility(1, Visibility::Hidden)
            .expect("sheet");
        workbook
            .set_sheet_visibility(2, Visibility::VeryHidden)
            .expect("sheet");
        assert_eq!(
            messages(
                &workbook,
                Config::default(),
                "perfectxl/very-hidden-worksheet"
            ),
            ["Very hidden sheet: Gone (it does not appear in the list of sheets to unhide)"]
        );
    }

    #[test]
    fn sheets_that_look_alike_are_one_group_in_the_order_of_the_first() {
        let workbook = book(&[
            "Sheet1",
            "Summary",
            "sheet 1",
            "Data_2024",
            "Sheet-1",
            "data2024",
            "--",
        ]);
        assert_eq!(
            messages(&workbook, Config::default(), "sheetrs/similar-sheet-names"),
            [
                "Confusingly similar sheet names: Sheet1, sheet 1, Sheet-1",
                "Confusingly similar sheet names: Data_2024, data2024",
            ]
        );
    }
}
