//! The rules about what the file says of itself: its date system and its macros.

use sheetrs_core::{DateSystem, ValueRef, Workbook};
use sheetrs_formula::is_date_code;

use crate::{Config, Rule, RuleId, Scope, Severity, Violation};

/// `perfectxl/date-1904-system-enabled`: the workbook counts dates from 1904, so that a date copied between it and a workbook
/// of 1900 moves by four years and a day. A risk when a number of the workbook has a date format, and a weakness
/// otherwise; the cells are read only when the workbook counts from 1904.
pub struct DateSystem1904;

impl Rule for DateSystem1904 {
    fn id(&self) -> RuleId {
        "perfectxl/date-1904-system-enabled"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        if workbook.date_system() == DateSystem::Date1904 {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Book,
                severity: if has_dates(workbook) {
                    Severity::Risk
                } else {
                    Severity::Weakness
                },
                message: "Workbook uses 1904 date system. This can cause date calculation \
                          issues when sharing files between systems."
                    .to_owned(),
            });
        }
    }
}

fn has_dates(workbook: &Workbook) -> bool {
    workbook.sheets().enumerate().any(|(sheet, view)| {
        view.cells().any(|(pos, cell)| {
            matches!(cell.value, ValueRef::Number(_))
                && is_date_code(workbook.number_format_of(sheet, pos))
        })
    })
}

/// `sheetrs/macros-present`: the workbook holds macros or scripts, which the model lists and never runs.
pub struct Macros;

impl Rule for Macros {
    fn id(&self) -> RuleId {
        "sheetrs/macros-present"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        if !workbook.macro_modules().is_empty() {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Book,
                severity: Severity::Weakness,
                message: "Workbook contains macros or scripts. Review for security concerns."
                    .to_owned(),
            });
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellPos, MacroKind, MacroModule, Value};

    use super::*;
    use crate::Linter;

    fn ids(workbook: &Workbook) -> Vec<RuleId> {
        Linter::default()
            .lint(workbook)
            .violations()
            .iter()
            .map(|violation| violation.rule)
            .collect()
    }

    #[test]
    fn the_1904_system_is_not_reported_when_it_is_not_enabled() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        assert!(!ids(&workbook).contains(&"perfectxl/date-1904-system-enabled"));
    }

    #[test]
    fn the_1904_system_is_reported_once() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        workbook.set_date_system(DateSystem::Date1904);
        assert_eq!(
            ids(&workbook)
                .iter()
                .filter(|id| **id == "perfectxl/date-1904-system-enabled")
                .count(),
            1
        );
    }

    #[test]
    fn the_1904_system_is_a_risk_when_the_workbook_has_dates() {
        let mut workbook = Workbook::new();
        let style = workbook.style_for_format("YYYY-MM-DD");
        let mut sheet = workbook.sheet_builder("Data");
        let pos = CellPos { row: 0, col: 0 };
        let number = Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        };
        sheet.set(pos, &number).expect("cell");
        sheet.set_cell_style(pos, style);
        sheet.finish();
        workbook.set_date_system(DateSystem::Date1904);
        let found = Linter::default().lint(&workbook);
        assert!(found.violations().iter().any(|violation| {
            violation.rule == "perfectxl/date-1904-system-enabled"
                && violation.severity == Severity::Risk
        }));
    }

    #[test]
    fn a_custom_date_system_is_not_the_1904_one() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        workbook.set_date_system(DateSystem::Custom { zero: 0 });
        assert!(!ids(&workbook).contains(&"perfectxl/date-1904-system-enabled"));
    }

    #[test]
    fn macros_are_not_reported_without_modules() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        assert!(!ids(&workbook).contains(&"sheetrs/macros-present"));
    }

    #[test]
    fn macros_are_reported_once_however_many_modules() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        for name in ["One", "Two"] {
            workbook.add_macro_module(MacroModule {
                kind: MacroKind::Vba,
                library: "Project".to_owned(),
                name: name.to_owned(),
            });
        }
        assert_eq!(
            ids(&workbook)
                .iter()
                .filter(|id| **id == "sheetrs/macros-present")
                .count(),
            1
        );
    }
}
