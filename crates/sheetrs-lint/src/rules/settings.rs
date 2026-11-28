//! The rules about what the file says of itself: its date system and its macros.

use sheetrs_core::{DateSystem, Workbook};

use crate::{Config, Rule, RuleId, Scope, Severity, Violation};

/// `PXL-FILE1003`: the workbook counts dates from 1904, so that a date copied between it and a workbook
/// of 1900 moves by four years and a day. The rule reads the setting and never the cells.
pub struct DateSystem1904;

impl Rule for DateSystem1904 {
    fn id(&self) -> RuleId {
        "PXL-FILE1003"
    }

    fn check(&self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        if workbook.date_system() == DateSystem::Date1904 {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Book,
                severity: Severity::Weakness,
                message: "Workbook uses 1904 date system. This can cause date calculation \
                          issues when sharing files between systems."
                    .to_owned(),
            });
        }
    }
}

/// `SRS-VBA1101`: the workbook holds macros or scripts, which the model lists and never runs.
pub struct Macros;

impl Rule for Macros {
    fn id(&self) -> RuleId {
        "SRS-VBA1101"
    }

    fn check(&self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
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
    use sheetrs_core::{MacroKind, MacroModule};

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
    fn the_1904_system_is_reported_once() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        assert!(!ids(&workbook).contains(&"PXL-FILE1003"));
        workbook.set_date_system(DateSystem::Date1904);
        assert_eq!(
            ids(&workbook)
                .iter()
                .filter(|id| **id == "PXL-FILE1003")
                .count(),
            1
        );
    }

    #[test]
    fn a_custom_date_system_is_not_the_1904_one() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        workbook.set_date_system(DateSystem::Custom { zero: 0 });
        assert!(!ids(&workbook).contains(&"PXL-FILE1003"));
    }

    #[test]
    fn macros_are_reported_once_however_many_modules() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        assert!(!ids(&workbook).contains(&"SRS-VBA1101"));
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
                .filter(|id| **id == "SRS-VBA1101")
                .count(),
            1
        );
    }
}
