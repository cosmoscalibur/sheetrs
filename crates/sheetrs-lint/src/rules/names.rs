//! The rules about the defined names of a workbook.

use std::collections::BTreeMap;

use sheetrs_core::Workbook;

use crate::{Config, FormulaCell, Rule, RuleId, Scope, Severity, Violation};

/// Whether `name` is one that the applications write for their own use, such as the print area of
/// a sheet: `_xlnm.` in XLSX, which the readers give as `Excel_BuiltIn_`.
fn is_reserved(name: &str) -> bool {
    name.starts_with("_xlnm.") || name.starts_with("Excel_BuiltIn_")
}

/// `sheetrs/name-with-lost-reference`: a name whose expression holds `#REF!`, because what it pointed at was deleted, with or without
/// a sheet before it (`Sheet1!#REF!`). The rule reads the definition and not the formulas that use it, so a
/// broken name that nobody uses is reported too. One violation of the workbook for each name, in the order of
/// the names.
pub struct BrokenName;

impl Rule for BrokenName {
    fn id(&self) -> RuleId {
        "sheetrs/name-with-lost-reference"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut broken: Vec<_> = workbook
            .names()
            .iter()
            .filter(|name| name.expression.contains("#REF!"))
            .collect();
        broken.sort_by(|a, b| a.name.cmp(&b.name));
        for name in broken {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Book,
                severity: Severity::Risk,
                message: format!(
                    "Named range '{}' has broken reference: {}",
                    name.name, name.expression
                ),
            });
        }
    }
}

/// `perfectxl/unused-defined-names`: a defined name that occurs in no formula, a calculation that was replaced or deleted. A name is used
/// when its text occurs anywhere in the text of any formula cell: a case-sensitive substring, so `RATE` in
/// `TAX_RATE` or in a string counts as use. The names that the applications reserve are not reported. Names used only outside the cells (conditional formats, validations, other names) are reported. In
/// the order of the names.
#[derive(Default)]
pub struct UnusedName {
    /// The names that no formula seen so far holds, in order.
    pending: Vec<String>,
}

impl Rule for UnusedName {
    fn id(&self) -> RuleId {
        "perfectxl/unused-defined-names"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, _: &mut Vec<Violation>) {
        self.pending = workbook
            .names()
            .iter()
            .map(|name| name.name.clone())
            .filter(|name| !is_reserved(name))
            .collect();
        self.pending.sort_unstable();
        self.pending.dedup();
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        if !self.pending.is_empty() {
            self.pending
                .retain(|name| !formula.text.contains(name.as_str()));
        }
    }

    fn finish(&mut self, _: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for name in std::mem::take(&mut self.pending) {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Book,
                severity: Severity::Observation,
                message: format!("Named range '{name}' is defined but never used"),
            });
        }
    }
}

/// `perfectxl/hidden-defined-names`: a defined name that the interface does not list. The names that the
/// applications reserve are not reported. One violation of the workbook for each name, in
/// the order of the names.
pub struct HiddenName;

impl Rule for HiddenName {
    fn id(&self) -> RuleId {
        "perfectxl/hidden-defined-names"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut hidden: Vec<&str> = workbook
            .names()
            .iter()
            .filter(|name| name.hidden && !is_reserved(&name.name))
            .map(|name| name.name.as_str())
            .collect();
        hidden.sort_unstable();
        for name in hidden {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Book,
                severity: Severity::Observation,
                message: format!("Named range '{name}' is hidden"),
            });
        }
    }
}

/// `sheetrs/name-in-several-scopes`: a name defined in more than one scope (the workbook and a sheet, or two sheets), which means
/// something different according to the sheet of the formula. One violation of the workbook for each name, in
/// the order of the names, with the scopes: the workbook first, then the sheets in the order of the workbook. The
/// names that the applications reserve and names that differ only in case are not reported.
pub struct DuplicateName;

impl Rule for DuplicateName {
    fn id(&self) -> RuleId {
        "sheetrs/name-in-several-scopes"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut scopes: BTreeMap<&str, Vec<Option<usize>>> = BTreeMap::new();
        for name in workbook.names() {
            if !is_reserved(&name.name) {
                scopes.entry(&name.name).or_default().push(name.scope);
            }
        }
        let sheets: Vec<&str> = workbook.sheets().map(|sheet| sheet.name()).collect();
        for (name, mut places) in scopes {
            places.sort_unstable();
            places.dedup();
            if places.len() < 2 {
                continue;
            }
            let places: Vec<String> = places
                .iter()
                .map(|scope| match scope {
                    None => "the workbook".to_owned(),
                    Some(sheet) => {
                        format!("sheet '{}'", sheets.get(*sheet).copied().unwrap_or("?"))
                    }
                })
                .collect();
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Book,
                severity: Severity::Weakness,
                message: format!(
                    "Defined name '{name}' is defined more than once: in {}",
                    places.join(", ")
                ),
            });
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::NamedExpression;

    use super::*;
    use crate::Linter;

    #[test]
    fn a_name_with_a_lost_reference_is_reported_in_the_order_of_the_names() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Sheet1").finish();
        for (name, expression) in [
            ("Zeta", "Sheet1!#REF!"),
            ("Valid", "Sheet1!$A$1:$B$2"),
            ("Alpha", "SUM(Sheet1!A1,#REF!)"),
        ] {
            workbook.define_name(NamedExpression {
                name: name.to_owned(),
                scope: None,
                expression: expression.to_owned(),
                base: sheetrs_core::CellPos { row: 0, col: 0 },
                base_sheet: 0,
                hidden: false,
            });
        }
        let report = Linter::default().lint(&workbook);
        let found: Vec<_> = report
            .violations()
            .iter()
            .filter(|violation| violation.rule == "sheetrs/name-with-lost-reference")
            .collect();
        assert_eq!(
            found.iter().map(|v| v.message.as_str()).collect::<Vec<_>>(),
            [
                "Named range 'Alpha' has broken reference: SUM(Sheet1!A1,#REF!)",
                "Named range 'Zeta' has broken reference: Sheet1!#REF!",
            ]
        );
    }

    #[test]
    fn a_name_with_a_lost_reference_is_a_risk() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Sheet1").finish();
        for (name, expression) in [
            ("Zeta", "Sheet1!#REF!"),
            ("Valid", "Sheet1!$A$1:$B$2"),
            ("Alpha", "SUM(Sheet1!A1,#REF!)"),
        ] {
            workbook.define_name(NamedExpression {
                name: name.to_owned(),
                scope: None,
                expression: expression.to_owned(),
                base: sheetrs_core::CellPos { row: 0, col: 0 },
                base_sheet: 0,
                hidden: false,
            });
        }
        let report = Linter::default().lint(&workbook);
        let found: Vec<_> = report
            .violations()
            .iter()
            .filter(|violation| violation.rule == "sheetrs/name-with-lost-reference")
            .collect();
        assert_eq!(found.len(), 2);
        assert!(found.iter().all(|v| v.severity == Severity::Risk));
    }

    fn named(workbook: &mut Workbook, name: &str, scope: Option<usize>, expression: &str) {
        workbook.define_name(NamedExpression {
            name: name.to_owned(),
            scope,
            expression: expression.to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
    }

    fn messages(workbook: &Workbook, rule: &str) -> Vec<String> {
        Linter::default()
            .lint(workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == rule)
            .map(|violation| violation.message.clone())
            .collect()
    }

    #[test]
    fn a_name_that_no_formula_holds_is_unused() {
        use sheetrs_core::{Cell, CellPos, Formula, Value};
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        sheet
            .set(
                CellPos { row: 0, col: 0 },
                &Cell {
                    value: Value::Number(0.0),
                    formula: Some(Formula::Text("TAX_RATE*2".to_owned())),
                    stale: false,
                },
            )
            .expect("cell");
        sheet.finish();
        for name in [
            "TAX_RATE",
            "RATE",
            "Gone",
            "Alpha",
            "_xlnm.Print_Area",
            "Excel_BuiltIn_Print_Area",
        ] {
            named(&mut workbook, name, None, "Data!$A$1");
        }
        assert_eq!(
            messages(&workbook, "perfectxl/unused-defined-names"),
            [
                "Named range 'Alpha' is defined but never used",
                "Named range 'Gone' is defined but never used",
            ]
        );
    }

    #[test]
    fn a_hidden_name_is_reported_and_a_reserved_one_is_not() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        for (name, hidden) in [
            ("Shown", false),
            ("Secret", true),
            ("_xlnm._FilterDatabase", true),
        ] {
            workbook.define_name(NamedExpression {
                name: name.to_owned(),
                scope: None,
                expression: "Data!$A$1".to_owned(),
                base: sheetrs_core::CellPos { row: 0, col: 0 },
                base_sheet: 0,
                hidden,
            });
        }
        assert_eq!(
            messages(&workbook, "perfectxl/hidden-defined-names"),
            ["Named range 'Secret' is hidden"]
        );
    }

    #[test]
    fn a_name_in_two_scopes_lists_the_workbook_first() {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        workbook.sheet_builder("Other").finish();
        named(&mut workbook, "Tax", Some(1), "Other!$A$1");
        named(&mut workbook, "Tax", None, "Data!$A$1");
        named(&mut workbook, "Tax", Some(0), "Data!$B$1");
        named(&mut workbook, "Solo", Some(0), "Data!$C$1");
        named(&mut workbook, "_xlnm.Print_Area", Some(0), "Data!$A$1");
        named(&mut workbook, "_xlnm.Print_Area", Some(1), "Other!$A$1");
        // The name that the readers give the print area of a sheet.
        named(
            &mut workbook,
            "Excel_BuiltIn_Print_Area",
            Some(0),
            "Data!$A$1",
        );
        named(
            &mut workbook,
            "Excel_BuiltIn_Print_Area",
            Some(1),
            "Other!$A$1",
        );
        assert_eq!(
            messages(&workbook, "sheetrs/name-in-several-scopes"),
            [
                "Defined name 'Tax' is defined more than once: in the workbook, sheet 'Data', sheet 'Other'"
            ]
        );
    }
}
