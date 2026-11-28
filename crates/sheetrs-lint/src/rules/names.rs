//! The rules about the defined names of a workbook.

use sheetrs_core::Workbook;

use crate::{Config, Rule, RuleId, Scope, Severity, Violation};

/// `ERR101`: a name whose expression holds `#REF!`, because what it pointed at was deleted, with or without
/// a sheet before it (`Sheet1!#REF!`). The rule reads the definition and not the formulas that use it, so a
/// broken name that nobody uses is reported too. One violation of the workbook for each name, in the order of
/// the names.
pub struct BrokenName;

impl Rule for BrokenName {
    fn id(&self) -> RuleId {
        "ERR101"
    }

    fn check(&self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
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
                severity: Severity::Error,
                message: format!(
                    "Named range '{}' has broken reference: {}",
                    name.name, name.expression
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
    fn a_name_with_a_lost_reference_is_an_error_in_the_order_of_the_names() {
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
                hidden: false,
            });
        }
        let report = Linter::default().lint(&workbook);
        let found: Vec<_> = report
            .violations()
            .iter()
            .filter(|violation| violation.rule == "ERR101")
            .collect();
        assert_eq!(
            found.iter().map(|v| v.message.as_str()).collect::<Vec<_>>(),
            [
                "Named range 'Alpha' has broken reference: SUM(Sheet1!A1,#REF!)",
                "Named range 'Zeta' has broken reference: Sheet1!#REF!",
            ]
        );
        assert!(found.iter().all(|v| v.severity == Severity::Error));
    }
}
