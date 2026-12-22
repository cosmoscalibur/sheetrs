//! The linter: rules that read a workbook as the model holds it and report what a reviewer
//! should look at. The rules and their parameters are described in `docs/specs/lint`.

mod config;
mod excelint;
mod formulas;
mod groups;
pub mod output;
mod ranges;
pub mod rules;
mod settings;
mod violation;

pub use config::{Config, Steps};
pub use formulas::{FormulaCell, visit_formulas};
pub use settings::{Settings, SettingsError};
pub use violation::{Report, RuleId, Scope, Severity, Violation};

use std::collections::HashSet;

use sheetrs_core::{Workbook, is_same_name};

/// A rule of the linter. A run calls [`Rule::check`] on every rule that runs, then [`Rule::check_formula`] on each
/// of them for each formula of the workbook when one of them reads formulas, then [`Rule::finish`] on each.
pub trait Rule {
    /// The identifier of the rule, as `perfectxl/date-1904-system-enabled`.
    fn id(&self) -> RuleId;

    /// Every identifier that the rule reports under; a check that grades one thing several ways (the settings of
    /// calculation, the chain of the complexity of a formula) is one rule with several identifiers.
    fn ids(&self) -> Vec<RuleId> {
        vec![self.id()]
    }

    /// Whether the rule reads the formulas through [`Rule::check_formula`]; the walk over the formulas is done only
    /// when a rule that runs reads them.
    fn reads_formulas(&self) -> bool {
        false
    }

    /// Adds to `found` what the rule reports on `workbook` as a whole, and takes from it what the rule needs to read
    /// the formulas.
    fn check(&mut self, _workbook: &Workbook, _config: &Config, _found: &mut Vec<Violation>) {}

    /// Adds to `found` what the rule reports on `formula`, or keeps what [`Rule::finish`] reports.
    fn check_formula(
        &mut self,
        _formula: &FormulaCell<'_>,
        _config: &Config,
        _found: &mut Vec<Violation>,
    ) {
    }

    /// Adds to `found` what the rule kept from the formulas, and leaves the rule ready for another workbook.
    fn finish(&mut self, _workbook: &Workbook, _config: &Config, _found: &mut Vec<Violation>) {}
}

/// The rules that run on a workbook with a configuration.
pub struct Linter {
    config: Config,
    rules: Vec<Box<dyn Rule>>,
    /// The identifiers that are reported; a rule none of whose identifiers is here does not run.
    selected: HashSet<RuleId>,
    /// The least serious severity that is reported.
    floor: Severity,
    /// The rules that report nothing about a sheet, by its name.
    ignored_on_sheets: Vec<(String, HashSet<RuleId>)>,
}

impl Linter {
    /// A linter with every rule, in the order of their identifiers, that reports every severity.
    #[must_use]
    pub fn new(config: Config) -> Self {
        Self::select(
            config,
            rules::ids().into_iter().collect(),
            Severity::Observation,
        )
    }

    /// A linter with the rules, the parameters and the severities that `settings` select.
    ///
    /// # Errors
    ///
    /// A selector of `settings` that names no rule.
    pub fn configured(settings: &Settings) -> Result<Self, SettingsError> {
        let mut linter = Self::select(
            settings.config.clone(),
            settings.selected()?,
            settings.severity,
        );
        let ids = rules::ids();
        linter.ignored_on_sheets = settings
            .ignore_on_sheets
            .iter()
            .map(|(sheet, selectors)| {
                let ignored = selectors
                    .iter()
                    .flat_map(|selector| settings::matching(&ids, selector))
                    .collect();
                (sheet.clone(), ignored)
            })
            .collect();
        Ok(linter)
    }

    fn select(config: Config, selected: HashSet<RuleId>, floor: Severity) -> Self {
        let rules = rules::all()
            .into_iter()
            .filter(|rule| rule.ids().iter().any(|id| selected.contains(id)))
            .collect();
        Self {
            config,
            rules,
            selected,
            floor,
            ignored_on_sheets: Vec::new(),
        }
    }

    /// The identifiers that this linter reports, in the order of the rules.
    #[must_use]
    pub fn rule_ids(&self) -> Vec<RuleId> {
        self.rules
            .iter()
            .flat_map(|rule| rule.ids())
            .filter(|id| self.selected.contains(id))
            .collect()
    }

    /// Whether a run walks the formulas, which it does only when a rule that runs reads them.
    #[must_use]
    pub fn reads_formulas(&self) -> bool {
        self.rules.iter().any(|rule| rule.reads_formulas())
    }

    /// The violations of the rules that `workbook` breaks.
    #[must_use]
    pub fn lint(&mut self, workbook: &Workbook) -> Report {
        let reads_formulas = self.reads_formulas();
        let config = &self.config;
        // The rules see the formulas interleaved; each one fills its own list so that the report keeps the order
        // of the rules.
        let mut found: Vec<Vec<Violation>> = vec![Vec::new(); self.rules.len()];
        for (rule, found) in self.rules.iter_mut().zip(&mut found) {
            rule.check(workbook, config, found);
        }
        if reads_formulas {
            let own: Vec<&Config> = workbook
                .sheets()
                .map(|view| config.of(view.name()))
                .collect();
            visit_formulas(workbook, |formula| {
                let config = own[formula.sheet];
                for (rule, found) in self.rules.iter_mut().zip(&mut found) {
                    rule.check_formula(formula, config, found);
                }
            });
        }
        for (rule, found) in self.rules.iter_mut().zip(&mut found) {
            rule.finish(workbook, config, found);
            debug_assert!(
                found
                    .iter()
                    .all(|violation| rule.ids().contains(&violation.rule)),
                "{} reports under an identifier that it does not declare",
                rule.id()
            );
        }
        let names: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
        let ignored = |violation: &Violation| {
            let (Scope::Sheet(sheet) | Scope::Cell(sheet, _) | Scope::Range(sheet, ..)) =
                violation.scope
            else {
                return false;
            };
            self.ignored_on_sheets.iter().any(|(name, rules)| {
                is_same_name(name, names[sheet]) && rules.contains(&violation.rule)
            })
        };
        Report::new(
            found
                .into_iter()
                .flatten()
                .filter(|violation| {
                    self.selected.contains(violation.rule)
                        && violation.severity <= self.floor
                        && !ignored(violation)
                })
                .collect(),
        )
    }
}

impl Default for Linter {
    fn default() -> Self {
        Self::new(Config::default())
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellPos, DateSystem, Formula, Value};

    use super::*;

    fn configured(toml: &str) -> Linter {
        Linter::configured(&Settings::from_toml(toml).expect("settings")).expect("linter")
    }

    #[test]
    fn only_the_selected_rules_run() {
        let book_rules =
            configured(r#"select = ["perfectxl/date-1904-system-enabled", "sheetrs/many-sheets"]"#);
        assert_eq!(
            book_rules.rule_ids(),
            ["sheetrs/many-sheets", "perfectxl/date-1904-system-enabled"]
        );
        let formula_rule = configured(r#"select = ["sheetrs/nested-if"]"#);
        assert_eq!(formula_rule.rule_ids(), ["sheetrs/nested-if"]);
    }

    #[test]
    fn the_formulas_are_not_walked_for_rules_that_do_not_read_them() {
        let book_rules =
            configured(r#"select = ["perfectxl/date-1904-system-enabled", "sheetrs/many-sheets"]"#);
        assert!(!book_rules.reads_formulas());
    }

    #[test]
    fn the_formulas_are_walked_for_a_rule_that_reads_them() {
        assert!(configured(r#"select = ["sheetrs/nested-if"]"#).reads_formulas());
    }

    #[test]
    fn a_linter_without_a_selection_runs_every_rule() {
        assert_eq!(Linter::default().rule_ids(), rules::ids());
    }

    #[test]
    fn each_rule_selected_alone_reports_what_it_reports_in_a_whole_run() {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Sheet1");
        for (row, text) in [
            (0, "IF(A1>0,IF(A2>0,IF(A3>0,IF(A4>0,IF(A5>0,IF(A6>0,1))))))"),
            (1, "NOW()+1.5"),
            (2, "SUM(A1:A3,A2)"),
            (3, "VLOOKUP(1,A:A,1)"),
            (4, "Sheet1!A1+A1++B1"),
            (5, "SUM(A20:A22"),
            (6, "A1+\"\""),
        ] {
            sheet
                .set(
                    CellPos { row, col: 1 },
                    &Cell {
                        value: Value::Number(1.0),
                        formula: Some(Formula::Text(text.to_owned())),
                        stale: false,
                    },
                )
                .expect("cell");
        }
        sheet.finish();
        let whole = Linter::default().lint(&workbook);
        for fires in [
            "sheetrs/nested-if",
            "perfectxl/volatile-function",
            "perfectxl/double-operator",
        ] {
            assert!(
                whole
                    .violations()
                    .iter()
                    .any(|violation| violation.rule == fires),
                "{fires}"
            );
        }
        for id in rules::ids() {
            let alone = Linter::configured(&Settings {
                select: Some(vec![id.to_owned()]),
                ..Settings::default()
            })
            .expect("linter")
            .lint(&workbook);
            let expected: Vec<&Violation> = whole
                .violations()
                .iter()
                .filter(|violation| violation.rule == id)
                .collect();
            assert_eq!(
                alone.violations().iter().collect::<Vec<_>>(),
                expected,
                "{id}"
            );
        }
    }

    /// The identifiers that `linter` reports for a workbook of the 1904 system whose only formula is `NOW()+1.5`.
    fn ids_of_the_volatile_book(linter: &mut Linter) -> Vec<RuleId> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Sheet1");
        sheet
            .set(
                CellPos { row: 0, col: 0 },
                &Cell {
                    value: Value::Number(1.0),
                    formula: Some(Formula::Text("NOW()+1.5".to_owned())),
                    stale: false,
                },
            )
            .expect("cell");
        sheet.finish();
        workbook.set_date_system(DateSystem::Date1904);
        linter
            .lint(&workbook)
            .violations()
            .iter()
            .map(|violation| violation.rule)
            .collect()
    }

    #[test]
    fn the_identifiers_selected_by_name_are_reported() {
        let ids = ids_of_the_volatile_book;
        assert_eq!(
            ids(&mut configured(
                r#"select = ["perfectxl/hardcoded-number-in-formula", "perfectxl/volatile-function", "perfectxl/date-1904-system-enabled"]"#
            )),
            [
                "perfectxl/hardcoded-number-in-formula",
                "perfectxl/volatile-function",
                "perfectxl/date-1904-system-enabled"
            ]
        );
    }

    #[test]
    fn an_identifier_left_out_of_a_rule_is_not_reported() {
        let ids = ids_of_the_volatile_book;
        assert_eq!(
            ids(&mut configured(
                "select = [\"perfectxl\"]\nignore = [\"perfectxl/date-1904-system-enabled\"]"
            )),
            [
                "perfectxl/hardcoded-number-in-formula",
                "perfectxl/volatile-function"
            ]
        );
    }

    #[test]
    fn a_severity_under_the_floor_is_not_reported() {
        let ids = ids_of_the_volatile_book;
        assert_eq!(
            ids(&mut configured(
                "select = [\"perfectxl\"]\nseverity = \"risk\""
            )),
            ["perfectxl/hardcoded-number-in-formula"]
        );
    }

    #[test]
    fn an_identifier_left_out_of_a_rule_and_a_severity_floor_apply_together() {
        let ids = ids_of_the_volatile_book;
        assert_eq!(
            ids(&mut configured(
                "select = [\"perfectxl\"]\nignore = [\"perfectxl/date-1904-system-enabled\"]\nseverity = \"risk\""
            )),
            ["perfectxl/hardcoded-number-in-formula"]
        );
    }

    #[test]
    fn a_sheet_sets_its_own_parameters_and_ignores_rules() {
        let mut workbook = sheetrs_core::Workbook::new();
        for name in ["Data", "Notes", "Raw"] {
            let mut sheet = workbook.sheet_builder(name);
            let long = Cell {
                value: Value::Text("a long text".into()),
                formula: None,
                stale: false,
            };
            sheet.set(CellPos { row: 0, col: 0 }, &long).expect("cell");
            sheet.finish();
        }
        let mut linter = configured(
            r#"
select = ["sheetrs/long-text"]

[sheets."notes".parameters]
max_text_length = 100

[sheets.Raw]
ignore = ["sheetrs"]

[parameters]
max_text_length = 5
"#,
        );
        let scopes: Vec<usize> = linter
            .lint(&workbook)
            .violations()
            .iter()
            .filter_map(|violation| match violation.scope {
                Scope::Sheet(sheet) | Scope::Cell(sheet, _) | Scope::Range(sheet, ..) => {
                    Some(sheet)
                }
                Scope::Book => None,
            })
            .collect();
        assert_eq!(scopes, [0]);
    }

    #[test]
    fn a_sheet_cannot_set_a_parameter_of_the_workbook() {
        let refused = Settings::from_toml("[sheets.Data.parameters]\nmax_sheets = 3\n");
        assert_eq!(
            refused.map(|_| ()).map_err(|error| error.to_string()),
            Err("line 2: max_sheets is a parameter of the workbook, not of a sheet".to_owned())
        );
    }
}
