//! The rules about how the workbook is set up to calculate, what the file says of itself, how many conditional formats
//! a sheet has and how its formulas are protected.

use sheetrs_core::{CalculationMode, CellPos, DateSystem, LinkUpdate, Workbook};

use crate::groups::report;
use crate::{Config, Rule, RuleId, Scope, Severity, Violation};

fn book(found: &mut Vec<Violation>, rule: RuleId, severity: Severity, message: &str) {
    found.push(Violation {
        rule,
        scope: Scope::Book,
        severity,
        message: message.to_owned(),
    });
}

/// The checks of `PerfectXL` about the calculation of the workbook, each a rule of its own: `perfectxl/iterative-calculation-enabled`
/// (a risk, because iteration hides circular references), `perfectxl/calculation-set-to-manual` (a risk for manual
/// calculation and a weakness for automatic except data tables), `perfectxl/external-references-updated-without-warning`
/// and `perfectxl/external-references-never-updated-automatically` (a risk each, by the setting of the links).
pub struct CalculationSettings;

impl Rule for CalculationSettings {
    fn id(&self) -> RuleId {
        "perfectxl/iterative-calculation-enabled"
    }

    fn ids(&self) -> Vec<RuleId> {
        vec![
            "perfectxl/iterative-calculation-enabled",
            "perfectxl/calculation-set-to-manual",
            "perfectxl/external-references-updated-without-warning",
            "perfectxl/external-references-never-updated-automatically",
        ]
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let settings = workbook.settings();
        if settings.iteration.enabled {
            book(
                found,
                "perfectxl/iterative-calculation-enabled",
                Severity::Risk,
                "Iterative calculation is enabled: circular references are calculated instead of reported.",
            );
        }
        match settings.calculation {
            CalculationMode::Automatic => {}
            CalculationMode::Manual => book(
                found,
                "perfectxl/calculation-set-to-manual",
                Severity::Risk,
                "Calculation is set to manual: formulas may show values that are not up to date.",
            ),
            CalculationMode::AutomaticExceptTables => book(
                found,
                "perfectxl/calculation-set-to-manual",
                Severity::Weakness,
                "Calculation is set to automatic except for data tables.",
            ),
        }
        match settings.link_update {
            LinkUpdate::Always => book(
                found,
                "perfectxl/external-references-updated-without-warning",
                Severity::Risk,
                "Links to other workbooks are updated on load without asking.",
            ),
            LinkUpdate::Never => book(
                found,
                "perfectxl/external-references-never-updated-automatically",
                Severity::Risk,
                "Links to other workbooks are never updated automatically.",
            ),
            LinkUpdate::OnRequest | LinkUpdate::Global => {}
        }
    }
}

/// The checks of `PerfectXL` about the file: `perfectxl/old-file-type` (`.xls` and `.xlt`, a weakness),
/// `perfectxl/large-file-size` (a weakness from 10 MiB and a risk over 25 MiB) and `perfectxl/old-spreadsheet` (a weakness
/// when it was created five years or more before the moment that `Config::now` gives).
/// What the file properties do not say is not reported.
pub struct FileProperties;

const MEBIBYTE: u64 = 1024 * 1024;
const FIVE_YEARS_IN_DAYS: f64 = 5.0 * 365.25;

impl Rule for FileProperties {
    fn id(&self) -> RuleId {
        "perfectxl/old-file-type"
    }

    fn ids(&self) -> Vec<RuleId> {
        vec![
            "perfectxl/old-file-type",
            "perfectxl/large-file-size",
            "perfectxl/old-spreadsheet",
        ]
    }

    fn check(&mut self, workbook: &Workbook, config: &Config, found: &mut Vec<Violation>) {
        let file = workbook.file_properties();
        if file.extension.as_deref().is_some_and(|extension| {
            ["xls", "xlt"]
                .iter()
                .any(|old| extension.eq_ignore_ascii_case(old))
        }) {
            book(
                found,
                "perfectxl/old-file-type",
                Severity::Weakness,
                "The file has an outdated format (.xls or .xlt).",
            );
        }
        match file.size {
            Some(size) if size > 25 * MEBIBYTE => book(
                found,
                "perfectxl/large-file-size",
                Severity::Risk,
                "The file is larger than 25 MiB.",
            ),
            Some(size) if size >= 10 * MEBIBYTE => book(
                found,
                "perfectxl/large-file-size",
                Severity::Weakness,
                "The file is between 10 and 25 MiB.",
            ),
            _ => {}
        }
        if let (Some(created), Ok((now, _))) =
            (file.created, config.now.serial(DateSystem::Date1900))
            && now - created >= FIVE_YEARS_IN_DAYS
        {
            book(
                found,
                "perfectxl/old-spreadsheet",
                Severity::Weakness,
                "The workbook was created five years ago or more.",
            );
        }
    }
}

/// `perfectxl/many-conditional-format-rules`: a sheet with more than 25 conditional format rules, a weakness. Each entry
/// of a conditional format is a rule.
pub struct ConditionalFormatRules;

const MOST_CONDITIONAL_RULES: usize = 25;

impl Rule for ConditionalFormatRules {
    fn id(&self) -> RuleId {
        "perfectxl/many-conditional-format-rules"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for (sheet, view) in workbook.sheets().enumerate() {
            let rules: usize = view
                .conditional_formats()
                .iter()
                .map(|format| format.entries.len())
                .sum();
            if rules > MOST_CONDITIONAL_RULES {
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Sheet(sheet),
                    severity: Severity::Weakness,
                    message: format!("The sheet has {rules} conditional format rules."),
                });
            }
        }
    }
}

/// The checks of `PerfectXL` about the protection of formulas: `perfectxl/unprotected-formula` (a formula in a cell that
/// is not locked: a risk on a protected sheet and a weakness on one that is not) and `perfectxl/hidden-formula` (a
/// formula marked as hidden: a weakness on a protected sheet, where it is hidden for real, and an observation on one
/// that is not). The cells that touch are one violation of the sheet, with their box.
pub struct FormulaProtection;

impl Rule for FormulaProtection {
    fn id(&self) -> RuleId {
        "perfectxl/unprotected-formula"
    }

    fn ids(&self) -> Vec<RuleId> {
        vec!["perfectxl/unprotected-formula", "perfectxl/hidden-formula"]
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for (sheet, view) in workbook.sheets().enumerate() {
            let protected = view.is_protected();
            let mut unlocked: Vec<(usize, CellPos)> = Vec::new();
            let mut hidden: Vec<(usize, CellPos)> = Vec::new();
            for (pos, cell) in view.cells() {
                if cell.formula.is_none() {
                    continue;
                }
                let protection = workbook.protection_of(sheet, pos);
                if !protection.locked {
                    unlocked.push((sheet, pos));
                }
                if protection.formula_hidden {
                    hidden.push((sheet, pos));
                }
            }
            let (unlocked_severity, hidden_severity) = if protected {
                (Severity::Risk, Severity::Weakness)
            } else {
                (Severity::Weakness, Severity::Observation)
            };
            report(
                found,
                "perfectxl/unprotected-formula",
                unlocked_severity,
                &unlocked,
                |place| format!("Unlocked formula cells in range: {place}"),
            );
            report(
                found,
                "perfectxl/hidden-formula",
                hidden_severity,
                &hidden,
                |place| format!("Formula cells marked as hidden in range: {place}"),
            );
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{
        Cell, CellProtection, CellStyle, ConditionOperator, ConditionalEntry, ConditionalFormat,
        Formula, Settings, Value,
    };

    use super::*;
    use crate::Linter;
    use sheetrs_calc::Clock;

    fn found(workbook: &Workbook, config: Config) -> Vec<(RuleId, Severity)> {
        Linter::new(config)
            .lint(workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule.starts_with("perfectxl/"))
            .map(|violation| (violation.rule, violation.severity))
            .collect()
    }

    fn empty() -> Workbook {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        workbook
    }

    fn with_settings(
        iteration: bool,
        calculation: CalculationMode,
        link_update: LinkUpdate,
    ) -> Vec<(RuleId, Severity)> {
        let mut workbook = empty();
        let mut settings = Settings::default();
        settings.iteration.enabled = iteration;
        settings.calculation = calculation;
        settings.link_update = link_update;
        workbook.set_settings(settings);
        found(&workbook, Config::default())
    }

    #[test]
    fn iterative_calculation_is_a_risk() {
        let all = with_settings(true, CalculationMode::Manual, LinkUpdate::Always);
        assert!(all.contains(&("perfectxl/iterative-calculation-enabled", Severity::Risk)));
    }

    #[test]
    fn manual_calculation_is_a_risk() {
        let all = with_settings(true, CalculationMode::Manual, LinkUpdate::Always);
        assert!(all.contains(&("perfectxl/calculation-set-to-manual", Severity::Risk)));
    }

    #[test]
    fn updating_external_references_without_a_warning_is_a_risk() {
        let all = with_settings(true, CalculationMode::Manual, LinkUpdate::Always);
        assert!(all.contains(&(
            "perfectxl/external-references-updated-without-warning",
            Severity::Risk
        )));
    }

    #[test]
    fn automatic_calculation_except_tables_is_a_weakness() {
        let all = with_settings(
            false,
            CalculationMode::AutomaticExceptTables,
            LinkUpdate::Never,
        );
        assert!(all.contains(&("perfectxl/calculation-set-to-manual", Severity::Weakness)));
    }

    #[test]
    fn never_updating_external_references_automatically_is_a_risk() {
        let all = with_settings(
            false,
            CalculationMode::AutomaticExceptTables,
            LinkUpdate::Never,
        );
        assert!(all.contains(&(
            "perfectxl/external-references-never-updated-automatically",
            Severity::Risk
        )));
    }

    #[test]
    fn iterative_calculation_disabled_is_not_reported() {
        let all = with_settings(
            false,
            CalculationMode::AutomaticExceptTables,
            LinkUpdate::Never,
        );
        assert!(!all.iter().any(|(id, _)| id.contains("iterative")));
    }

    fn file_of(created: Option<f64>, size: u64, extension: &str) -> Workbook {
        let mut workbook = empty();
        workbook.set_file_properties(sheetrs_core::FileProperties {
            created,
            size: Some(size),
            extension: Some(extension.to_owned()),
        });
        workbook
    }

    fn at(serial: f64) -> Config {
        Config {
            now: Clock::Fixed(serial),
            ..Config::default()
        }
    }

    const OLD: (RuleId, Severity) = ("perfectxl/old-spreadsheet", Severity::Weakness);

    #[test]
    fn a_large_file_of_an_old_type_is_graded_by_its_type_and_by_its_size() {
        let all = found(&file_of(None, 30 * MEBIBYTE, "XLS"), Config::default());
        assert_eq!(
            all,
            [
                ("perfectxl/old-file-type", Severity::Weakness),
                ("perfectxl/large-file-size", Severity::Risk),
            ]
        );
    }

    #[test]
    fn a_file_of_a_medium_size_is_graded_a_weakness() {
        let all = found(&file_of(None, 12 * MEBIBYTE, "xlsx"), Config::default());
        assert_eq!(all, [("perfectxl/large-file-size", Severity::Weakness)]);
    }

    #[test]
    fn a_workbook_created_more_than_five_years_before_the_clock_is_old() {
        let workbook = file_of(Some(40_000.0), MEBIBYTE, "xlsx");
        assert_eq!(found(&workbook, at(40_000.0 + 6.0 * 365.25)), [OLD]);
    }

    #[test]
    fn a_workbook_created_less_than_five_years_before_the_clock_is_not_old() {
        let workbook = file_of(Some(40_000.0), MEBIBYTE, "xlsx");
        assert_eq!(found(&workbook, at(40_000.0 + 4.0 * 365.25)), []);
    }

    #[test]
    fn the_age_threshold_is_1826_25_days_inclusive() {
        let workbook = file_of(Some(40_000.0), MEBIBYTE, "xlsx");
        assert_eq!(found(&workbook, at(40_000.0 + 1826.25)), [OLD]);
    }

    #[test]
    fn a_workbook_a_day_short_of_the_age_threshold_is_not_old() {
        let workbook = file_of(Some(40_000.0), MEBIBYTE, "xlsx");
        assert_eq!(found(&workbook, at(40_000.0 + 1825.25)), []);
    }

    #[test]
    fn a_workbook_without_a_creation_date_is_not_old() {
        let workbook = file_of(None, MEBIBYTE, "xlsx");
        assert_eq!(found(&workbook, at(100_000.0)), []);
    }

    #[test]
    fn the_local_clock_is_the_default_moment_of_the_age() {
        let workbook = file_of(Some(40_000.0), MEBIBYTE, "xlsx");
        assert_eq!(found(&workbook, Config::default()), [OLD]);
    }

    fn with_conditional_rules(rules: usize) -> Workbook {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        let entry = ConditionalEntry::Condition {
            operator: ConditionOperator::Greater,
            first: "1".to_owned(),
            second: String::new(),
            style: None,
        };
        // Nine entries to a format, so that the rules are counted across the formats of the sheet.
        for entries in [9, 9, rules - 18] {
            sheet.add_conditional_format(ConditionalFormat {
                areas: Vec::new(),
                entries: vec![entry.clone(); entries],
            });
        }
        sheet.finish();
        workbook
    }

    #[test]
    fn a_sheet_with_more_than_25_conditional_rules_is_a_weakness() {
        assert_eq!(
            found(&with_conditional_rules(26), Config::default()),
            [(
                "perfectxl/many-conditional-format-rules",
                Severity::Weakness
            )]
        );
    }

    #[test]
    fn a_sheet_with_more_than_25_conditional_rules_says_how_many() {
        let violations = Linter::default().lint(&with_conditional_rules(26));
        assert_eq!(
            violations
                .violations()
                .iter()
                .filter(|violation| violation.rule == "perfectxl/many-conditional-format-rules")
                .map(|violation| violation.message.as_str())
                .collect::<Vec<_>>(),
            ["The sheet has 26 conditional format rules."]
        );
    }

    #[test]
    fn a_sheet_with_25_conditional_rules_is_not_reported() {
        assert_eq!(found(&with_conditional_rules(25), Config::default()), []);
    }

    #[test]
    fn the_default_link_update_reports_no_external_reference_rule() {
        assert_eq!(found(&empty(), Config::default()), []);
    }

    /// The findings for a workbook whose formula is unlocked and hidden in a sheet that is `protected` or not.
    fn found_with_an_unlocked_and_hidden_formula(protected: bool) -> Vec<(RuleId, Severity)> {
        let mut workbook = Workbook::new();
        let style = workbook.style_for(CellStyle {
            protection: CellProtection {
                locked: false,
                formula_hidden: true,
            },
            ..CellStyle::default()
        });
        let mut sheet = workbook.sheet_builder("Data");
        sheet.set_protected(protected);
        let pos = CellPos { row: 0, col: 0 };
        sheet
            .set(
                pos,
                &Cell {
                    value: Value::Number(0.0),
                    formula: Some(Formula::Text("1+1".to_owned())),
                    stale: false,
                },
            )
            .expect("cell");
        sheet.set_cell_style(pos, style);
        sheet.finish();
        found(&workbook, Config::default())
    }

    #[test]
    fn an_unlocked_formula_is_graded_by_the_protection_of_the_sheet() {
        for (protected, unlocked) in [(false, Severity::Weakness), (true, Severity::Risk)] {
            assert!(
                found_with_an_unlocked_and_hidden_formula(protected)
                    .contains(&("perfectxl/unprotected-formula", unlocked)),
                "{protected}"
            );
        }
    }

    #[test]
    fn a_hidden_formula_is_graded_by_the_protection_of_the_sheet() {
        for (protected, hidden) in [(false, Severity::Observation), (true, Severity::Weakness)] {
            assert!(
                found_with_an_unlocked_and_hidden_formula(protected)
                    .contains(&("perfectxl/hidden-formula", hidden)),
                "{protected}"
            );
        }
    }
}
