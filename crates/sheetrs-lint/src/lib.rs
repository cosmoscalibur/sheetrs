//! The linter: rules that read a workbook as the model holds it and report what a reviewer
//! should look at. The rules and their parameters are described in `docs/specs/lint`.

mod config;
mod excelint;
mod formulas;
mod groups;
mod ranges;
pub mod rules;
mod violation;

pub use config::{Config, Steps};
pub use formulas::{FormulaCell, visit_formulas};
pub use violation::{Report, RuleId, Scope, Severity, Violation};

use sheetrs_core::Workbook;

/// A rule of the linter. A run calls [`Rule::check`] on every rule, then [`Rule::check_formula`] on every rule for
/// each formula of the workbook, then [`Rule::finish`] on every rule.
pub trait Rule {
    /// The identifier of the rule, as `perfectxl/date-1904-system-enabled`.
    fn id(&self) -> RuleId;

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
}

impl Linter {
    /// A linter with every rule, in the order of their identifiers.
    #[must_use]
    pub fn new(config: Config) -> Self {
        Self {
            config,
            rules: rules::all(),
        }
    }

    /// The violations of the rules that `workbook` breaks.
    #[must_use]
    pub fn lint(&mut self, workbook: &Workbook) -> Report {
        let config = &self.config;
        // The rules see the formulas interleaved; each one fills its own list so that the report keeps the order
        // of the rules.
        let mut found: Vec<Vec<Violation>> = vec![Vec::new(); self.rules.len()];
        for (rule, found) in self.rules.iter_mut().zip(&mut found) {
            rule.check(workbook, config, found);
        }
        visit_formulas(workbook, |formula| {
            for (rule, found) in self.rules.iter_mut().zip(&mut found) {
                rule.check_formula(formula, config, found);
            }
        });
        for (rule, found) in self.rules.iter_mut().zip(&mut found) {
            rule.finish(workbook, config, found);
        }
        Report::new(found.into_iter().flatten().collect())
    }
}

impl Default for Linter {
    fn default() -> Self {
        Self::new(Config::default())
    }
}
