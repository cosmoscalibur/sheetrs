//! The linter: rules that read a workbook as the model holds it and report what a reviewer
//! should look at. The rules and their parameters are described in `docs/specs/lint`.

mod config;
mod excelint;
mod formulas;
mod groups;
pub mod rules;
mod violation;

pub use config::{Config, Steps};
pub use violation::{Report, RuleId, Scope, Severity, Violation};

use sheetrs_core::Workbook;

/// A rule of the linter.
pub trait Rule {
    /// The identifier of the rule, as `perfectxl/date-1904-system-enabled`.
    fn id(&self) -> RuleId;

    /// Adds to `found` what the rule reports on `workbook`.
    fn check(&self, workbook: &Workbook, config: &Config, found: &mut Vec<Violation>);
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
    pub fn lint(&self, workbook: &Workbook) -> Report {
        let mut found = Vec::new();
        for rule in &self.rules {
            rule.check(workbook, &self.config, &mut found);
        }
        Report::new(found)
    }
}

impl Default for Linter {
    fn default() -> Self {
        Self::new(Config::default())
    }
}
