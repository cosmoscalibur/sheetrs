//! What a rule reports and how a report counts it.

use sheetrs_core::CellPos;

/// The identifier of a rule, as `perfectxl/date-1904-system-enabled`.
pub type RuleId = &'static str;

/// How serious a violation is.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum Severity {
    /// A defect that can make a result wrong.
    Risk,
    /// A practice that makes a defect likely or hard to find.
    Weakness,
    /// A fact that a reviewer should know.
    Observation,
}

/// What a violation is about: the workbook, a sheet or a cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Scope {
    /// The whole workbook.
    Book,
    /// A sheet, by index.
    Sheet(usize),
    /// A cell of a sheet, by index.
    Cell(usize, CellPos),
}

/// What a rule found.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Violation {
    /// The rule that reports it.
    pub rule: RuleId,
    /// What it is about.
    pub scope: Scope,
    /// How serious it is.
    pub severity: Severity,
    /// What a reader is told.
    pub message: String,
}

/// The violations that a run found, and how many there are of each severity.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Report {
    violations: Vec<Violation>,
}

impl Report {
    pub(crate) fn new(violations: Vec<Violation>) -> Self {
        Self { violations }
    }

    /// The violations, in the order of the rules and then of the workbook.
    #[must_use]
    pub fn violations(&self) -> &[Violation] {
        &self.violations
    }

    /// How many violations have `severity`.
    #[must_use]
    pub fn count(&self, severity: Severity) -> usize {
        self.violations
            .iter()
            .filter(|violation| violation.severity == severity)
            .count()
    }
}
