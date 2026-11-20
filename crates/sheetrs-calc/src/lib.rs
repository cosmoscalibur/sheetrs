//! Recalculation of the formulas of a workbook, as `LibreOffice` does when it loads it: the
//! formulas that are flagged stale are calculated again, and so are the volatile ones and those that
//! read them, each after the formulas it reads.

mod graph;

use sheetrs_core::{ErrorKind, FormulaGrammar, Value, Workbook};

pub use graph::Report;

/// What a recalculation needs besides the workbook.
#[derive(Debug, Clone, Copy)]
pub struct Options {
    /// The moment of the calculation, as a serial date of the date system of the workbook with
    /// the time as its fraction, which `TODAY` and `NOW` give.
    pub now: f64,
    /// Whether every formula is calculated, as a forced calculation does, instead of the stale
    /// formulas, the volatile ones and those that read them, which is what opening a workbook
    /// calculates.
    pub all: bool,
}

/// Why a recalculation did not finish.
#[derive(Debug)]
pub enum Error {
    /// A result does not fit the tables of the workbook.
    Limit(sheetrs_core::LimitError),
    /// The thread that calculates could not be started.
    Thread(std::io::Error),
    /// A formula reads a chain of formulas longer than the calculation can follow.
    ChainTooLong,
}

impl std::fmt::Display for Error {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Limit(error) => write!(formatter, "a result does not fit the workbook: {error}"),
            Self::Thread(error) => write!(formatter, "the calculation did not start: {error}"),
            Self::ChainTooLong => formatter.write_str("a chain of formulas is too long to follow"),
        }
    }
}

impl std::error::Error for Error {}

impl From<sheetrs_core::LimitError> for Error {
    fn from(error: sheetrs_core::LimitError) -> Self {
        Self::Limit(error)
    }
}

/// The error of a formula that reads itself.
const CIRCULAR: &str = "Err:522";

/// Calculates again the formulas of `workbook` that `LibreOffice` calculates again on load.
///
/// A formula whose text is not read keeps its value.
///
/// # Errors
///
/// [`Error`] when a result does not fit the tables of the workbook, when the calculation cannot
/// start or when a chain of formulas is too long.
pub fn recalculate(workbook: &mut Workbook, options: Options) -> Result<Report, Error> {
    let graph = graph::Graph::of(workbook);
    graph.run(workbook, options)
}

/// The dialect that the formulas of a workbook are written in.
pub(crate) fn dialect(workbook: &Workbook) -> sheetrs_formula::Dialect {
    match workbook.formula_grammar() {
        FormulaGrammar::OpenFormula => sheetrs_formula::Dialect::OpenFormula,
        FormulaGrammar::Ooxml | FormulaGrammar::Native => sheetrs_formula::Dialect::Ooxml,
    }
}

pub(crate) fn circular() -> Value {
    Value::Error(ErrorKind::Other(CIRCULAR.into()))
}
