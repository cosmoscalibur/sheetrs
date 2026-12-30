//! Differential test harness: cases are applied to `LibreOffice`, used as a
//! black-box oracle, and the observed values become the expected output.

pub mod case;
pub mod compare;
pub mod crafted;
pub mod defects;
pub mod formulas;
pub mod lint_data;
pub mod ops;
pub mod oracle;
pub mod stale;
pub mod tolerance;
