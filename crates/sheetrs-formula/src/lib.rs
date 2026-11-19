//! Parser, tree and printer of spreadsheet formulas.

pub mod ast;
pub mod catalog;
mod parse;
mod print;
mod shift;

pub use parse::{Context, Error, parse};
pub use print::{Dialect, print};
pub use shift::shift;

/// The prefix of a formula in ODS.
const ODS_PREFIX: &str = "of:=";

/// Writes the formula `text`, which is in the grammar `from`, in the grammar `to`. A formula in
/// ODS keeps its `of:=` prefix, in `text` and in the result. The text that cannot be read is
/// returned as it is.
///
/// # Errors
///
/// [`Error`] when `text` is in ODS and its prefix is not `of:=`, which is the only one that is
/// read.
pub fn translate(
    text: &str,
    from: Dialect,
    to: Dialect,
    context: Context<'_>,
) -> Result<String, Error> {
    let body = match from {
        Dialect::Ooxml => text,
        Dialect::OpenFormula => text.strip_prefix(ODS_PREFIX).ok_or(Error)?,
    };
    let written = match parse(body, from, context) {
        Ok(expression) => print(&expression, to),
        Err(_) => body.to_owned(),
    };
    Ok(match to {
        Dialect::Ooxml => written,
        Dialect::OpenFormula => format!("{ODS_PREFIX}{written}"),
    })
}
