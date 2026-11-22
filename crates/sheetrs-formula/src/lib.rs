//! Parser, tree and printer of spreadsheet formulas.

mod adjust;
pub mod ast;
pub mod catalog;
mod collation;
mod collation_data;
mod datefmt;
mod dates;
mod datetext;
mod deps;
mod eval;
mod fmath;
mod format;
mod functions;
mod leaves;
mod loaded;
mod locale_scope;
mod matcher;
mod numbers;
mod parse;
mod print;
mod relocate;
mod rename;
mod resolve;
mod shift;

pub use adjust::{
    Axis, Deletion, Edit, Insertion, adjust_span, delete_span, insert_span,
    span as span_after_deletion, span_after_insertion,
};
pub use deps::{Defined, Reads, precedents, reads};
pub use eval::{Array, Compiled, Resolver, Site, compile, evaluate};
pub use leaves::map_leaves;
pub use loaded::{Grammar, grammar_prefix, keeps_cached_result};
pub use parse::{Context, Error, parse, parse_at};
pub use print::{Dialect, print, print_at, print_native, sheet_name};
pub use relocate::{Relocation, relocate};
pub use rename::map_sheets;
pub use resolve::{Resolved, find_name, resolve};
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

/// The expression of a defined name, written in a grammar.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NameText {
    /// The expression, without `of:=`. In ODS, the address of a range has no brackets.
    pub text: String,
    /// Whether the name is a range (a reference and nothing else): ODS saves it as a range with
    /// an address and not as an expression.
    pub is_range: bool,
}

/// Whether the text of a name in ODS is the address of a range: `$Sheet.A1:.B2` or `#REF!`.
fn is_address(text: &str) -> bool {
    text == "#REF!" || (text.starts_with('$') && !text.contains(['(', '[', '+', '&', ';']))
}

/// Reads the expression `text` of a name, which is in the grammar `dialect`; in ODS a name that is
/// a range holds an address, which is read as the reference it is.
///
/// # Errors
///
/// [`Error`] when `text` is not an expression.
pub fn parse_name(text: &str, dialect: Dialect, context: Context<'_>) -> Result<ast::Expr, Error> {
    if dialect == Dialect::OpenFormula && is_address(text) {
        parse(&format!("[{text}]"), dialect, context)
    } else {
        parse(text, dialect, context)
    }
}

/// Writes the expression `text` of a name, which is in the grammar `from`, in the grammar `to`.
/// A name in ODS that is a range holds an address, which is read as the reference it is.
/// The text that cannot be read is returned as it is.
#[must_use]
pub fn translate_name(text: &str, from: Dialect, to: Dialect, context: Context<'_>) -> NameText {
    let parsed = parse_name(text, from, context);
    let Ok(expression) = parsed else {
        return NameText {
            text: text.to_owned(),
            is_range: false,
        };
    };
    let range = matches!(
        expression.kind,
        ast::Kind::Reference(_) | ast::Kind::ReferenceError
    ) && expression.before.is_empty();
    let written = print(&expression, to);
    let text = match (to, range) {
        (Dialect::OpenFormula, true) => written
            .strip_prefix('[')
            .and_then(|rest| rest.strip_suffix(']'))
            .unwrap_or(&written)
            .to_owned(),
        _ => written,
    };
    NameText {
        text,
        is_range: range,
    }
}
