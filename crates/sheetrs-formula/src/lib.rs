//! Parser, tree and printer of spreadsheet formulas.

mod adjust;
pub mod ast;
pub mod catalog;
mod cell_format;
mod collation;
mod collation_data;
mod conversion;
mod datefmt;
mod dates;
mod datetext;
mod deps;
mod eval;
mod export;
mod fmath;
mod format;
mod functions;
mod labels;
mod leaves;
mod linked;
mod loaded;
mod locale_scope;
mod matcher;
pub mod numbers;
mod parse;
mod print;
mod relocate;
mod rename;
mod resolve;
mod restore;
mod result_format;
mod shape;
mod shift;
mod structured;
mod typed_format;
mod unreadable;
mod unreadable_text;

pub use adjust::{
    Axis, Deletion, Edit, Insertion, adjust_span, delete_span, insert_span, reads_changed_cells,
    reads_own_position, span as span_after_deletion, span_after_insertion, uses_name,
};
pub use conversion::{StringConversion, TextConversion, set_text_conversion, text_conversion};
pub use deps::{Defined, Reach, Reads, precedents, reads};
pub use eval::{
    Array, Choices, Compiled, Place, Replacement, Resolver, Site, approx_equal, compile, evaluate,
    formula_text, typed_input,
};
pub use export::{exported_name, rename_names, starts_with_r1c1, written_name};
pub use format::{boolean_code, edit_text, is_date_code, is_text_code, round_as_shown, shown_text};
pub use labels::{Label, LabelReads, find_label, find_label_reads};
pub use leaves::{map_leaves, visit};
pub use linked::{address_links, reads_link, unread_missing_sheets};
pub use loaded::{Grammar, grammar_prefix, keeps_cached_result};
pub use matcher::engine_pattern;
pub use matcher::search_fold;
pub use parse::continues_name;
pub use parse::{Context, Error, parse, parse_at, parse_typed};
pub use print::{Dialect, print, print_at, print_native, sheet_name};
pub use relocate::{Relocation, relocate};
pub use rename::map_sheets;
pub use resolve::{Resolved, find_name, resolve};
pub use restore::{
    close_brackets, parse_as_loaded, replace_external_operands, restore_formula, rewrite_references,
};
pub use result_format::{FormatOf, ResultFormats};
pub use shape::{is_read_in_cells, shape_of};
pub use shift::{shift, shift_outside_calls};
pub use structured::{Place as TablePlace, expand_tables, rename_table_columns};
pub use typed_format::typed_format;
pub use unreadable::unreadable_error;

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
    // What is left open and cannot be read once closed is translated as unreadable text, which
    // closes the parentheses too; so is what ODS leaves open, unless it holds an inline array.
    let closed = (from == Dialect::Ooxml || body.contains('{'))
        .then(|| {
            // An inline array that ends in a separator is not closed to be read, as the empty
            // item would be printed with the value that stands for it.
            if restore::close_array(body).is_some() {
                restore_formula(body)
            } else {
                close_brackets(body)
            }
        })
        .flatten()
        .filter(|closed| parse(closed, from, context).is_ok());
    let body = closed.as_deref().unwrap_or(body);
    let written = match parse(body, from, context) {
        // ODS has no form for a structured reference, and the workbook that says what one reads
        // is not at hand: it is written as the office writes one to a table that is not there.
        Ok(expression)
            if !unreadable_text::names_unknown_sheet(body, from, context)
                && (to == from || !names_table(&expression)) =>
        {
            print(&expression, to)
        }
        _ => {
            // The writer of unread text closes the parentheses, but not an inline array.
            let array = restore::close_array(body);
            let body = array.as_deref().unwrap_or(body);
            unreadable_text::translate_unreadable(body, from, to, context)
        }
    };
    Ok(match to {
        Dialect::Ooxml => written,
        Dialect::OpenFormula => format!("{ODS_PREFIX}{written}"),
    })
}

/// Whether `expression` reads a table or another document, which only the workbook says how to
/// write in the other grammar.
fn names_table(expression: &ast::Expr) -> bool {
    let mut found = false;
    visit(expression, &mut |kind| {
        found |= match kind {
            ast::Kind::TableReference { .. } => true,
            ast::Kind::Name { text, .. } => text.starts_with('['),
            ast::Kind::Reference(reference) => reference
                .sheets
                .as_ref()
                .is_some_and(|sheets| linked::is_linked(&sheets.first)),
            _ => false,
        };
    });
    found
}

/// The text of a formula of XLSX as it is kept after it is loaded. `LibreOffice` reads a `#REF!` that
/// no sheet name goes before as a name that is not found, and the text of a formula keeps that
/// apart from the error that a deletion leaves, which is written `#REF!` in capitals (see
/// [`parse`]): the first is kept as `#ref!`.
#[must_use]
pub fn loaded_ooxml(text: &str) -> std::borrow::Cow<'_, str> {
    const ERROR: &[u8] = b"#REF!";
    let bytes = text.as_bytes();
    let (mut in_text, mut in_sheet) = (false, false);
    let mut changed: Option<String> = None;
    let mut copied = 0;
    for (at, byte) in bytes.iter().enumerate() {
        match byte {
            b'"' if !in_sheet => in_text = !in_text,
            b'\'' if !in_text => in_sheet = !in_sheet,
            b'#' if !in_text && !in_sheet && bytes[at..].starts_with(ERROR) => {
                let after_sheet = bytes[..at]
                    .iter()
                    .rev()
                    .find(|byte| **byte != b' ')
                    .is_some_and(|byte| *byte == b'!');
                if !after_sheet {
                    let out = changed.get_or_insert_with(|| String::with_capacity(text.len()));
                    out.push_str(&text[copied..at]);
                    out.push_str("#ref!");
                    copied = at + ERROR.len();
                }
            }
            _ => {}
        }
    }
    match changed {
        Some(mut out) => {
            out.push_str(&text[copied..]);
            std::borrow::Cow::Owned(out)
        }
        None => std::borrow::Cow::Borrowed(text),
    }
}

/// The text of a formula of XLSX as it is saved. `LibreOffice` writes the error of a reference
/// that a deletion left, which is read with the name of a sheet before it (`Sheet!#REF!`) or
/// without it, as `#REF!` alone, a range whose two corners are the same cell, with the same `$`,
/// as that cell (see [`saved_ooxml_name`]), and the names of sheets with the quotes of its
/// printer.
#[must_use]
pub fn saved_ooxml<'a>(text: &'a str, context: Context<'_>) -> std::borrow::Cow<'a, str> {
    match close_brackets(text) {
        Some(closed) => std::borrow::Cow::Owned(saved_closed(&closed, context).into_owned()),
        None => saved_closed(text, context),
    }
}

/// [`saved_ooxml`] for a text whose parentheses are closed or cannot be.
fn saved_closed<'a>(text: &'a str, context: Context<'_>) -> std::borrow::Cow<'a, str> {
    let qualified = text
        .as_bytes()
        .windows(6)
        .any(|window| window.eq_ignore_ascii_case(b"!#ref!"));
    if !qualified && !may_have_one_cell_range(text) && !print::sheet_quotes_differ(text) {
        return std::borrow::Cow::Borrowed(text);
    }
    parse(text, Dialect::Ooxml, context).map_or(std::borrow::Cow::Borrowed(text), |expression| {
        std::borrow::Cow::Owned(print(
            &one_cell_ranges_as_cells(&expression),
            Dialect::Ooxml,
        ))
    })
}

/// Whether the expression of a name of XLSX begins with a reference that names no sheet, or with
/// one whose cells are lost (`Sheet!#REF!`, of a sheet that `context` lists): `LibreOffice` saves
/// such a name once for each sheet, as a name of that sheet.
#[must_use]
pub fn starts_with_reference_without_sheet(text: &str, context: Context<'_>) -> bool {
    let Ok(expression) = parse_name_as_loaded(text, Dialect::Ooxml, context) else {
        return false;
    };
    let mut first = &expression;
    loop {
        first = match &first.kind {
            ast::Kind::Chain { first, .. } => first,
            ast::Kind::Percent(operand, _) => operand,
            ast::Kind::Reference(reference) => return reference.sheets.is_none(),
            ast::Kind::ReferenceError(Some(sheets)) => {
                return context.sheets.is_some_and(|all| {
                    all.iter()
                        .any(|name| sheetrs_core::is_same_name(name, &sheets.first))
                });
            }
            _ => return false,
        };
    }
}

/// The expression of a name of XLSX as it is saved: `LibreOffice` writes every name with its own
/// printer, the names of sheets in quotes and a range whose two corners are the same cell, with
/// the same `$`, as that cell (`S1!$A$1:$A$1` as `'S1'!$A$1`). The text that cannot be read is
/// returned as it is.
///
/// The references are written from the cell `base` and XLSX writes them from `A1`, so they are
/// moved there as `LibreOffice` moves them, with [`shift_outside_calls`]. With a `sheet`, the
/// references that name none get it, as in the names that `LibreOffice` saves.
#[must_use]
pub fn saved_ooxml_name<'a>(
    text: &'a str,
    base: sheetrs_core::CellPos,
    sheet: Option<&str>,
    context: Context<'_>,
) -> std::borrow::Cow<'a, str> {
    parse_name_as_loaded(text, Dialect::Ooxml, context).map_or_else(
        |_| close_brackets(text).map_or(std::borrow::Cow::Borrowed(text), std::borrow::Cow::Owned),
        |expression| {
            let moved =
                shift_outside_calls(&expression, -i64::from(base.row), -i64::from(base.col));
            let moved = sheet.map_or_else(|| moved.clone(), |name| shift::in_sheet(&moved, name));
            std::borrow::Cow::Owned(print(&one_cell_ranges_as_cells(&moved), Dialect::Ooxml))
        },
    )
}

/// Whether `text` has a `:` between two runs of the same letters, in either case, digits and `$`,
/// with letters and digits, outside a text and the name of a sheet: the mark of a range of one cell, which only
/// reading the text confirms.
fn may_have_one_cell_range(text: &str) -> bool {
    let bytes = text.as_bytes();
    let part = |byte: &u8| byte.is_ascii_alphanumeric() || *byte == b'$';
    let (mut in_text, mut in_sheet) = (false, false);
    for (at, byte) in bytes.iter().enumerate() {
        match byte {
            b'"' if !in_sheet => in_text = !in_text,
            b'\'' if !in_text => in_sheet = !in_sheet,
            b':' if !in_text && !in_sheet => {
                let before = bytes[..at]
                    .iter()
                    .rev()
                    .take_while(|byte| part(byte))
                    .count();
                let after = bytes[at + 1..].iter().take_while(|byte| part(byte)).count();
                let corner = &bytes[at - before..at];
                if before == after
                    && corner.eq_ignore_ascii_case(&bytes[at + 1..=at + after])
                    && corner.iter().any(u8::is_ascii_alphabetic)
                    && corner.iter().any(u8::is_ascii_digit)
                {
                    return true;
                }
            }
            _ => {}
        }
    }
    false
}

/// `expression` with every range whose two corners are the same cell, `$` included, written as
/// that cell.
fn one_cell_ranges_as_cells(expression: &ast::Expr) -> ast::Expr {
    let collapsed: Result<ast::Expr, std::convert::Infallible> =
        map_leaves(expression, &mut |kind| {
            Ok(match kind {
                ast::Kind::Reference(ast::Reference {
                    sheets,
                    area: ast::Area::Range(first, last),
                }) if first == last => Some(ast::Kind::Reference(ast::Reference {
                    sheets: sheets.clone(),
                    area: ast::Area::Cell(*first),
                })),
                _ => None,
            })
        });
    let Ok(expression) = collapsed;
    expression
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

/// Whether the text of a name in ODS may be the address of a range: `$Sheet.A1:.B2`, one whose
/// sheet is relative (`'Sheet'.$A$1`, `Sheet.$A$1`, `.$A$1`) or `#REF!`.
fn is_address(text: &str) -> bool {
    // The name of a sheet in quotes may hold the characters that no address has outside them.
    let mut quoted = false;
    let operators = text.chars().any(|character| {
        quoted ^= character == '\'';
        !quoted && matches!(character, '(' | '[' | '+' | '&' | ';')
    });
    // A text that the office could not read as a reference is in small letters.
    let address = if text.starts_with('.') {
        !text.contains(|c: char| c.is_ascii_lowercase())
    } else {
        text.starts_with(['$', '\'']) || text.contains(".$")
    };
    text == "#REF!" || (!operators && address)
}

/// Reads the expression `text` of a name, which is in the grammar `dialect`; in ODS a name that is
/// a range holds an address, which is read as the reference it is.
///
/// # Errors
///
/// [`Error`] when `text` is not an expression.
pub fn parse_name(text: &str, dialect: Dialect, context: Context<'_>) -> Result<ast::Expr, Error> {
    if dialect == Dialect::OpenFormula
        && is_address(text)
        && let Ok(address) = parse(&format!("[{text}]"), dialect, context)
    {
        return Ok(address);
    }
    parse::parse_list(text, dialect, context)
}

/// [`parse_name`] for the calculation: the parentheses that the text leaves open are closed, as
/// for a formula that is loaded.
///
/// # Errors
///
/// [`Error`] when neither the text nor its closed text is an expression.
pub fn parse_name_as_loaded(
    text: &str,
    dialect: Dialect,
    context: Context<'_>,
) -> Result<ast::Expr, Error> {
    parse_name(text, dialect, context).or_else(|error| {
        restore_formula(text).map_or(Err(error), |closed| parse_name(&closed, dialect, context))
    })
}

/// Writes the expression `text` of a name, which is in the grammar `from`, in the grammar `to`.
/// A name in ODS that is a range holds an address, which is read as the reference it is.
/// The text that cannot be read is returned as it is.
#[must_use]
pub fn translate_name(text: &str, from: Dialect, to: Dialect, context: Context<'_>) -> NameText {
    // An unreadable name is returned with its parentheses closed all the same.
    let closed = close_brackets(text);
    let text = closed.as_deref().unwrap_or(text);
    let parsed = parse_name(text, from, context);
    let Ok(expression) = parsed else {
        return NameText {
            text: text.to_owned(),
            is_range: false,
        };
    };
    if to != from && names_table(&expression) {
        return NameText {
            text: unreadable_text::translate_unreadable(text, from, to, context),
            is_range: false,
        };
    }
    print_name(&expression, to)
}

/// `expression`, the expression of a name, written in `to`.
#[must_use]
pub fn print_name(expression: &ast::Expr, to: Dialect) -> NameText {
    let range = matches!(
        expression.kind,
        ast::Kind::Reference(_) | ast::Kind::ReferenceError(_)
    ) && expression.before.is_empty();
    let written = print(expression, to);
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
