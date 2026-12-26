//! The names of a workbook as `LibreOffice` writes them in XLSX.

use std::borrow::Cow;
use std::convert::Infallible;

use sheetrs_core::{CellRef, uppercase_name};

use crate::ast::Kind;
use crate::parse::continues_name;
use crate::{Context, Dialect, map_leaves, parse_as_loaded, print};

/// The formula `text`, in the grammar of XLSX, with each defined name of `renamed` (in upper
/// case, with the name it gets) written as that name; `None` when the text cannot be read or
/// reads none of them.
#[must_use]
pub fn rename_names(
    text: &str,
    context: Context<'_>,
    renamed: &[(String, String)],
) -> Option<String> {
    let parsed = parse_as_loaded(text, Dialect::Ooxml, context).ok()?;
    let Ok(expression) = map_leaves(&parsed, &mut |leaf| {
        Ok::<_, Infallible>(match leaf {
            Kind::Name {
                text,
                defined: true,
            } => {
                let folded = uppercase_name(text);
                renamed
                    .iter()
                    .find(|(name, _)| *name == folded)
                    .map(|(_, written)| Kind::Name {
                        text: written.clone(),
                        defined: true,
                    })
            }
            _ => None,
        })
    });
    (expression != parsed).then(|| print(&expression, Dialect::Ooxml))
}

/// The name that `LibreOffice` writes in XLSX for the defined name `name`, and in the expressions
/// of the names that read one that was renamed to it: every character but letters, digits, `_`,
/// `.` and `?` as `_`, and `_` before a name that starts with a digit or `.`, reads as a reference
/// or is a boolean. An empty name is `_`.
#[must_use]
pub fn exported_name(name: &str) -> Cow<'_, str> {
    let kept = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '?');
    let replaced: String = name
        .chars()
        .map(|c| if kept(c) { c } else { '_' })
        .collect();
    let prefixed = replaced.is_empty()
        || replaced.starts_with(|c: char| c.is_ascii_digit() || c == '.')
        || CellRef::from_a1(&replaced).is_ok()
        || starts_with_r1c1(&replaced)
        || replaced.eq_ignore_ascii_case("true")
        || replaced.eq_ignore_ascii_case("false");
    match prefixed {
        true => Cow::Owned(format!("_{replaced}")),
        false if replaced == name => Cow::Borrowed(name),
        false => Cow::Owned(replaced),
    }
}

/// Whether `name` starts with a reference of R1C1 that `LibreOffice` refuses in a name: an `R`
/// with the number of a row and then, when a `C` follows, the number of a column or none, or a
/// `C` with the number of a column, whatever follows them (`R1x`, `RC2_`, `R1C`); the letters
/// alone (`R`, `C`, `RC`) only as the whole name. A number out of the sheet, zero among them,
/// makes it no reference (`R0C1`, `R1C16385`).
#[must_use]
pub fn starts_with_r1c1(name: &str) -> bool {
    /// The digits at the start of `text`, as a number when it is from 1 to `last`, and the rest.
    fn number(text: &str, last: u32) -> (Option<bool>, &str) {
        let end = text
            .find(|c: char| !c.is_ascii_digit())
            .unwrap_or(text.len());
        if end == 0 {
            return (None, text);
        }
        let valid = text[..end]
            .parse::<u32>()
            .is_ok_and(|value| (1..=last).contains(&value));
        (Some(valid), &text[end..])
    }
    let mut rest = name;
    let mut numbers = Vec::new();
    let mut letters = false;
    if let Some(after) = rest.strip_prefix(['r', 'R']) {
        letters = true;
        let (row, after) = number(after, sheetrs_core::MAX_ROWS);
        numbers.extend(row);
        rest = after;
    }
    if let Some(after) = rest.strip_prefix(['c', 'C']) {
        letters = true;
        let (column, after) = number(after, sheetrs_core::MAX_COLS);
        numbers.extend(column);
        rest = after;
    }
    if numbers.is_empty() {
        letters && rest.is_empty()
    } else {
        numbers.iter().all(|valid| *valid)
    }
}

/// The name that a file of XLSX gets for the defined name `name`: [`exported_name`], unless the
/// name has a character beyond ASCII that the parser does not read in a name, whose formulas
/// could not be written with another name.
#[must_use]
pub fn written_name(name: &str) -> Cow<'_, str> {
    if name.chars().any(|c| !c.is_ascii() && !continues_name(c)) {
        Cow::Borrowed(name)
    } else {
        exported_name(name)
    }
}
