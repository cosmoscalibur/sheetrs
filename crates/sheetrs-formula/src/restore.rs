//! The text that `LibreOffice` reads in place of a formula text that does not parse, and the references
//! that it moves in a text that stays unreadable.

use crate::ast::{Expr, Kind};
use crate::{Context, Dialect, Error, parse, print};

/// Reads `text` as `LibreOffice` reads the text of a formula when it loads a file: as [`parse`] does, or else as
/// the text that [`restore_formula`] closes, which `LibreOffice` calculates in its place (`SUM(A1:A3` is
/// `SUM(A1:A3)`).
///
/// # Errors
///
/// [`Error`] when neither the text nor its closed text is a formula.
pub fn parse_as_loaded(text: &str, dialect: Dialect, context: Context<'_>) -> Result<Expr, Error> {
    parse(text, dialect, context).or_else(|error| {
        restore_formula(text).map_or(Err(error), |closed| parse(&closed, dialect, context))
    })
}

/// `text`, the text of a formula in `dialect` that does not parse, with each reference that can be read in it given
/// as `change` makes it, as `LibreOffice` moves the references of such a text when lines are deleted or inserted
/// (`A20+` is `A19+` once row 1 is deleted). A reference is a run of the characters of an operand, with what is in
/// quotes or square brackets, that is not the name of a call and that reads as a reference once the `:`, `.` and
/// `!` it ends in are left out; the rest of the text is kept as it is. Returns `None` when no reference changes.
#[must_use]
pub fn rewrite_references(
    text: &str,
    dialect: Dialect,
    context: Context<'_>,
    change: &dyn Fn(&Expr) -> Expr,
) -> Option<String> {
    let mut written = String::with_capacity(text.len());
    let mut kept = 0;
    let mut changed = false;
    let mut at = 0;
    while let Some(character) = text[at..].chars().next() {
        if character == '"' {
            at += quoted_length(&text[at..], '"');
            continue;
        }
        if !is_operand_start(character) {
            at += character.len_utf8();
            continue;
        }
        let end = at + operand_length(&text[at..], dialect);
        let calls = text[end..].trim_start().starts_with('(');
        let run = text[at..end].trim_end_matches([':', '.', '!']);
        if let Some(expression) = (!calls)
            .then(|| parse(run, dialect, context).ok())
            .flatten()
            .filter(|expression| matches!(expression.kind, Kind::Reference(_)))
        {
            let moved = change(&expression);
            if moved != expression {
                written.push_str(&text[kept..at]);
                written.push_str(&print(&moved, dialect));
                kept = at + run.len();
                changed = true;
            }
        }
        at = end;
    }
    changed.then(|| {
        written.push_str(&text[kept..]);
        written
    })
}

/// Whether an operand may begin with `character`.
fn is_operand_start(character: char) -> bool {
    character.is_alphanumeric() || matches!(character, '_' | '$' | '\'' | '[' | '.')
}

/// The length in bytes of the operand at the start of `text`: the characters of names, references and numbers,
/// with what is in quotes or in square brackets.
fn operand_length(text: &str, dialect: Dialect) -> usize {
    let mut at = 0;
    while let Some(character) = text[at..].chars().next() {
        at += match character {
            '\'' => quoted_length(&text[at..], '\''),
            '[' => bracketed_length(&text[at..], dialect),
            c if c.is_alphanumeric() || matches!(c, '_' | '$' | '.' | '!' | ':' | '#') => {
                c.len_utf8()
            }
            _ => break,
        };
    }
    at
}

/// The length in bytes of the text in `quote`s at the start of `text`, both quotes included; a doubled quote
/// inside is one quote of it, and a text left open runs to the end.
fn quoted_length(text: &str, quote: char) -> usize {
    let mut chars = text.char_indices().skip(1).peekable();
    while let Some((at, character)) = chars.next() {
        if character == quote && chars.next_if(|(_, next)| *next == quote).is_none() {
            return at + character.len_utf8();
        }
    }
    text.len()
}

/// The length in bytes of the text in square brackets at the start of `text`, the brackets inside it included:
/// in the grammar of ODS what is in quotes, and in that of XLSX the character after a `'`, which escapes it in a
/// table reference; a bracket left open runs to the end.
fn bracketed_length(text: &str, dialect: Dialect) -> usize {
    let mut depth = 0_usize;
    let mut at = 0;
    while let Some(character) = text[at..].chars().next() {
        match character {
            '\'' if dialect == Dialect::OpenFormula => {
                at += quoted_length(&text[at..], '\'');
                continue;
            }
            '\'' => {
                at += 1;
                at += text[at..].chars().next().map_or(0, char::len_utf8);
                continue;
            }
            '[' => depth += 1,
            ']' => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    return at + 1;
                }
            }
            _ => {}
        }
        at += character.len_utf8();
    }
    text.len()
}

/// The text of a formula with the parentheses that it leaves open closed at its end, as `LibreOffice` closes them
/// when it loads the formula (`=SUM(A1:A3` is `=SUM(A1:A3)` and calculates), or `None` when `LibreOffice` keeps
/// the text as an error: no parenthesis is left open, one is closed that was not open (`=A1)`), or what comes
/// before the closing ones is an operator, a separator or a bare parenthesis, which stay without an operand once
/// closed (`=ROUND(A1+` is `=ROUND(A1+)` and `Err:511`), or a quote is left open. What is inside quotes and square
/// brackets is not counted,
/// and the white space at the end is dropped.
#[must_use]
pub fn restore_formula(text: &str) -> Option<String> {
    let mut depth = 0_usize;
    let mut chars = text.chars().peekable();
    let mut square = 0_usize;
    while let Some(character) = chars.next() {
        match character {
            quote @ ('"' | '\'') if square == 0 => {
                // A doubled quote inside the text is one quote of it; a quote left open would take
                // the closing parentheses inside it.
                let mut closed = false;
                while let Some(inner) = chars.next() {
                    if inner == quote && chars.next_if_eq(&quote).is_none() {
                        closed = true;
                        break;
                    }
                }
                if !closed {
                    return None;
                }
            }
            '[' => square += 1,
            ']' => square = square.checked_sub(1)?,
            '(' if square == 0 => depth += 1,
            ')' if square == 0 => depth = depth.checked_sub(1)?,
            _ => {}
        }
    }
    if depth == 0 {
        return None;
    }
    let body = text.trim_end();
    let mut before = body.chars().rev();
    match before.next()? {
        '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | ':' | ',' | ';' => return None,
        '(' if !before
            .next()
            .is_some_and(|name| name.is_alphanumeric() || name == '_' || name == '.') =>
        {
            return None;
        }
        _ => {}
    }
    Some(format!("{body}{}", ")".repeat(depth)))
}

#[cfg(test)]
mod tests {
    use super::{parse_as_loaded, restore_formula, rewrite_references};
    use crate::{Context, Dialect, shift};

    /// `text` with its references moved one row up, as deleting the first row moves them.
    fn moved_up(text: &str, dialect: Dialect) -> Option<String> {
        rewrite_references(text, dialect, Context::default(), &|expression| {
            shift(expression, -1, 0)
        })
    }

    #[test]
    fn references_of_an_unreadable_text_move() {
        for (text, moved) in [
            ("A20+", "A19+"),
            ("A20:", "A19:"),
            ("SUM(A20:A22)+", "SUM(A19:A21)+"),
            ("*A20", "*A19"),
            ("A20))", "A19))"),
            ("A20+A21)", "A19+A20)"),
            ("A20 +", "A19 +"),
            ("IF(\"A20\"=A20,", "IF(\"A20\"=A19,"),
            ("'S 1'!A2+", "'S 1'!A1+"),
        ] {
            let expected = (moved != text).then(|| moved.to_owned());
            assert_eq!(moved_up(text, Dialect::Ooxml), expected, "{text}");
        }
        assert_eq!(
            moved_up("SUM([.A20:.A22])+", Dialect::OpenFormula).as_deref(),
            Some("SUM([.A19:.A21])+")
        );
        assert_eq!(moved_up("Table1[Col]+", Dialect::Ooxml), None);
        assert_eq!(
            moved_up("Table1[Don't]+A20+", Dialect::Ooxml).as_deref(),
            Some("Table1[Don't]+A19+")
        );
        assert_eq!(moved_up("SUM(+", Dialect::Ooxml), None);
    }

    #[test]
    fn a_text_left_open_is_read_closed() {
        let context = Context::default();
        assert!(parse_as_loaded("SUM(A1:A3", Dialect::Ooxml, context).is_ok());
        assert!(parse_as_loaded("ROUND(A1+", Dialect::Ooxml, context).is_err());
        assert!(parse_as_loaded("A1+", Dialect::Ooxml, context).is_err());
    }

    #[test]
    fn open_parentheses_are_closed_at_the_end() {
        for (text, restored) in [
            ("=SUM(A20:A22", "=SUM(A20:A22)"),
            ("=(A20+A21", "=(A20+A21)"),
            ("=SUM(A20,(A21+A22", "=SUM(A20,(A21+A22))"),
            ("=IF(A20>0,\"a(\",A21", "=IF(A20>0,\"a(\",A21)"),
            ("=SUM(", "=SUM()"),
            ("=SUM([.A20:.A22]", "=SUM([.A20:.A22])"),
            ("=SUM(A20:A22,)+(1 ", "=SUM(A20:A22,)+(1)"),
            ("=NOSUCHFUNC(A20", "=NOSUCHFUNC(A20)"),
            ("=SUM(A1%", "=SUM(A1%)"),
        ] {
            assert_eq!(restore_formula(text).as_deref(), Some(restored), "{text}");
        }
    }

    #[test]
    fn what_stays_an_error_once_closed_has_no_restored_text() {
        for text in [
            "=A20+",
            "=A20))",
            "=SUM(A20:A22))",
            "=A20+A21)",
            "=ROUND(A20+",
            "=SUM(A20:A22,",
            "=(",
            "=)",
            "=SUM(A1)",
            "=\"(\"",
            "=Table1[(]",
            "=SUM(1)]",
            "=SUM(\"abc",
            "=IF(A1,'x",
        ] {
            assert_eq!(restore_formula(text), None, "{text}");
        }
    }
}
