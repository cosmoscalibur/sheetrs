//! The text that `LibreOffice` reads in place of a formula text that does not parse, and the references
//! that it moves in a text that stays unreadable and the names that are not found in it.

use crate::ast::{Expr, Kind};
use crate::parse::continues_name;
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
/// `!` it ends in are left out, or each such part of a run joined by `:` (`A20:1+`, `[.A20]:B`); in XLSX a
/// reference joined by `:` to a part that begins with a letter (`A20:B`) is one name, and is kept. The rest of the
/// text is kept as it is. Returns `None` when no reference changes.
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
    for (at, end, calls) in scan_operands(text, dialect) {
        let run = text[at..end].trim_end_matches([':', '.', '!']);
        let parts = if let Some(expression) = (!calls)
            .then(|| read_reference(run, dialect, context))
            .flatten()
        {
            vec![(at, run.len(), expression)]
        } else {
            let pieces = split_at_colons(run, dialect);
            if pieces.len() < 2 || is_colon_name(run, &pieces, dialect, context) {
                continue;
            }
            let last = pieces.len() - 1;
            pieces
                .into_iter()
                .enumerate()
                .filter(|(index, _)| !(calls && *index == last))
                .filter_map(|(_, (from, to))| {
                    Some((
                        at + from,
                        to - from,
                        read_reference(&run[from..to], dialect, context)?,
                    ))
                })
                .collect()
        };
        for (from, length, expression) in parts {
            let moved = change(&expression);
            if moved != expression {
                written.push_str(&text[kept..from]);
                written.push_str(&print(&moved, dialect));
                kept = from + length;
                changed = true;
            }
        }
    }
    changed.then(|| {
        written.push_str(&text[kept..]);
        written
    })
}

/// `text`, the text of a formula of XLSX that does not parse, with each operand that names an external workbook by a
/// number for which `unlinked` holds (`[1]Ext!A1`, `'[1]My Sheet'!A1`) written as `#NAME?`, the error that
/// `LibreOffice` gives such an operand where it is calculated when the file has no external link of that number
/// (`IF(1,1,[1]Ext!A1)` is 1). The number 0, by which XLSX names the workbook itself (`[0]!Name`), is kept.
/// Returns `None` when no operand is such.
#[must_use]
pub fn replace_external_operands(text: &str, unlinked: &dyn Fn(usize) -> bool) -> Option<String> {
    let mut written = String::with_capacity(text.len());
    let mut kept = 0;
    for (at, end, _) in scan_operands(text, Dialect::Ooxml) {
        let run = &text[at..end];
        let number = run
            .strip_prefix('\'')
            .unwrap_or(run)
            .strip_prefix('[')
            .and_then(|rest| rest.split_once(']'))
            .and_then(|(digits, _)| digits.parse::<usize>().ok());
        if number.is_some_and(|number| number != 0 && unlinked(number)) {
            written.push_str(&text[kept..at]);
            written.push_str("#NAME?");
            kept = end;
        }
    }
    (kept > 0).then(|| {
        written.push_str(&text[kept..]);
        written
    })
}

/// The error of the text of a formula that does not parse for an operand joined by `:` to a name, when it has
/// one; an operand that reads as a reference whole (`A1:B2`, `S1:S3!A1`) has none. In XLSX a reference joined to a
/// part that begins with a letter (`A20:B`, `A20:SUM(`) is a name that is not found, `#NAME?`; in ODS a part that
/// begins with a letter and is not a reference is a name that is not found (`[.A20]:B`), and `Err:502` when it is
/// called (`[.A20]:SUM()`).
pub(crate) fn find_colon_name_error(text: &str, dialect: Dialect) -> Option<&'static str> {
    let context = Context::default();
    scan_operands(text, dialect).find_map(|(at, end, calls)| {
        let run = text[at..end].trim_end_matches([':', '.', '!']);
        let pieces = split_at_colons(run, dialect);
        if pieces.len() < 2 || (!calls && read_reference(run, dialect, context).is_some()) {
            return None;
        }
        if dialect == Dialect::Ooxml {
            return is_colon_name(run, &pieces, dialect, context).then_some("#NAME?");
        }
        let last = pieces.len() - 1;
        pieces.iter().enumerate().find_map(|(index, (from, to))| {
            let part = &run[*from..*to];
            let named = part.chars().next().is_some_and(char::is_alphabetic)
                && read_reference(part, dialect, context).is_none();
            named.then_some(if calls && index == last {
                "Err:502"
            } else {
                "#NAME?"
            })
        })
    })
}

/// The reference that `run` reads as, when it reads as one.
fn read_reference(run: &str, dialect: Dialect, context: Context<'_>) -> Option<Expr> {
    parse(run, dialect, context)
        .ok()
        .filter(|expression| matches!(expression.kind, Kind::Reference(_)))
}

/// Whether the operand `run`, whose parts joined by `:` are `pieces`, is one name in XLSX: a reference or a name
/// joined to a part that begins with a letter.
fn is_colon_name(
    run: &str,
    pieces: &[(usize, usize)],
    dialect: Dialect,
    context: Context<'_>,
) -> bool {
    let [(first_from, first_to), (second_from, _), ..] = pieces else {
        return false;
    };
    let first = &run[*first_from..*first_to];
    let begins_with_letter = |part: &str| part.chars().next().is_some_and(char::is_alphabetic);
    let second = &run[*second_from..];
    let reads = |part: &str| read_reference(part, dialect, context).is_some();
    // Two names are both ends that are not read; `B:A20` has a cell, which moves with its lines.
    let two_names = || begins_with_letter(first) && !reads(first) && !reads(second);
    dialect == Dialect::Ooxml && begins_with_letter(second) && (reads(first) || two_names())
}

/// The parts of the operand `run` between the `:` outside quotes and square brackets, as the byte at which each
/// starts and the one after its end.
fn split_at_colons(run: &str, dialect: Dialect) -> Vec<(usize, usize)> {
    let mut parts = Vec::new();
    let mut start = 0;
    let mut at = 0;
    while let Some(character) = run[at..].chars().next() {
        at += match character {
            '\'' => quoted_length(&run[at..], '\''),
            '[' => bracketed_length(&run[at..], dialect),
            ':' => {
                parts.push((start, at));
                start = at + 1;
                1
            }
            c => c.len_utf8(),
        };
    }
    parts.push((start, run.len()));
    parts
}

/// The operands of `text`, outside text in double quotes: the byte at which each starts, the one after its end and
/// whether a call follows it.
fn scan_operands(text: &str, dialect: Dialect) -> impl Iterator<Item = (usize, usize, bool)> + '_ {
    let mut at = 0;
    std::iter::from_fn(move || {
        while let Some(character) = text[at..].chars().next() {
            if character == '"' {
                at += quoted_length(&text[at..], '"');
                continue;
            }
            if !is_operand_start(character) {
                at += character.len_utf8();
                continue;
            }
            let start = at;
            at += operand_length(&text[at..], dialect);
            return Some((start, at, text[at..].trim_start().starts_with('(')));
        }
        None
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
            c if continues_name(c) || matches!(c, '$' | '!' | ':' | '#') => c.len_utf8(),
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

/// The text of a formula with the brace and the parentheses that it leaves open closed at its end, as
/// `LibreOffice` closes them when it loads the formula (`=SUM(A1:A3` is `=SUM(A1:A3)` and calculates), or `None` when `LibreOffice` keeps
/// the text as an error: no parenthesis is left open, one is closed that was not open (`=A1)`), or what comes
/// before the closing ones is an operator, a separator or a bare parenthesis, or the `{` of an array, which stay without an operand once
/// closed (`=ROUND(A1+` is `=ROUND(A1+)` and `Err:511`), or a quote is left open. What is inside quotes and square
/// brackets is not counted,
/// and the white space at the end is dropped.
#[must_use]
pub fn restore_formula(text: &str) -> Option<String> {
    let open = scan_open(text)?;
    // A quote left open would take the closing parentheses inside it.
    if open.is_nothing() || open.quote {
        return None;
    }
    let body = text.trim_end();
    let mut before = body.chars().rev();
    match before.next()? {
        '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | ':' | ',' | ';' | '{' => return None,
        '(' if !before
            .next()
            .is_some_and(|name| name.is_alphanumeric() || name == '_' || name == '.') =>
        {
            return None;
        }
        _ => {}
    }
    Some(open.closing(body))
}

/// The text of a formula with the brace and the parentheses that it leaves open closed at its end, as
/// `LibreOffice` writes it when it saves the formula, whether or not it can be read (`SUM(A1+` is written
/// `SUM(A1+)`, and `SUM({1` is `SUM({1})`); `None` when it leaves none open, closes a parenthesis that was not
/// open or leaves a square bracket open. After a quote left open the closing ones are inside the text, as the
/// office writes them.
#[must_use]
pub fn close_brackets(text: &str) -> Option<String> {
    let open = scan_open(text)?;
    (!open.is_nothing()).then(|| open.closing(text.trim_end()))
}

/// `text` with the inline array that it leaves open closed, and its parentheses as they are; `None` when it
/// leaves none open.
pub(crate) fn close_array(text: &str) -> Option<String> {
    scan_open(text)
        .filter(|open| open.brace && !open.quote)
        .map(|_| format!("{}}}", text.trim_end()))
}

/// What a text leaves open, outside quotes and square brackets.
struct Open {
    parentheses: usize,
    /// Whether an inline array is left open; one does not hold another.
    brace: bool,
    quote: bool,
}

impl Open {
    fn is_nothing(&self) -> bool {
        self.parentheses == 0 && !self.brace
    }

    /// `body` with the brace and then the parentheses closed, in the order of the office.
    fn closing(&self, body: &str) -> String {
        let brace = if self.brace { "}" } else { "" };
        format!("{body}{brace}{}", ")".repeat(self.parentheses))
    }
}

/// What `text` leaves open; `None` when it closes a parenthesis or a bracket that was not open, or leaves a
/// square bracket open. Inside square brackets a `'` escapes the character after it, as in the name of a column.
fn scan_open(text: &str) -> Option<Open> {
    let mut open = Open {
        parentheses: 0,
        brace: false,
        quote: false,
    };
    let mut chars = text.chars().peekable();
    let mut square = 0_usize;
    while let Some(character) = chars.next() {
        match character {
            quote @ ('"' | '\'') if square == 0 => {
                // A doubled quote inside the text is one quote of it.
                let mut closed = false;
                while let Some(inner) = chars.next() {
                    if inner == quote && chars.next_if_eq(&quote).is_none() {
                        closed = true;
                        break;
                    }
                }
                if !closed {
                    open.quote = true;
                    return Some(open);
                }
            }
            '\'' => {
                chars.next();
            }
            '[' => square += 1,
            ']' => square = square.checked_sub(1)?,
            '{' if square == 0 => open.brace = true,
            '}' if square == 0 => open.brace = false,
            '(' if square == 0 => open.parentheses += 1,
            ')' if square == 0 => open.parentheses = open.parentheses.checked_sub(1)?,
            _ => {}
        }
    }
    (square == 0).then_some(open)
}

#[cfg(test)]
mod tests {
    use super::{parse_as_loaded, replace_external_operands, restore_formula, rewrite_references};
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
            assert_eq!(
                moved_up(text, Dialect::Ooxml).as_deref(),
                Some(moved),
                "{text}"
            );
        }
    }

    #[test]
    fn references_of_an_unreadable_text_in_open_formula_move() {
        assert_eq!(
            moved_up("SUM([.A20:.A22])+", Dialect::OpenFormula).as_deref(),
            Some("SUM([.A19:.A21])+")
        );
    }

    #[test]
    fn a_table_reference_of_an_unreadable_text_does_not_move() {
        assert_eq!(moved_up("Table1[Col]+", Dialect::Ooxml), None);
    }

    #[test]
    fn a_quote_inside_a_table_reference_does_not_hide_the_references_after_it() {
        assert_eq!(
            moved_up("Table1[Don't]+A20+", Dialect::Ooxml).as_deref(),
            Some("Table1[Don't]+A19+")
        );
    }

    #[test]
    fn a_text_that_cannot_be_completed_does_not_move() {
        assert_eq!(moved_up("SUM(+", Dialect::Ooxml), None);
    }

    #[test]
    fn references_joined_by_a_colon_move_but_names() {
        for (text, moved) in [
            ("A20:1+", Some("A19:1+")),
            ("B:A20+", Some("B:A19+")),
            ("A20:B", None),
            ("A20:SUM(", None),
        ] {
            assert_eq!(moved_up(text, Dialect::Ooxml).as_deref(), moved, "{text}");
        }
        for (text, moved) in [("[.A20]:B", "[.A19]:B"), ("[.A20]:SUM(", "[.A19]:SUM(")] {
            assert_eq!(
                moved_up(text, Dialect::OpenFormula).as_deref(),
                Some(moved),
                "{text}"
            );
        }
    }

    #[test]
    fn an_operand_of_an_unlinked_external_book_is_a_name_not_found() {
        let unlinked = |number: usize| number != 1;
        assert_eq!(
            replace_external_operands("[0]!Name+[2]X!A1", &unlinked).as_deref(),
            Some("[0]!Name+#NAME?")
        );
    }

    #[test]
    fn the_operands_of_an_unlinked_external_book_inside_a_call_or_with_a_quoted_sheet_are_names_not_found()
     {
        let unlinked = |number: usize| number != 1;
        assert_eq!(
            replace_external_operands("IF(1,1,[2]Ext!A20)+'[2]My Sheet'!A1", &unlinked).as_deref(),
            Some("IF(1,1,#NAME?)+#NAME?")
        );
    }

    #[test]
    fn a_text_that_looks_like_an_external_operand_is_not_replaced() {
        let unlinked = |number: usize| number != 1;
        assert_eq!(
            replace_external_operands("[1]Ext!A20+\"[2]\"", &unlinked),
            None
        );
    }

    #[test]
    fn a_text_left_open_after_an_argument_is_read_closed() {
        assert!(parse_as_loaded("SUM(A1:A3", Dialect::Ooxml, Context::default()).is_ok());
    }

    #[test]
    fn a_text_left_open_after_an_operator_inside_a_call_is_not_read() {
        let context = Context::default();
        assert!(parse_as_loaded("ROUND(A1+", Dialect::Ooxml, context).is_err());
    }

    #[test]
    fn a_text_ending_with_an_operator_is_not_read() {
        assert!(parse_as_loaded("A1+", Dialect::Ooxml, Context::default()).is_err());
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
