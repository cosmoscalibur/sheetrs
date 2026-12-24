//! The error that a text that cannot be read as a formula calculates to.

use crate::{Dialect, restore_formula};
use std::iter::Peekable;
use std::str::CharIndices;

/// The error that the text of a formula that [`crate::parse`] refused gives, as the text of the
/// error (`Err:520`), or `None` when the text is not one of the kinds that have an error: such a
/// formula keeps the result that its file cached.
///
/// A text with a parenthesis left open has the error of the text that [`restore_formula`] closes,
/// as `LibreOffice` closes it when it loads the file, and `Err:511` when what comes before the
/// closing ones is an operator, a separator or a bare parenthesis (`ROUND(A1+`, `(`). A
/// parenthesis closed twice is `Err:508`, which is the error that `LibreOffice` gives to a
/// parenthesis it cannot match. A text that ends in an operator or in `:` is `Err:520`, and one
/// that ends in a separator outside a call is `Err:509`. An operator with nothing before it to
/// operate on (`*1`, `1+*2`, `:A1`) is `Err:510`, and one with no operand before a `)` or a `,`
/// (`(1+)`) is `Err:511`. A table reference (`Table1[Col]`) is `Err:509`, `Err:508` inside the
/// arguments of a function and `Err:507` when it holds a special item (`[[#This Row],[Col]]`),
/// because the workbook has no table for it. In the grammar of XLSX a `;` outside an inline array
/// is `Err:508`, as is a `}` that closes no array; a `]` that closes no bracket is `Err:507`, a
/// `%` with no operand before it is `Err:520`, and in that of ODS two operands with only space between them are `Err:509`. Without
/// any of those, an operand joined by `:` to a name has the error that `find_colon_name_error` gives
/// (`A20:B` is `#NAME?`). More parentheses one inside another than the office reads are `Err:514`. An inline array left open with
/// nothing in it, or with a text that is not read once closed, is `Err:512`, and one left open inside another
/// is `Err:533`. In XLSX a `,` outside any parentheses is `Err:509`, and a quote left open is
/// `#NAME?` when nothing before it has an error. A formula with more tokens than the office reads is `Err:512`.
#[must_use]
pub fn unreadable_error(text: &str, dialect: Dialect) -> Option<&'static str> {
    if crate::parse::is_too_long(text, dialect) {
        return Some("Err:512");
    }
    let mut depth = 0_i32;
    let mut closed_twice = false;
    let mut table: Option<&'static str> = None;
    let mut last = None;
    let mut chars = text.char_indices().peekable();
    let mut tokens = Tokens {
        wants_operand: true,
        previous: None,
        braces: 0,
        gap: false,
    };
    // Whether the scan is inside the square brackets of a reference.
    let mut square = 0_u32;
    // Whether a separator of XLSX was outside any parentheses and arrays: the errors of what
    // comes after it are not looked at.
    let mut listed = false;
    while let Some((at, character)) = chars.next() {
        // Whether an operand was expected before this character.
        let operand_expected = tokens.wants_operand;
        if square == 0 {
            if let Some(error) = tokens.misplaced(character, dialect) {
                return Some(if listed { "Err:509" } else { error });
            }
            listed |=
                character == ',' && dialect == Dialect::Ooxml && depth == 0 && tokens.braces == 0;
            tokens.follow(character, dialect);
            // Arrays one inside another past what is read have the error that any nesting has.
            if usize::try_from(tokens.braces).is_ok_and(|braces| braces > crate::parse::MAX_NESTING)
            {
                return Some("Err:533");
            }
        }
        tokens.gap = character.is_whitespace();
        match character {
            '[' => square += 1,
            ']' => square = square.saturating_sub(1),
            _ => {}
        }
        match character {
            quote @ ('"' | '\'') if square == 0 => {
                // An inline array left open with it keeps its own error.
                if skip_quoted(&mut chars, quote)
                    && dialect == Dialect::Ooxml
                    && (listed, closed_twice, tokens.braces) == (false, false, 0)
                {
                    return table.or(Some(open_quote_error(operand_expected, depth)));
                }
                last = Some(character);
                continue;
            }
            '(' if square == 0 => {
                depth += 1;
                if usize::try_from(depth).is_ok_and(|depth| depth > crate::parse::MAX_NESTING) {
                    return Some("Err:514");
                }
            }
            ')' if square == 0 => {
                depth -= 1;
                closed_twice |= depth < 0;
            }
            '[' if table.is_none() => table = table_error(text, at, depth),
            _ => {}
        }
        if !character.is_whitespace() {
            last = Some(character);
        }
    }
    if listed && !closed_twice {
        return Some("Err:509");
    }
    // An inline array left open whose closed text is not read either.
    if tokens.braces > 0 && !closed_twice {
        // An array inside another has its own error.
        return Some(if tokens.braces > 1 {
            "Err:533"
        } else {
            "Err:512"
        });
    }
    if depth > 0 && !closed_twice {
        return match restore_formula(text) {
            Some(closed) => unreadable_error(&closed, dialect),
            None => Some("Err:511"),
        };
    }
    if depth != 0 || closed_twice {
        return Some("Err:508");
    }
    match last {
        Some(',' | ';') => return Some("Err:509"),
        Some(end) if "+-*/^&=<>:".contains(end) => return Some("Err:520"),
        _ => {}
    }
    table.or_else(|| crate::restore::find_colon_name_error(text, dialect))
}

/// The error that a structured reference of the `[` at `at` gives a text that cannot be read, when
/// the bracket follows the name of a table.
fn table_error(text: &str, at: usize, depth: i32) -> Option<&'static str> {
    let after_name = text[..at]
        .chars()
        .next_back()
        .is_some_and(|before| before.is_alphanumeric() || before == '_');
    after_name.then(|| {
        if text[at..].starts_with("[[#") {
            "Err:507"
        } else if depth > 0 {
            "Err:508"
        } else {
            "Err:509"
        }
    })
}

/// Takes from `chars` the rest of the text that `quote` opened and tells whether it is left open.
/// A text that is left open after a doubled quote is not told: its error is not measured.
fn skip_quoted(chars: &mut Peekable<CharIndices<'_>>, quote: char) -> bool {
    // A doubled quote inside the text is one quote of it.
    let mut doubled = false;
    while let Some((_, inner)) = chars.next() {
        doubled = false;
        if inner == quote {
            if chars.next_if(|(_, next)| *next == quote).is_some() {
                doubled = true;
                continue;
            }
            return false;
        }
    }
    !doubled
}

/// The error of a quote left open: where no operand is expected, two operands are read one after
/// the other, inside `depth` parentheses.
fn open_quote_error(operand_expected: bool, depth: i32) -> &'static str {
    match (operand_expected, depth) {
        (true, _) => "#NAME?",
        (false, 0) => "Err:509",
        (false, _) => "Err:508",
    }
}

/// What the scan of [`unreadable_error`] knows of the tokens outside square brackets.
struct Tokens {
    /// Whether the next token is an operand that has not come yet.
    wants_operand: bool,
    /// The last character that is not space.
    previous: Option<char>,
    /// The depth of the braces of inline arrays.
    braces: u32,
    /// Whether space came after the last token.
    gap: bool,
}

impl Tokens {
    /// The error of `character` where it comes, when it is a token that cannot come there.
    fn misplaced(&self, character: char, dialect: Dialect) -> Option<&'static str> {
        match character {
            ';' if dialect == Dialect::Ooxml && self.braces == 0 => Some("Err:508"),
            '}' if self.braces == 0 => Some("Err:508"),
            ']' => Some("Err:507"),
            '%' if self.wants_operand => Some("Err:520"),
            c if dialect == Dialect::OpenFormula
                && self.gap
                && !self.wants_operand
                && (c.is_alphanumeric() || "[\"'$".contains(c)) =>
            {
                Some("Err:509")
            }
            '*' | '/' | '^' | '&' | ':' | '<' | '>' | '=' if self.wants_operand => {
                let joins = matches!(
                    (self.previous, character),
                    (Some('<'), '>' | '=') | (Some('>'), '=')
                );
                (!joins && (character != '=' || self.previous.is_some())).then_some("Err:510")
            }
            ')' | ','
                if self.wants_operand
                    && self
                        .previous
                        .is_some_and(|last| "+-*/^&:<>=".contains(last)) =>
            {
                Some("Err:511")
            }
            _ => None,
        }
    }

    /// Takes `character` as the next token.
    fn follow(&mut self, character: char, dialect: Dialect) {
        match character {
            '+' | '-' | '*' | '/' | '^' | '&' | ':' | '<' | '>' | '=' | '(' | ',' | '{' => {
                self.wants_operand = true;
            }
            // The union and the intersection of the grammar of ODS.
            '~' | '!' if dialect == Dialect::OpenFormula => {
                self.wants_operand = true;
            }
            c if c.is_whitespace() => {}
            _ => self.wants_operand = false,
        }
        match character {
            '{' => self.braces += 1,
            '}' => self.braces = self.braces.saturating_sub(1),
            _ => {}
        }
        if !character.is_whitespace() {
            self.previous = Some(character);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::unreadable_error;
    use crate::Dialect;

    #[test]
    fn a_text_left_open_has_the_error_of_its_closed_text() {
        for (text, error) in [
            ("ROUND(A20+", "Err:511"),
            ("SUM(A20:A22,", "Err:511"),
            ("(", "Err:511"),
            ("SUM(Table1[Col]", "Err:508"),
        ] {
            assert_eq!(
                unreadable_error(text, Dialect::Ooxml),
                Some(error),
                "{text}"
            );
        }
    }

    #[test]
    fn a_quote_left_open_is_name_unless_an_array_is_open_too() {
        for (text, error) in [
            ("SUM(\"abc", "#NAME?"),
            ("IF(A1,'x", "#NAME?"),
            ("SUM({1,\"a", "Err:512"),
        ] {
            assert_eq!(
                unreadable_error(text, Dialect::Ooxml),
                Some(error),
                "{text}"
            );
        }
    }

    #[test]
    fn parentheses_inside_square_brackets_do_not_count() {
        assert_eq!(
            unreadable_error("Table1[a(b]", Dialect::Ooxml),
            Some("Err:509")
        );
    }

    #[test]
    fn the_union_and_the_intersection_of_ods_are_operators() {
        for text in ["[.A1] ~ [.A2]+", "[.A1] ! [.A2]+"] {
            assert_eq!(
                unreadable_error(text, Dialect::OpenFormula),
                Some("Err:520"),
                "{text}"
            );
        }
    }

    #[test]
    fn a_separator_at_the_end_is_509() {
        assert_eq!(unreadable_error("A20,", Dialect::Ooxml), Some("Err:509"));
        assert_eq!(
            unreadable_error("[.A20];", Dialect::OpenFormula),
            Some("Err:509")
        );
    }

    #[test]
    fn a_semicolon_of_xlsx_outside_an_array_is_508() {
        assert_eq!(
            unreadable_error("SUM(A20;A21)", Dialect::Ooxml),
            Some("Err:508")
        );
    }

    #[test]
    fn an_array_left_open_by_a_separator_is_511() {
        assert_eq!(
            unreadable_error("SUM({1;2},", Dialect::Ooxml),
            Some("Err:511")
        );
    }

    #[test]
    fn operands_of_ods_with_space_between_are_509() {
        for text in ["[.A20] [.A21]", "SUM([.A20:.A22] [.A21:.A23])", "1 \"a\""] {
            assert_eq!(
                unreadable_error(text, Dialect::OpenFormula),
                Some("Err:509"),
                "{text}"
            );
        }
    }

    #[test]
    fn an_operator_of_ods_without_a_second_operand_is_520() {
        assert_eq!(
            unreadable_error("[.A20] +", Dialect::OpenFormula),
            Some("Err:520")
        );
    }

    #[test]
    fn dangling_operators_are_520() {
        for text in ["A20+", "A20:", "SUM(A1:A2)+", "A1 * ", "A1&"] {
            assert_eq!(
                unreadable_error(text, Dialect::Ooxml),
                Some("Err:520"),
                "{text}"
            );
        }
    }

    #[test]
    fn operators_with_nothing_to_operate_on_are_510() {
        for text in [
            "*1",
            "1+*2",
            "SUM(1,*2)",
            "(*1)",
            ":A1",
            "A1::B1",
            "1<>*2",
            "<1",
            "*1+",
        ] {
            assert_eq!(
                unreadable_error(text, Dialect::Ooxml),
                Some("Err:510"),
                "{text}"
            );
        }
    }

    #[test]
    fn operators_with_no_operand_before_a_closing_are_511() {
        for text in ["(1+)", "SUM(1+)", "SUM(1+,2)", "(1+-)", "(-)"] {
            assert_eq!(
                unreadable_error(text, Dialect::Ooxml),
                Some("Err:511"),
                "{text}"
            );
        }
    }

    #[test]
    fn parentheses_closed_twice_are_508() {
        for text in ["SUM(1,2))", "A20+A21)", ")"] {
            assert_eq!(
                unreadable_error(text, Dialect::Ooxml),
                Some("Err:508"),
                "{text}"
            );
        }
    }

    #[test]
    fn a_table_reference_without_a_table_is_err_509() {
        assert_eq!(
            unreadable_error("Table1[Col]", Dialect::Ooxml),
            Some("Err:509")
        );
    }

    #[test]
    fn a_table_reference_inside_a_call_without_a_table_is_err_508() {
        assert_eq!(
            unreadable_error("SUM(Table1[Col])", Dialect::Ooxml),
            Some("Err:508")
        );
    }

    #[test]
    fn a_table_reference_to_this_row_without_a_table_is_err_507() {
        assert_eq!(
            unreadable_error("Table1[[#This Row],[Col]]", Dialect::Ooxml),
            Some("Err:507")
        );
    }

    #[test]
    fn other_texts_have_no_error() {
        for text in [
            "[1]Ext!A20",
            "A1 A2",
            "\"a+\"",
            "'a)'!A1",
            "SUM(\"(\")",
            "=1",
            "SUM(1,)",
            "-A1*+B1",
            "#DIV/0!+1",
            "[1]Ext!A1+SUM(A1:B2)",
            "[1]Ext!A1+S1:S3!A1",
            "SUMIF(A1:A10,\"x\",[1]Ext!B1:B10)",
        ] {
            assert_eq!(unreadable_error(text, Dialect::Ooxml), None, "{text}");
        }
    }
}
