//! The error that a text that cannot be read as a formula calculates to.

/// The error that the text of a formula that [`crate::parse`] refused gives, as the text of the
/// error (`Err:520`), or `None` when the text is not one of the kinds that have an error: such a
/// formula keeps the result that its file cached.
///
/// An incomplete text (a parenthesis left open or closed twice) is `Err:508`, which is the error
/// that `LibreOffice` gives to a parenthesis it cannot match; `LibreOffice` itself closes a
/// parenthesis left open, and the text is not repaired here. A text that ends in an operator or in
/// `:` is `Err:520`. A table reference (`Table1[Col]`) is `Err:509`, `Err:508` inside the
/// arguments of a function and `Err:507` when it holds a special item (`[[#This Row],[Col]]`),
/// because the workbook has no table for it.
#[must_use]
pub fn unreadable_error(text: &str) -> Option<&'static str> {
    let mut depth = 0_i32;
    let mut closed_twice = false;
    let mut table: Option<&'static str> = None;
    let mut last = None;
    let mut chars = text.char_indices().peekable();
    while let Some((at, character)) = chars.next() {
        match character {
            quote @ ('"' | '\'') => {
                // A doubled quote inside the text is one quote of it.
                while let Some((_, inner)) = chars.next() {
                    if inner == quote {
                        if chars.next_if(|(_, next)| *next == quote).is_some() {
                            continue;
                        }
                        break;
                    }
                }
                last = Some(character);
                continue;
            }
            '(' => depth += 1,
            ')' => {
                depth -= 1;
                closed_twice |= depth < 0;
            }
            '[' => {
                let after_name = text[..at]
                    .chars()
                    .next_back()
                    .is_some_and(|before| before.is_alphanumeric() || before == '_');
                if after_name && table.is_none() {
                    table = Some(if text[at..].starts_with("[[#") {
                        "Err:507"
                    } else if depth > 0 {
                        "Err:508"
                    } else {
                        "Err:509"
                    });
                }
            }
            _ => {}
        }
        if !character.is_whitespace() {
            last = Some(character);
        }
    }
    if depth != 0 || closed_twice {
        return Some("Err:508");
    }
    if last.is_some_and(|end| "+-*/^&=<>:,;".contains(end)) {
        return Some("Err:520");
    }
    table
}

#[cfg(test)]
mod tests {
    use super::unreadable_error;

    #[test]
    fn dangling_operators_are_520() {
        for text in ["A20+", "A20:", "SUM(A1:A2)+", "A1 * ", "A1&"] {
            assert_eq!(unreadable_error(text), Some("Err:520"), "{text}");
        }
    }

    #[test]
    fn incomplete_parentheses_are_508() {
        for text in ["SUM(A20:A21", "(1+2", "SUM(1,2))", "IF(1,2"] {
            assert_eq!(unreadable_error(text), Some("Err:508"), "{text}");
        }
    }

    #[test]
    fn tables_without_a_table() {
        assert_eq!(unreadable_error("Table1[Col]"), Some("Err:509"));
        assert_eq!(unreadable_error("SUM(Table1[Col])"), Some("Err:508"));
        assert_eq!(
            unreadable_error("Table1[[#This Row],[Col]]"),
            Some("Err:507")
        );
    }

    #[test]
    fn other_texts_have_no_error() {
        for text in ["[1]Ext!A20", "A1 A2", "\"a+\"", "'a)'!A1", "SUM(\"(\")"] {
            assert_eq!(unreadable_error(text), None, "{text}");
        }
    }
}
