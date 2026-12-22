//! The references of the text of a formula to other documents.

use std::collections::BTreeMap;

use crate::CellPos;

/// The number in `[1]` at the start of `text`, if it starts so.
fn bracketed_number(text: &str) -> Option<usize> {
    let rest = text.strip_prefix('[')?;
    let (digits, _) = rest.split_once(']')?;
    if digits.is_empty() || !digits.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    digits.parse().ok()
}

/// The number of the document and the name of its sheet, when `name` is the sheet of a reference
/// to another document of Office Open XML (`[1]Data`).
#[must_use]
pub fn external_sheet(name: &str) -> Option<(usize, &str)> {
    let number = bracketed_number(name)?;
    let (_, sheet) = name.split_once(']')?;
    Some((number, sheet))
}

/// The address of the document and the name of its sheet, when `name` is the sheet of a reference
/// to another document of ODS (`'file:///tmp/a.ods'#Data`, the name the office gives the table
/// that keeps its cells).
#[must_use]
pub fn linked_sheet(name: &str) -> Option<(&str, &str)> {
    name.strip_prefix('\'')?.rsplit_once("'#")
}

/// The sheet of a reference to the sheet `sheet` of the document at `address`, as ODS names it
/// (see [`linked_sheet`]).
#[must_use]
pub fn linked_sheet_name(address: &str, sheet: &str) -> String {
    format!("'{address}'#{sheet}")
}

/// The values of one cell of another document that a file keeps: a number, or a text, which is
/// what an error or a formula text is kept as.
#[derive(Debug, Clone, PartialEq)]
pub enum CachedValue {
    /// A number; a boolean is 0 or 1.
    Number(f64),
    /// A text.
    Text(String),
}

impl std::hash::Hash for CachedValue {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        match self {
            Self::Number(number) => (0_u8, number.to_bits()).hash(state),
            Self::Text(text) => (1_u8, text).hash(state),
        }
    }
}

/// The cells of the sheets of another document that a file keeps for the references to it.
#[derive(Debug, Clone, Default, PartialEq, Hash)]
pub struct ExternalCache {
    /// Each sheet by its name, with the cells the file holds of it.
    pub sheets: Vec<(String, BTreeMap<CellPos, CachedValue>)>,
}

/// Whether the text between single quotes that `text` starts with (a quote inside is doubled) is
/// followed by `!`, which makes it the name of a sheet.
fn quoted_name_ends_before_bang(text: &str) -> bool {
    let mut characters = text.char_indices().peekable();
    while let Some((at, character)) = characters.next() {
        if character == '\'' {
            if characters.next_if(|(_, next)| *next == '\'').is_some() {
                continue;
            }
            return text[at + 1..].starts_with('!');
        }
    }
    false
}

/// The numbers between brackets by which an expression of Office Open XML refers to other
/// documents, such as the 1 of `[1]Sheet!A1` and of `'[1]My Sheet'!A1`, in order and with their
/// repetitions, outside text between double quotes.
#[must_use]
pub fn external_numbers(expression: &str) -> Vec<usize> {
    let mut found = Vec::new();
    let mut quote: Option<char> = None;
    let mut digits: Option<String> = None;
    for (at, character) in expression.char_indices() {
        if let Some(open) = quote {
            if character == open {
                quote = None;
            }
        } else if let Some(number) = digits.as_mut() {
            if character.is_ascii_digit() {
                number.push(character);
            } else {
                if character == ']'
                    && let Ok(index) = number.parse()
                {
                    found.push(index);
                }
                digits = None;
            }
        } else if character == '"' || character == '\'' {
            // A name of a sheet in quotes starts with the number of the document.
            if character == '\''
                && let Some(index) = bracketed_number(&expression[at + 1..])
                && quoted_name_ends_before_bang(&expression[at + 1..])
            {
                found.push(index);
            }
            quote = Some(character);
        } else if character == '[' {
            digits = Some(String::new());
        }
    }
    found
}

/// The addresses by which an expression of ODS or of the syntax of `LibreOffice` refers to other
/// documents: each text between single quotes followed by `#` (`'file:///a.ods'#$Sheet1.A1`),
/// with its doubled quotes as one, outside text between double quotes; in order and with their
/// repetitions.
#[must_use]
pub fn external_addresses(expression: &str) -> Vec<String> {
    let mut found = Vec::new();
    if !expression.contains('\'') {
        return found;
    }
    let mut rest = expression;
    while let Some(at) = rest.find(['\'', '"']) {
        let quote = if rest[at..].starts_with('\'') {
            '\''
        } else {
            '"'
        };
        let inside = &rest[at + 1..];
        // The quote closes at the first one that is not doubled.
        let mut end = 0;
        let mut doubled = false;
        let closed = loop {
            let Some(close) = inside[end..].find(quote) else {
                break None;
            };
            let close = end + close;
            if inside[close + 1..].starts_with(quote) {
                doubled = true;
                end = close + 2;
            } else {
                break Some(close);
            }
        };
        let Some(close) = closed else {
            return found;
        };
        let tail = &inside[close + 1..];
        if quote == '\'' && tail.starts_with('#') {
            let name = &inside[..close];
            found.push(if doubled {
                name.replace("''", "'")
            } else {
                name.to_owned()
            });
        }
        rest = tail;
    }
    found
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_numbers_of_links_between_brackets_are_read_in_a_formula() {
        assert_eq!(
            external_numbers("SUM([1]S1!A1,[12]S!B2)+'[3]x'"),
            vec![1, 12]
        );
    }

    #[test]
    fn the_numbers_of_links_before_a_quoted_sheet_are_read() {
        assert_eq!(
            external_numbers("'[3]My Sheet'!A1+'[4]a''b'!B1"),
            vec![3, 4]
        );
    }

    #[test]
    fn a_reference_without_a_link_has_no_numbers() {
        assert_eq!(external_numbers("S1!A1"), Vec::<usize>::new());
    }

    #[test]
    fn brackets_inside_a_text_are_not_a_link() {
        assert_eq!(
            external_numbers(r#"CONCATENATE("[1]S!A1")+[2]S!A1"#),
            vec![2]
        );
    }

    #[test]
    fn external_addresses_are_read_quoted_before_a_hash() {
        assert_eq!(
            external_addresses("of:=['file:///a.ods'#$S.A1]+['file:///b''c.ods'#$S.A1]"),
            vec!["file:///a.ods".to_owned(), "file:///b'c.ods".to_owned()]
        );
    }

    #[test]
    fn a_hash_inside_a_text_does_not_give_an_external_address() {
        assert_eq!(
            external_addresses(r#"of:="'x'#"&['S'.A1]"#),
            Vec::<String>::new()
        );
    }

    #[test]
    fn a_quoted_name_without_a_hash_does_not_give_an_external_address() {
        assert_eq!(
            external_addresses("of:=['My Sheet'.A1]"),
            Vec::<String>::new()
        );
    }
}
