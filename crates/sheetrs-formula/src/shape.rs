//! Telling from their texts that two formulas are one formula copied to another cell.

use std::fmt::Write;

use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS, is_same_name};

use crate::parse::continues_name;

/// A reference to one cell as a formula writes it, each axis with whether it is absolute.
struct Written {
    column: (bool, i64),
    row: (bool, i64),
}

fn written(token: &str) -> Option<Written> {
    let column_absolute = token.starts_with('$');
    let rest = &token[usize::from(column_absolute)..];
    let letters = rest.bytes().take_while(u8::is_ascii_alphabetic).count();
    if !(1..=3).contains(&letters) {
        return None;
    }
    let (column, rest) = rest.split_at(letters);
    let row_absolute = rest.starts_with('$');
    let digits = &rest[usize::from(row_absolute)..];
    if !digits.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    let row = digits
        .parse::<u32>()
        .ok()
        .filter(|row| (1..=MAX_ROWS).contains(row))?;
    let column = column.bytes().fold(0, |index, byte| {
        index * 26 + u32::from(byte.to_ascii_uppercase() - b'A') + 1
    });
    (column <= MAX_COLS).then_some(Written {
        column: (column_absolute, i64::from(column) - 1),
        row: (row_absolute, i64::from(row) - 1),
    })
}

/// Whether the parser may take `name` for a reference to one cell or for the letters that begin one,
/// which [`shape_of`] has to be told about: `TAX2025`, or `N` before `$1`.
#[must_use]
pub fn is_read_in_cells(name: &str) -> bool {
    written(name).is_some()
        || ((1..=3).contains(&name.len()) && name.bytes().all(|byte| byte.is_ascii_alphabetic()))
}

/// The text of the XLSX formula of the cell at `pos` with each relative reference written as its
/// distance from the cell. Two formulas with the same text parse to the same expression but for the
/// references, which [`shift`](crate::shift) moves from one to the other.
///
/// `names` are the defined names that [are read in cells](is_read_in_cells). `None` when the
/// text holds something that this reading does not tell apart: a structured or external reference,
/// an error value, a range with an end that is not a cell.
#[must_use]
pub fn shape_of(text: &str, pos: CellPos, names: &[&str]) -> Option<String> {
    let mut shape = String::with_capacity(text.len() + 8);
    let mut rest = text;
    // Whether what was read last is a reference, and whether a `:` waits for one.
    let (mut reference, mut range) = (false, false);
    // Whether the last reference ends a range, and whether a `!` was just read.
    let (mut ranged, mut sheeted) = (false, false);
    while let Some(first) = rest.chars().next() {
        let in_token = |c: char| continues_name(c) || c == '$';
        let length = if in_token(first) {
            rest.find(|c| !in_token(c)).unwrap_or(rest.len())
        } else if matches!(first, '"' | '\'') {
            rest[1..].find(first)? + 2
        } else {
            first.len_utf8()
        };
        let (token, after) = rest.split_at(length);
        rest = after;
        let is_name = |word: &str| names.iter().any(|name| is_same_name(name, word));
        // After a sheet the parser reads a cell before it looks for a name or a call.
        if sheeted && first.is_whitespace() {
            return None;
        }
        // The parser takes the letters before a `$` for a word of their own.
        if !sheeted
            && let Some((letters, _)) = token.split_once('$')
            && !letters.is_empty()
            && (letters.eq_ignore_ascii_case("inf") || is_name(letters))
        {
            return None;
        }
        let cell = written(token).filter(|_| {
            sheeted || (!after.trim_start().starts_with(['(', '!']) && !is_name(token))
        });
        if range && cell.is_none() {
            return None;
        }
        let is_cell = cell.is_some();
        match cell {
            Some(cell) => {
                shape.push('\u{1}');
                for ((absolute, index), from) in [(cell.column, pos.col), (cell.row, pos.row)] {
                    let _ = if absolute {
                        write!(shape, "${index};")
                    } else {
                        write!(shape, "{};", index - i64::from(from))
                    };
                }
            }
            // The far corner of a range of three cells depends on where they are.
            None if token == ":" => {
                if !reference || ranged {
                    return None;
                }
                shape.push(':');
            }
            // A `$` outside a cell belongs to a range of columns or rows, which moves too.
            None if matches!(first, '[' | '#' | '\\' | '?' | '\u{1}')
                || (first != '"' && first != '\'' && token.contains('$')) =>
            {
                return None;
            }
            None => shape.push_str(token),
        }
        ranged = (is_cell && range) || (token == ":" && ranged);
        range = token == ":";
        sheeted = token == "!";
        reference = is_cell;
    }
    (!range).then_some(shape)
}

#[cfg(test)]
mod tests {
    use sheetrs_core::CellPos;

    use super::shape_of;
    use crate::{Context, Dialect, parse, shift};

    const NAMES: [&str; 3] = ["TAX2025", "N", "A1X"];
    const SHEETS: [&str; 3] = ["Data", "A1", "B2"];

    fn at(row: u32, col: u32) -> CellPos {
        CellPos { row, col }
    }

    #[test]
    fn copies_of_a_formula_share_a_shape_and_parse_to_the_shifted_expression() {
        let context = Context {
            names: &NAMES,
            sheets: Some(&SHEETS),
        };
        let parsed = |text| parse(text, Dialect::Ooxml, context).expect(text);
        for (first, second) in [
            ("A1+B1", "A2+B2"),
            ("SUM($A$1:A1)", "SUM($A$1:A2)"),
            ("Data!A1*$B1+TAX2025", "Data!A2*$B2+TAX2025"),
            ("'My A1'!A1&\"A1:B\"", "'My A1'!A2&\"A1:B\""),
            ("LOG10(A1)+ATAN2 (B1,2)", "LOG10(A2)+ATAN2 (B2,2)"),
            ("A1!A1", "A1!A2"),
        ] {
            let shape = shape_of(first, at(0, 2), &NAMES).expect(first);
            assert_eq!(shape_of(second, at(1, 2), &NAMES), Some(shape), "{second}");
            assert_eq!(shift(&parsed(first), 1, 0), parsed(second), "{second}");
        }
    }

    #[test]
    fn formulas_that_are_not_copies_differ() {
        for (first, second) in [
            ("A1", "A1"),
            ("A$1", "A$2"),
            ("A1+1", "A2+2"),
            ("B1:B1", "B2:C2"),
        ] {
            assert_ne!(
                shape_of(first, at(0, 0), &[]),
                shape_of(second, at(1, 0), &[]),
                "{second}"
            );
        }
    }

    /// A sheet makes a cell of what would be a name or a call without it.
    #[test]
    fn references_after_a_sheet_move_like_any_other() {
        let context = Context {
            names: &NAMES,
            sheets: Some(&SHEETS),
        };
        let parsed = |text| parse(text, Dialect::Ooxml, context).expect(text);
        for (first, second) in [
            ("Data!TAX2025", "Data!TAX2026"),
            ("Data!A1 (Data!A1:B2)", "Data!A2 (Data!A2:B3)"),
        ] {
            let shape = shape_of(first, at(0, 2), &NAMES).expect(first);
            assert_eq!(shape_of(second, at(1, 2), &NAMES), Some(shape), "{second}");
            assert_eq!(shift(&parsed(first), 1, 0), parsed(second), "{second}");
        }
        assert_ne!(
            shape_of("Data!TAX2025", at(0, 2), &NAMES),
            shape_of("Data!TAX2025", at(1, 2), &NAMES)
        );
    }

    #[test]
    fn texts_that_move_in_other_ways_have_no_shape() {
        for text in [
            "SUM(A:A)",
            "SUM(1:2)",
            "SUM($A:$A)",
            "SUM(A1:B)",
            "SUM(A1 :B1)",
            "SUM(A1:Data!B1)",
            "A1:B2!C3",
            "Table1[Column]",
            "[1]Data!A1",
            "A1#",
            "#REF!A1",
            "\"open",
            "B1:$A$5:A1",
            "N$1",
            "INF$1",
            "Data! A1",
        ] {
            assert_eq!(shape_of(text, at(0, 0), &NAMES), None, "{text}");
        }
    }
}
