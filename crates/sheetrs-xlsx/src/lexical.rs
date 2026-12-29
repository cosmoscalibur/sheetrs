//! Reading of cell contents the way `LibreOffice` 26.8 loads them, including its
//! behaviour for text that is not what the cell type announces.

use std::borrow::Cow;
use std::cell::RefCell;

use sheetrs_core::{ErrorKind, MAX_COLS, MAX_ROWS};
use sheetrs_io::{XML_WHITESPACE, decimal_prefix, integer_prefix_skipping, is_wide_whitespace};

/// The whitespace skipped before a stored number.
const NUMBER_WHITESPACE: [char; 2] = [' ', '\t'];

/// The number a stored text stands for.
///
/// After optional leading spaces and tabs and a sign, the longest prefix that is a decimal
/// number counts; text without such a prefix is zero. `NaN` (unsigned), `1.#NAN`, `INF` and
/// `1.#INF` are the words for not-a-number and infinity.
pub(crate) fn number(text: &str) -> f64 {
    let rest = text.trim_start_matches(NUMBER_WHITESPACE);
    let (negative, unsigned, signed) = match rest.strip_prefix('-') {
        Some(after) => (true, after, true),
        None => match rest.strip_prefix('+') {
            Some(after) => (false, after, true),
            None => (false, rest, false),
        },
    };
    if (!signed && unsigned.starts_with("NaN")) || unsigned.starts_with("1.#NAN") {
        return f64::NAN;
    }
    if unsigned.starts_with("INF") || unsigned.starts_with("1.#INF") {
        return if negative {
            f64::NEG_INFINITY
        } else {
            f64::INFINITY
        };
    }
    let magnitude = decimal_prefix(unsigned).map_or(0.0, |prefix| prefix.parse().unwrap_or(0.0));
    if negative { -magnitude } else { magnitude }
}

/// A stored boolean: `true` in any case, or any number other than zero.
pub(crate) fn boolean(text: &str) -> bool {
    if text.eq_ignore_ascii_case("true") {
        return true;
    }
    let value = number(text);
    value.is_nan() || value.abs() > 0.0
}

/// Whether `expression` is nothing but a reference to a cell or a range of another document,
/// such as `[1]Sheet!$A$1:$B$2`.
pub(crate) fn is_external_reference(expression: &str) -> bool {
    let Some(rest) = expression.strip_prefix('[') else {
        return false;
    };
    let Some((index, rest)) = rest.split_once(']') else {
        return false;
    };
    if index.is_empty() || !index.bytes().all(|byte| byte.is_ascii_digit()) {
        return false;
    }
    let Some((_, cells)) = rest.rsplit_once('!') else {
        return false;
    };
    let cell = |text: &str| {
        let text = text.replace('$', "");
        let letters = text.bytes().take_while(u8::is_ascii_alphabetic).count();
        letters > 0
            && letters <= 3
            && text.len() > letters
            && text[letters..].bytes().all(|byte| byte.is_ascii_digit())
    };
    cells.split(':').count() <= 2 && cells.split(':').all(cell)
}

/// Whether a flag attribute of the workbook part, such as `date1904` or `hidden`, is on: the
/// words `true`, `on` and `t`, or a number other than zero.
pub(crate) fn workbook_flag(text: &str) -> bool {
    if matches!(text, "true" | "on" | "t") {
        return true;
    }
    let rest = text.trim_start_matches(XML_WHITESPACE);
    let unsigned = rest.strip_prefix(['-', '+']).unwrap_or(rest);
    unsigned
        .bytes()
        .take_while(u8::is_ascii_digit)
        .any(|digit| digit != b'0')
}

/// The index a stored shared-string reference stands for, or `None` when it is negative.
pub(crate) fn shared_string_index(text: &str) -> Option<usize> {
    usize::try_from(integer_prefix_skipping(text, is_wide_whitespace)).ok()
}

/// The error a cell of type `e` without a formula holds, and the formula `LibreOffice` makes of
/// its text, which is every text:
///
/// - the classic errors and `#SPILL!` give their name;
/// - a blank text gives an empty formula (`Err:520`);
/// - any other text gives itself, without the `=` that opens a formula.
///
/// The six classic errors are matched ignoring case and surrounding whitespace; other text is read
/// as the formula it would be, so most of it is `#NAME?`, and what it gives once the formula is
/// calculated (`1` is the number 1) is left to the calculation, which the cell is flagged for.
pub(crate) fn constant_error(text: &str) -> (ErrorKind, Option<&str>) {
    const CLASSIC: [(&str, ErrorKind); 6] = [
        ("#NULL!", ErrorKind::Null),
        ("#DIV/0!", ErrorKind::DivZero),
        ("#VALUE!", ErrorKind::Value),
        ("#NUM!", ErrorKind::Num),
        ("#N/A", ErrorKind::Na),
        ("#NAME?", ErrorKind::Name),
    ];
    let trimmed = text.trim_matches(XML_WHITESPACE);
    let formula = trimmed.strip_prefix('=').unwrap_or(trimmed);
    // A blank text is a formula that does not compile, with no text to keep.
    if formula.is_empty() {
        return (ErrorKind::Other("Err:520".into()), Some(""));
    }
    let upper = trimmed.to_ascii_uppercase();
    for (name, kind) in CLASSIC {
        if upper == name {
            return (kind, Some(name));
        }
        if upper.starts_with(name) {
            return (ErrorKind::Other("Err:509".into()), Some(formula));
        }
    }
    match upper.as_str() {
        "#SPILL!" => (ErrorKind::Other("#SPILL!".into()), Some("#SPILL!")),
        "#GETTING_DATA" => (ErrorKind::Other("Err:509".into()), Some(formula)),
        _ => (ErrorKind::Name, Some(formula)),
    }
}

/// The functions, as an XLSX file spells them, whose cells `LibreOffice` calculates again on load
/// even when they cache a number.
const RECALCULATED_FUNCTIONS: [&str; 12] = [
    "NOW",
    "TODAY",
    "RAND",
    "RANDBETWEEN",
    "OFFSET",
    "INDIRECT",
    "INFO",
    "CELL",
    "HYPERLINK",
    "_xlfn.RANDARRAY",
    "_xlfn.FILTERXML",
    "_xlfn.FORMULATEXT",
];

/// Whether `formula` calls a function with which `LibreOffice`, on load, also calculates again
/// the formulas that read an array formula: one of those it calculates again on load, but for
/// `FILTERXML`.
pub(crate) fn recalculates_array_readers(formula: &str) -> bool {
    recalculated_on_load(formula) && !sheetrs_io::calls_any(formula, &["_xlfn.FILTERXML"])
}

/// Whether `formula` calls a function that `LibreOffice` calculates again when it loads the cell.
pub(crate) fn recalculated_on_load(formula: &str) -> bool {
    sheetrs_io::calls_any(formula, &RECALCULATED_FUNCTIONS)
}

/// Whether `formula` is the text of an error: `#`, letters, digits, `/`, `!` and `?`.
fn error_literal(formula: &str) -> bool {
    formula.strip_prefix('#').is_some_and(|rest| {
        rest.chars()
            .all(|c| c.is_ascii_alphanumeric() || matches!(c, '/' | '!' | '?'))
    })
}

/// Whether `LibreOffice` keeps the result cached with a formula of this text: a text that does
/// not compile is an error in the office, whatever the cell caches.
///
/// The scanner of `sheetrs-formula` reads the texts of ODS, so the text is put in its terms: its
/// separator of arguments and of the cells of a row is `;`, and `|` separates the rows. In XLSX
/// `,` separates arguments and the cells of a row and `;` the rows, a `;` outside an array is an
/// error, the line breaks and tabs between the tokens are spaces, and the text of an error
/// compiles.
pub(crate) fn compiles(formula: &str) -> bool {
    let body = formula.trim_matches(' ');
    if body.is_empty() {
        return false;
    }
    if error_literal(body) {
        return true;
    }
    TRANSLATED.with_borrow_mut(|text| compiles_translated(body, text))
}

thread_local! {
    /// The translated text that the last call of [`compiles`] on the thread left.
    static TRANSLATED: RefCell<String> = const { RefCell::new(String::new()) };
}

/// Whether `body`, put in the terms of the scanner in `text`, compiles.
fn compiles_translated(body: &str, text: &mut String) -> bool {
    const PREFIX: &str = "xlsx";
    text.clear();
    text.push_str(PREFIX);
    text.push(':');
    let mut quote: Option<char> = None;
    let mut array = false;
    for character in body.chars() {
        match (quote, character) {
            (Some(open), c) => {
                if c == open {
                    quote = None;
                }
                text.push(c);
            }
            (None, '"' | '\'') => {
                quote = Some(character);
                text.push(character);
            }
            (None, '{') => {
                array = true;
                text.push('{');
            }
            (None, '}') => {
                array = false;
                text.push('}');
            }
            (None, '\n' | '\t' | '\r') => text.push(' '),
            (None, ',') => text.push(';'),
            (None, ';') if array => text.push('|'),
            (None, ';') => return false,
            (None, c) => text.push(c),
        }
    }
    if text.trim_end_matches(' ').ends_with(',') {
        return false;
    }
    sheetrs_formula::keeps_cached_result(text, &[(PREFIX, sheetrs_formula::Grammar::Excel)])
}

/// The text of a shared or inline string with its line breaks normalized: a carriage return
/// and a line feed in either order are one line feed.
pub(crate) fn normalize_line_breaks(text: &str) -> Cow<'_, str> {
    if !text.contains('\r') {
        return Cow::Borrowed(text);
    }
    let mut normalized = String::with_capacity(text.len());
    let mut characters = text.chars().peekable();
    while let Some(character) = characters.next() {
        let partner = match character {
            '\r' => Some('\n'),
            '\n' => Some('\r'),
            _ => None,
        };
        if partner.is_some() && characters.peek() == partner.as_ref() {
            characters.next();
            normalized.push('\n');
        } else {
            normalized.push(character);
        }
    }
    Cow::Owned(normalized)
}

/// The cells a `ref` attribute covers, as `LibreOffice` reads it.
pub(crate) struct Area {
    first_col: u32,
    last_col: u32,
    first_row: u64,
    last_row: u64,
    /// Whether the end of the range is a column alone or an incomplete row, so that its last
    /// row is the end of the sheet, which an array formula does not follow.
    pub(crate) open_ended: bool,
}

impl Area {
    /// Whether the cell at zero-based `row` and `col` lies inside the area.
    pub(crate) fn contains(&self, row: u32, col: u32) -> bool {
        let (row, col) = (u64::from(row) + 1, col + 1);
        (self.first_col..=self.last_col).contains(&col)
            && (self.first_row..=self.last_row).contains(&row)
    }

    /// Whether the cell at zero-based `row` and `col` is the first row and column of the area.
    pub(crate) fn starts_at(&self, row: u32, col: u32) -> bool {
        self.first_row == u64::from(row) + 1 && self.first_col == col + 1
    }

    /// The first and last cell of the area, zero-based and cut at `rows` and `cols`.
    pub(crate) fn corners(
        &self,
        rows: u32,
        cols: u32,
    ) -> (sheetrs_core::CellPos, sheetrs_core::CellPos) {
        let (row, col) = self.end_within(rows, cols);
        (
            sheetrs_core::CellPos {
                row: u32::try_from(self.first_row - 1)
                    .unwrap_or(u32::MAX)
                    .min(row),
                col: (self.first_col - 1).min(col),
            },
            sheetrs_core::CellPos { row, col },
        )
    }

    /// The last row and column of the area, zero-based and cut at `rows` and `cols`.
    pub(crate) fn end_within(&self, rows: u32, cols: u32) -> (u32, u32) {
        let row = self.last_row.min(u64::from(rows));
        (
            u32::try_from(row - 1).expect("the cut fits 32 bits"),
            self.last_col.min(cols) - 1,
        )
    }
}

/// One side of a range, with its 1-based numbers.
enum Corner {
    Cell {
        col: u32,
        row: u64,
    },
    Column(u32),
    Row(u64),
    /// The end of a range whose row `LibreOffice` does not take as a row: it covers the column
    /// down to the last row and ignores what follows the column.
    Open {
        col: u32,
    },
}

/// The 1-based number of a column written in letters, if the sheet has it.
fn column_number(letters: &str) -> Option<u32> {
    letters.bytes().try_fold(0_u32, |col, byte| {
        let col = col * 26 + u32::from(byte.to_ascii_uppercase() - b'A' + 1);
        (col <= MAX_COLS).then_some(col)
    })
}

/// Parses one side of a range. The end of a range is lenient about a row that is zero,
/// negative or beyond the sheet; a row inside the sheet must be followed by nothing.
fn corner(text: &str, end: bool) -> Option<Corner> {
    let text = text.strip_prefix('$').unwrap_or(text);
    let letters = text
        .find(|character: char| !character.is_ascii_alphabetic())
        .unwrap_or(text.len());
    let (letters, rest) = text.split_at(letters);
    if letters.is_empty() {
        let row = rest.parse::<u64>().ok().filter(|row| *row >= 1)?;
        return rest
            .bytes()
            .all(|byte| byte.is_ascii_digit())
            .then_some(Corner::Row(row));
    }
    let col = column_number(letters)?;
    if rest.is_empty() {
        return Some(Corner::Column(col));
    }
    let rest = rest.strip_prefix('$').unwrap_or(rest);
    if rest.is_empty() {
        return end.then_some(Corner::Open { col });
    }
    let (negative, body) = match rest.as_bytes().first() {
        Some(b'+') => (false, &rest[1..]),
        Some(b'-') => (true, &rest[1..]),
        Some(byte) if byte.is_ascii_digit() => (false, rest),
        _ => return None,
    };
    let digits = body.bytes().take_while(u8::is_ascii_digit).count();
    let row = body[..digits].bytes().fold(0_u64, |row, byte| {
        row.saturating_mul(10)
            .saturating_add(u64::from(byte - b'0'))
    });
    let in_sheet = !negative && (1..=u64::from(MAX_ROWS)).contains(&row);
    if in_sheet {
        (digits == body.len()).then_some(Corner::Cell { col, row })
    } else {
        end.then_some(Corner::Open { col })
    }
}

/// Reads a `ref` attribute: a cell, or a range of cells, of whole columns or of whole rows,
/// in either order and followed by spaces. `None` when `LibreOffice` rejects it.
pub(crate) fn area(text: &str) -> Option<Area> {
    let text = text.trim_end_matches(' ');
    let Some((first, last)) = text.split_once(':') else {
        return match corner(text, false)? {
            Corner::Cell { col, row } => Some(Area {
                first_col: col,
                last_col: col,
                first_row: row,
                last_row: row,
                open_ended: false,
            }),
            _ => None,
        };
    };
    Some(match (corner(first, false)?, corner(last, true)?) {
        (
            Corner::Cell { col, row },
            Corner::Cell {
                col: col2,
                row: row2,
            },
        ) => Area {
            first_col: col.min(col2),
            last_col: col.max(col2),
            first_row: row.min(row2),
            last_row: row.max(row2),
            open_ended: false,
        },
        (Corner::Cell { col, row }, Corner::Column(col2) | Corner::Open { col: col2 }) => Area {
            first_col: col.min(col2),
            last_col: col.max(col2),
            first_row: row,
            last_row: u64::MAX,
            open_ended: true,
        },
        (Corner::Column(col), Corner::Column(col2)) => Area {
            first_col: col.min(col2),
            last_col: col.max(col2),
            first_row: 1,
            last_row: u64::MAX,
            open_ended: false,
        },
        (Corner::Row(row), Corner::Row(row2)) => Area {
            first_col: 1,
            last_col: MAX_COLS,
            first_row: row.min(row2),
            last_row: row.max(row2),
            open_ended: false,
        },
        _ => return None,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_reference_to_a_cell_of_another_workbook_is_external() {
        assert!(is_external_reference("[1]S1!$A$1"));
    }

    #[test]
    fn a_reference_to_a_range_of_a_sheet_with_a_space_of_another_workbook_is_external() {
        assert!(is_external_reference("[2]Sheet 1!A1:$B$2"));
    }

    #[test]
    fn a_reference_inside_a_formula_is_not_a_plain_external_reference() {
        assert!(!is_external_reference("SUM([1]S1!$A$1,1)"));
    }

    #[test]
    fn a_reference_without_a_workbook_is_not_external() {
        assert!(!is_external_reference("S1!$A$1"));
    }

    #[test]
    fn a_workbook_that_is_not_a_number_is_not_external() {
        assert!(!is_external_reference("[x]S1!A1"));
    }
}

#[cfg(test)]
mod compile_tests {
    use super::compiles;

    #[test]
    fn plain_formulas_are_compiled() {
        for text in [
            "$CU$10",
            "CONCATENATE(CV2,CW2,CX2,CY2,CZ2)",
            r#"IF(BC1086>0,"Sí","No")"#,
            r#"$CU$115&";"&$CU$116"#,
            "ROUND(INGRESOS!BC$162*G6,-3)",
            "SUM(A1:B2)",
            "SUM({1,2;3,4})",
            "#N/A",
        ] {
            assert!(compiles(text), "{text}");
        }
    }

    #[test]
    fn broken_formulas_are_not_compiled() {
        for text in [
            "",
            "  ",
            "1+",
            "*2",
            "1 2",
            "SUM(1;2)",
            "SUM(1,",
            "SUM({1,2;3})",
            "1)",
            "()",
        ] {
            assert!(!compiles(text), "{text:?}");
        }
    }

    #[test]
    fn a_verdict_does_not_depend_on_the_text_before_it() {
        let texts = [
            ("SUM(A1:B2)", true),
            ("SUM(1,", false),
            ("SUM(1;2)", false),
            ("IF(A1>0,\"a\",\"b\")", true),
            ("1+", false),
            ("SUM({1,2;3,4})", true),
            ("SUM(1,", false),
            ("A1", true),
        ];
        for (text, verdict) in texts.into_iter().chain(texts.into_iter().rev()) {
            assert_eq!(compiles(text), verdict, "{text:?}");
        }
    }
}

/// The letters of the column at zero-based `col`.
pub(crate) fn column_letters(col: u32) -> String {
    let mut number = col + 1;
    let mut letters = Vec::new();
    while number > 0 {
        let rest = u8::try_from((number - 1) % 26).unwrap_or(0);
        letters.push(char::from(b'A' + rest));
        number = (number - 1) / 26;
    }
    letters.iter().rev().collect()
}
