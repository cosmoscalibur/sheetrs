//! The print ranges of a sheet, which ODS keeps in the attribute `table:print-ranges` of its table
//! and the model in the name [`PRINT_AREA`] of the sheet.

use sheetrs_core::{CellRef, MAX_COLS, MAX_ROWS};

/// The name of a sheet that holds its print ranges.
pub(crate) const PRINT_AREA: &str = "Excel_BuiltIn_Print_Area";

/// The parts of `text` between the characters that `separates` accepts outside the quotes of
/// sheet names.
fn parts(text: &str, separates: impl Fn(char) -> bool) -> Vec<&str> {
    let mut quoted = false;
    text.split(|c| {
        quoted ^= c == '\'';
        !quoted && separates(c)
    })
    .filter(|part| !part.is_empty())
    .collect()
}

/// The expression of the name of the print ranges `attribute`, such as
/// `'Sheet 1'.A1:'Sheet 1'.B5`; `None` when it holds no range.
pub(crate) fn expression(attribute: &str) -> Option<String> {
    let ranges: Vec<String> = parts(attribute, char::is_whitespace)
        .into_iter()
        .map(|range| {
            let mut ends = parts(range, |c| c == ':').into_iter().map(|end| {
                let (sheet, cell) = end.rsplit_once('.')?;
                let cell = CellRef::from_a1(cell).ok()?.to_a1();
                let letters = cell.find(|c: char| c.is_ascii_digit())?;
                Some((sheet, format!("${}${}", &cell[..letters], &cell[letters..])))
            });
            let (sheet, first) = ends.next()??;
            Some(match ends.next() {
                Some(last) => format!("${sheet}.{first}:.{}", last?.1),
                None => format!("${sheet}.{first}"),
            })
        })
        .collect::<Option<_>>()?;
    match ranges.as_slice() {
        [] => None,
        [range] => Some(range.clone()),
        _ => Some(
            ranges
                .iter()
                .map(|range| format!("[{range}]"))
                .collect::<Vec<_>>()
                .join(";"),
        ),
    }
}

/// The print ranges of the name whose expression in the grammar of ODS is `expression`; `None`
/// when it is not a list of ranges of one sheet each.
pub(crate) fn attribute(expression: &str) -> Option<String> {
    let ranges: Vec<String> = parts(expression, |c| matches!(c, ';' | '~'))
        .into_iter()
        .map(|range| {
            let range = range.trim().trim_start_matches('[').trim_end_matches(']');
            let mut ends = parts(range, |c| c == ':').into_iter();
            let (sheet, first) = ends.next()?.rsplit_once('.')?;
            let sheet = sheet.strip_prefix('$').unwrap_or(sheet);
            let (sheet, last) = match ends.next() {
                Some(last) => {
                    let (other, cell) = last.rsplit_once('.')?;
                    let other = other.strip_prefix('$').unwrap_or(other);
                    (
                        sheet,
                        Some((if other.is_empty() { sheet } else { other }, cell)),
                    )
                }
                None => (sheet, None),
            };
            if sheet.is_empty() {
                return None;
            }
            let first = corner(first, false)?;
            Some(match last {
                Some((other, cell)) => {
                    format!("{sheet}.{first}:{other}.{}", corner(cell, true)?)
                }
                None => format!("{sheet}.{first}"),
            })
        })
        .collect::<Option<_>>()?;
    (!ranges.is_empty()).then(|| ranges.join(" "))
}

/// The cell of one end of a range written as `end`, which may name only its column or its row;
/// `is_last` says which end.
fn corner(end: &str, is_last: bool) -> Option<String> {
    let end = end.replace('$', "");
    let whole = if end.bytes().all(|byte| byte.is_ascii_digit()) {
        let column = if is_last { MAX_COLS - 1 } else { 0 };
        let first = sheetrs_core::CellPos {
            row: 0,
            col: column,
        };
        format!("{}{end}", crate::filter::column_letters(first.col))
    } else if end.bytes().all(|byte| byte.is_ascii_alphabetic()) {
        format!("{end}{}", if is_last { MAX_ROWS } else { 1 })
    } else {
        end
    };
    CellRef::from_a1(&whole).ok().map(|cell| cell.to_a1())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn print_ranges_and_the_expression_of_their_name_convert_into_each_other() {
        for (ranges, name) in [
            ("Sheet1.A1:Sheet1.B5", "$Sheet1.$A$1:.$B$5"),
            (
                "'My sheet: a'.A1:'My sheet: a'.D10",
                "$'My sheet: a'.$A$1:.$D$10",
            ),
            ("S.A1:S.B5 S.D1:S.E5", "[$S.$A$1:.$B$5];[$S.$D$1:.$E$5]"),
        ] {
            assert_eq!(expression(ranges).as_deref(), Some(name));
            assert_eq!(attribute(name).as_deref(), Some(ranges));
        }
    }

    #[test]
    fn a_print_range_of_whole_columns_or_rows_ends_at_the_edge_of_the_sheet() {
        assert_eq!(
            attribute("$Cols.$A:.$C").as_deref(),
            Some("Cols.A1:Cols.C1048576")
        );
        assert_eq!(attribute("$S.$2:.$3").as_deref(), Some("S.A2:S.XFD3"));
    }

    #[test]
    fn a_name_that_is_not_a_range_gives_no_print_ranges() {
        assert_eq!(attribute("OFFSET([$S.$A$1];0;0;3;3)"), None);
        assert_eq!(attribute("[#REF!]"), None);
    }
}
