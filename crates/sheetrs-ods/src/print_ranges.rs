//! The print ranges of a sheet and the rows and columns that each printed page repeats. ODS keeps
//! them in the attribute `table:print-ranges` of its table and in `table:table-header-rows` and
//! `table:table-header-columns`. The model holds them in the [`sheetrs_core::PrintSetup`] of the
//! sheet, and a workbook from XLSX in the names [`PRINT_AREA`] and [`PRINT_TITLES`] of the sheet.

use sheetrs_core::{CellPos, CellRef, MAX_COLS, MAX_ROWS};

/// The name of a sheet that holds its print ranges.
pub(crate) const PRINT_AREA: &str = "Excel_BuiltIn_Print_Area";

/// The name of a sheet that holds the rows and columns that each printed page repeats.
pub(crate) const PRINT_TITLES: &str = "Excel_BuiltIn_Print_Titles";

/// The columns that are repeated and the rows that are, each as its first and last line.
pub(crate) type Lines = (Option<(u32, u32)>, Option<(u32, u32)>);

/// `lines` with those from `start` up to `end`, cut to the `limit` of the sheet.
pub(crate) fn joined(
    lines: Option<(u32, u32)>,
    start: u64,
    end: u64,
    limit: u32,
) -> Option<(u32, u32)> {
    let end = u32::try_from(end).unwrap_or(limit).min(limit);
    let start = u32::try_from(start).unwrap_or(limit);
    if start >= end {
        return lines;
    }
    let (first, last) = lines.unwrap_or((start, end - 1));
    Some((first.min(start), last.max(end - 1)))
}

/// The lines that the name of the repeated ones, whose expression in the grammar of ODS is
/// `expression`, repeats.
pub(crate) fn lines(expression: &str) -> Lines {
    let (mut columns, mut rows) = (None, None);
    for range in parts(expression, |c| matches!(c, ';' | '~')) {
        let range = range.trim().trim_start_matches('[').trim_end_matches(']');
        let ends: Vec<String> = parts(range, |c| c == ':')
            .into_iter()
            .filter_map(|end| Some(end.rsplit_once('.')?.1.replace('$', "")))
            .collect();
        let [first, last] = ends.as_slice() else {
            continue;
        };
        if let (Ok(first), Ok(last)) = (first.parse::<u64>(), last.parse::<u64>()) {
            rows = joined(rows, first.saturating_sub(1), last, MAX_ROWS);
        } else if let (Some(first), Some(last)) = (column(first), column(last)) {
            columns = joined(columns, u64::from(first), u64::from(last) + 1, MAX_COLS);
        }
    }
    (columns, rows)
}

/// The column that `letters` names.
fn column(letters: &str) -> Option<u32> {
    if !letters.bytes().all(|byte| byte.is_ascii_alphabetic()) {
        return None;
    }
    CellRef::from_a1(&format!("{letters}1"))
        .ok()
        .map(|cell| cell.col.index)
}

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

/// The areas of the print ranges `attribute`, such as `'Sheet 1'.A1:'Sheet 1'.B5`.
pub(crate) fn areas(attribute: &str) -> Vec<(CellPos, CellPos)> {
    let cell = |end: &str| {
        let cell = CellRef::from_a1(end.rsplit_once('.')?.1).ok()?;
        Some(CellPos {
            row: cell.row.index,
            col: cell.col.index,
        })
    };
    parts(attribute, char::is_whitespace)
        .into_iter()
        .filter_map(|range| {
            let mut ends = parts(range, |c| c == ':').into_iter();
            let first = cell(ends.next()?)?;
            let last = match ends.next() {
                Some(end) => cell(end)?,
                None => first,
            };
            Some((first, last))
        })
        .collect()
}

/// The attribute of the print ranges `areas` of the sheet written `sheet`.
pub(crate) fn attribute_of(sheet: &str, areas: &[(CellPos, CellPos)]) -> Option<String> {
    let cell = |pos: CellPos| format!("{}{}", crate::filter::column_letters(pos.col), pos.row + 1);
    let ranges: Vec<String> = areas
        .iter()
        .map(|(first, last)| format!("{sheet}.{}:{sheet}.{}", cell(*first), cell(*last)))
        .collect();
    (!ranges.is_empty()).then(|| ranges.join(" "))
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
        format!("{}{end}", crate::filter::column_letters(column))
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
    fn print_ranges_are_read_as_areas_and_written_from_them_and_from_their_name() {
        for (ranges, sheet, name) in [
            ("Sheet1.A1:Sheet1.B5", "Sheet1", "$Sheet1.$A$1:.$B$5"),
            (
                "'My sheet: a'.A1:'My sheet: a'.D10",
                "'My sheet: a'",
                "$'My sheet: a'.$A$1:.$D$10",
            ),
            (
                "S.A1:S.B5 S.D1:S.E5",
                "S",
                "[$S.$A$1:.$B$5];[$S.$D$1:.$E$5]",
            ),
        ] {
            assert_eq!(attribute_of(sheet, &areas(ranges)).as_deref(), Some(ranges));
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
    fn the_name_of_the_repeated_lines_gives_its_columns_and_rows() {
        assert_eq!(lines("$S.$1:.$2"), (None, Some((0, 1))));
        assert_eq!(lines("$S.$A:.$B"), (Some((0, 1)), None));
        assert_eq!(
            lines("[$S.$A:.$A];[$S.$3:.$3]"),
            (Some((0, 0)), Some((2, 2)))
        );
    }

    #[test]
    fn a_name_that_is_not_a_range_gives_no_print_ranges() {
        assert_eq!(attribute("OFFSET([$S.$A$1];0;0;3;3)"), None);
        assert_eq!(attribute("[#REF!]"), None);
    }
}
