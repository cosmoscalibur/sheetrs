//! The places a manifest names: a cell or a range of a sheet, as `Sheet!A1` or `'Sheet 1'!A1:B2`.

use sheetrs_core::{CellPos, CellRef, Workbook};

use crate::Error;

/// A cell or a range of cells of a sheet, by the name of the sheet.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Target {
    /// The name of the sheet.
    pub sheet: String,
    /// The first row and column.
    pub first: CellPos,
    /// The last row and column, which is not before the first.
    pub last: CellPos,
    /// Whether the text names a range, so that a value is a table of rows and not one value.
    pub range: bool,
}

impl Target {
    /// Reads `Sheet!A1` or `Sheet!A1:B2`; a sheet name with anything but letters, digits and `_`
    /// is quoted with `'`, which a quote inside the name doubles.
    ///
    /// # Errors
    ///
    /// [`Error::Reference`] when the text is neither.
    pub fn parse(text: &str) -> Result<Self, Error> {
        let bad = || Error::Reference(text.to_owned());
        let (sheet, rest) = if let Some(quoted) = text.strip_prefix('\'') {
            let mut name = String::new();
            let mut chars = quoted.char_indices();
            let mut end = None;
            while let Some((index, character)) = chars.next() {
                if character == '\'' {
                    if quoted[index + 1..].starts_with('\'') {
                        name.push('\'');
                        chars.next();
                    } else {
                        end = Some(index + 1);
                        break;
                    }
                } else {
                    name.push(character);
                }
            }
            let end = end.ok_or_else(bad)?;
            let rest = quoted[end..].strip_prefix('!').ok_or_else(bad)?;
            (name, rest)
        } else {
            let (name, rest) = text.split_once('!').ok_or_else(bad)?;
            (name.to_owned(), rest)
        };
        if sheet.is_empty() {
            return Err(bad());
        }
        let corner = |part: &str| {
            CellRef::from_a1(part)
                .map(|cell| CellPos {
                    row: cell.row.index,
                    col: cell.col.index,
                })
                .map_err(|_| bad())
        };
        let (first, last, range) = if let Some((a, b)) = rest.split_once(':') {
            (corner(a)?, corner(b)?, true)
        } else {
            let cell = corner(rest)?;
            (cell, cell, false)
        };
        Ok(Self {
            sheet,
            first: CellPos {
                row: first.row.min(last.row),
                col: first.col.min(last.col),
            },
            last: CellPos {
                row: first.row.max(last.row),
                col: first.col.max(last.col),
            },
            range,
        })
    }

    /// A target of the cells from `first` to `last`, a range unless they are the same cell.
    #[must_use]
    pub fn of(sheet: &str, first: CellPos, last: CellPos) -> Self {
        Self {
            sheet: sheet.to_owned(),
            first,
            last,
            range: first != last,
        }
    }

    /// The rows the target covers.
    #[must_use]
    pub fn rows(&self) -> u32 {
        self.last.row - self.first.row + 1
    }

    /// The columns the target covers.
    #[must_use]
    pub fn columns(&self) -> u32 {
        self.last.col - self.first.col + 1
    }

    /// The index of its sheet in `workbook`: the sheet with exactly that name, else the first
    /// that is the same without regard to case, as the office finds a sheet.
    ///
    /// # Errors
    ///
    /// [`Error::NoSuchSheet`] when the workbook has none.
    pub fn sheet_index(&self, workbook: &Workbook) -> Result<usize, Error> {
        sheet_index(workbook, &self.sheet)
    }
}

/// The index of the sheet called `name`.
pub(crate) fn sheet_index(workbook: &Workbook, name: &str) -> Result<usize, Error> {
    workbook
        .find_sheet_position(name)
        .ok_or_else(|| Error::NoSuchSheet(name.to_owned()))
}

fn column_letters(mut col: u32) -> String {
    let mut letters = Vec::new();
    col += 1;
    while col > 0 {
        let rest = (col - 1) % 26;
        letters.push(char::from(b'A' + u8::try_from(rest).unwrap_or(0)));
        col = (col - 1) / 26;
    }
    letters.iter().rev().collect()
}

fn cell_text(pos: CellPos) -> String {
    format!("{}{}", column_letters(pos.col), pos.row + 1)
}

impl std::fmt::Display for Target {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let plain = !self.sheet.is_empty()
            && self
                .sheet
                .chars()
                .all(|character| character.is_alphanumeric() || character == '_')
            && !self
                .sheet
                .starts_with(|character: char| character.is_ascii_digit());
        if plain {
            write!(formatter, "{}!", self.sheet)?;
        } else {
            write!(formatter, "'{}'!", self.sheet.replace('\'', "''"))?;
        }
        write!(formatter, "{}", cell_text(self.first))?;
        if self.range {
            write!(formatter, ":{}", cell_text(self.last))?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_reference_is_displayed_as_it_was_parsed() {
        for text in [
            "Data!A1",
            "Data!A1:B7",
            "'My sheet'!C3",
            "'It''s'!AA10:AB11",
            "'1st'!A1",
            "Sheet_2!XFD1048576",
        ] {
            let target = Target::parse(text).expect("parses");
            assert_eq!(target.to_string(), text);
        }
    }

    #[test]
    fn a_range_written_backwards_is_displayed_from_its_first_corner() {
        let backwards = Target::parse("S!B3:A1").expect("parses");
        assert_eq!(backwards.to_string(), "S!A1:B3");
    }

    #[test]
    fn a_range_written_backwards_has_the_rows_and_columns_between_its_corners() {
        let backwards = Target::parse("S!B3:A1").expect("parses");
        assert_eq!((backwards.rows(), backwards.columns()), (3, 2));
    }

    #[test]
    fn a_text_that_is_not_a_sheet_and_an_area_is_refused_as_a_reference() {
        for text in [
            "A1",
            "!A1",
            "S!",
            "S!A",
            "S!1",
            "'S!A1",
            "'S'A1",
            "S!A1:",
            "S!A:A",
            "S!A1048577",
        ] {
            assert!(
                matches!(Target::parse(text), Err(Error::Reference(_))),
                "{text}"
            );
        }
    }
}
