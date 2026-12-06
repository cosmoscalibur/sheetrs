//! Writer of a sheet as delimited text, as `LibreOffice` exports it with the text filter.

use std::io::Write;

use sheetrs_core::{CellPos, Locale, ValueRef, Workbook};

use crate::{Charset, Error};

/// Which text cells an export quotes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TextQuotes {
    /// Those that hold the separator, the delimiter or a line break.
    WhenNeeded,
    /// Every text cell.
    Always,
}

/// What an export writes for a value.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Contents {
    /// The text that the number format of the cell writes.
    AsShown,
    /// The text of the edit line of the cell.
    AsEdited,
}

/// What an export writes for a cell with a formula.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FormulaCells {
    /// Its result.
    Results,
    /// The formula.
    Formulas,
}

/// The options of the export, those of the dialog of the text filter (its tokens in the string of
/// filter options: the separator is the first, the delimiter the second, the character set the
/// third, quoting every text cell the seventh, the contents as shown the ninth, the formulas the
/// tenth, the byte order mark the fourteenth).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct WriteOptions {
    /// The character that ends a field.
    pub separator: char,
    /// The character that quotes a field that needs it; `None` quotes no field.
    pub delimiter: Option<char>,
    /// Which text cells are quoted.
    pub text_quotes: TextQuotes,
    /// Whether text of UTF-8 starts with a byte order mark.
    pub byte_order_mark: bool,
    /// The character set of the bytes.
    pub charset: Charset,
    /// What a value is written as.
    pub contents: Contents,
    /// What a cell with a formula is written as.
    pub formula_cells: FormulaCells,
}

impl Default for WriteOptions {
    /// What the dialog of the filter starts with: a comma between fields, `"` around the fields
    /// that need it, UTF-8, and the cells as shown.
    fn default() -> Self {
        Self {
            separator: ',',
            delimiter: Some('"'),
            text_quotes: TextQuotes::WhenNeeded,
            byte_order_mark: false,
            charset: Charset::Utf8,
            contents: Contents::AsShown,
            formula_cells: FormulaCells::Results,
        }
    }
}

/// What a field holds, which decides whether it is quoted.
enum Field {
    /// A text cell, the text result of a formula, an error or the text of a formula: quoted when
    /// the options quote every text cell.
    Text(String),
    /// Anything else: quoted only when it needs it.
    Other(String),
}

/// Writes the sheet at index `sheet` of `workbook` to `destination`: one line per row from the
/// first row to the last one that has a cell, each ended by `\n` and with a field for every column
/// up to the last one that has a cell. A field is quoted when it holds the separator, the
/// delimiter or a line break, and a delimiter inside it is doubled. Numbers and dates follow the
/// number format of the cell and the locale of the workbook; booleans are `TRUE` and `FALSE`. A
/// formula that the engine cannot read is written as its result, even with the formulas saved.
///
/// # Errors
///
/// [`Error::NoSheet`] when the workbook has no sheet at `sheet`, and [`Error::Io`] when the
/// destination cannot be written.
pub fn write<W: Write>(
    workbook: &Workbook,
    sheet: usize,
    options: &WriteOptions,
    mut destination: W,
) -> Result<(), Error> {
    let view = workbook.sheets().nth(sheet).ok_or(Error::NoSheet(sheet))?;
    let (mut last_row, mut last_col) = (None::<u32>, 0);
    for (pos, _) in view.cells_by_column() {
        last_row = Some(last_row.map_or(pos.row, |row| row.max(pos.row)));
        last_col = last_col.max(pos.col);
    }
    match options.charset {
        Charset::Utf16 => destination.write_all(&[0xff, 0xfe])?,
        Charset::Utf8 if options.byte_order_mark => {
            destination.write_all("\u{feff}".as_bytes())?;
        }
        _ => {}
    }
    let Some(last_row) = last_row else {
        return Ok(());
    };
    let locale = workbook.locale();
    let mut cells = view.cells().peekable();
    let mut line = String::new();
    let mut bytes = Vec::new();
    for row in 0..=last_row {
        line.clear();
        for col in 0..=last_col {
            if col > 0 {
                line.push(options.separator);
            }
            if let Some((pos, cell)) = cells.next_if(|(pos, _)| pos.row == row && pos.col == col) {
                let formula =
                    if options.formula_cells == FormulaCells::Formulas && cell.formula.is_some() {
                        sheetrs_formula::formula_text(workbook, sheet, pos)
                    } else {
                        None
                    };
                let field = match formula {
                    Some(text) => Some(Field::Text(format!("={text}"))),
                    None => field(workbook, (sheet, pos), &cell.value, locale, options),
                };
                if let Some(field) = field {
                    push_field(&mut line, field, options);
                }
            }
        }
        line.push('\n');
        bytes.clear();
        encode(&line, options.charset, &mut bytes);
        destination.write_all(&bytes)?;
    }
    Ok(())
}

/// What the cell at `pos` of the sheet `sheet` writes: its value as its number format shows it, or
/// as its edit line does.
fn field(
    workbook: &Workbook,
    (sheet, pos): (usize, CellPos),
    value: &ValueRef<'_>,
    locale: &std::sync::Arc<Locale>,
    options: &WriteOptions,
) -> Option<Field> {
    let format = workbook.number_format_of(sheet, pos);
    match value {
        ValueRef::Empty => None,
        ValueRef::Error(kind) => Some(Field::Text(kind.as_text().to_owned())),
        ValueRef::Text(_) if options.contents == Contents::AsShown => {
            sheetrs_formula::shown_text(format, value, locale).map(Field::Text)
        }
        ValueRef::Text(text) => Some(Field::Text((*text).to_owned())),
        ValueRef::Bool(flag) => Some(Field::Other(
            if *flag { "TRUE" } else { "FALSE" }.to_owned(),
        )),
        ValueRef::Number(number) if format.eq_ignore_ascii_case("General") => {
            Some(Field::Other(localized(general(*number), locale)))
        }
        ValueRef::Number(_) if options.contents == Contents::AsShown => {
            sheetrs_formula::shown_text(format, value, locale).map(Field::Other)
        }
        ValueRef::Number(_) => sheetrs_formula::edit_text(format, value, locale).map(Field::Other),
    }
}

fn push_field(line: &mut String, field: Field, options: &WriteOptions) {
    let Some(delimiter) = options.delimiter else {
        let (Field::Text(text) | Field::Other(text)) = field;
        line.push_str(&text);
        return;
    };
    let (text, quoted) = match field {
        Field::Text(text) => {
            let quoted = options.text_quotes == TextQuotes::Always
                || needs_quotes(&text, options.separator, delimiter);
            (text, quoted)
        }
        Field::Other(text) => {
            let quoted = needs_quotes(&text, options.separator, delimiter);
            (text, quoted)
        }
    };
    if !quoted {
        line.push_str(&text);
        return;
    }
    line.push(delimiter);
    for character in text.chars() {
        if character == delimiter {
            line.push(delimiter);
        }
        line.push(character);
    }
    line.push(delimiter);
}

fn needs_quotes(text: &str, separator: char, delimiter: char) -> bool {
    text.chars().any(|character| {
        character == separator || character == delimiter || character == '\n' || character == '\r'
    })
}

/// `text` with the decimal point of the locale.
fn localized(text: String, locale: &Locale) -> String {
    match locale.decimal() {
        '.' => text,
        point => text.replace('.', &point.to_string()),
    }
}

/// Appends the bytes of `text` in `charset`: a character that the set has no byte for is `?`.
fn encode(text: &str, charset: Charset, out: &mut Vec<u8>) {
    match charset {
        Charset::Utf8 => out.extend_from_slice(text.as_bytes()),
        Charset::Utf16 => {
            for unit in text.encode_utf16() {
                out.extend_from_slice(&unit.to_le_bytes());
            }
        }
        Charset::Latin1 | Charset::Windows1252 | Charset::Ascii => {
            out.extend(
                text.chars()
                    .map(|character| crate::charset::byte_of(character, charset).unwrap_or(b'?')),
            );
        }
    }
}

/// The number as General format shows it.
///
/// It has 15 significant digits. A number whose first digit is at power `e` of ten is written in
/// full from `1E-4` up to `1E+15`, and as a mantissa and an exponent from `1E+16` up. A number
/// below `1E-4` is written in full when it is at least `1E-9` and its decimals are no more than
/// 16, and otherwise as a mantissa and an exponent (`1E-10`, `1.5E+016`).
pub(crate) fn general(number: f64) -> String {
    let Some(found) = sheetrs_io::fifteen_digits(number) else {
        return "0".to_owned();
    };
    let length = i32::try_from(found.digits.len()).unwrap_or(i32::MAX);
    let plain = match found.exponent {
        16.. => false,
        -4..=15 => true,
        -9..=-5 => length - 1 - found.exponent <= 16,
        _ => false,
    };
    if plain {
        found.plain(number)
    } else {
        found.scientific(2)
    }
}
