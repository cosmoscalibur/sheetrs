//! The `<cols>` element of a worksheet part: its elements are read into the attributes of the
//! columns of the model, and written again from them.

use std::fmt::Write as _;

use quick_xml::Reader;
use quick_xml::events::Event;
use sheetrs_core::{LineAttrs, MAX_COLS, SheetBuilder, SheetView, Size};

use crate::Error;
use crate::xml::{COLUMN_NAMES, attribute, line_attributes};

/// The twips of the digit with which `LibreOffice` converts the default width of the columns of a
/// package without a styles part: 2 millimeters, where the digit of its default font is 111.
pub(crate) const DIGIT_WITHOUT_STYLES: f64 = 1440.0 * 2.0 / 25.4;

/// The default width, in digits, of the columns of a sheet without `<sheetFormatPr>`, or whose
/// `baseColWidth` is 0.
const DIGITS_WITHOUT_FORMAT: f64 = 8.5;

/// The `baseColWidth` of a `<sheetFormatPr>` that has none.
const BASE_WITHOUT_ATTRIBUTE: f64 = 8.0;

/// The twips that `LibreOffice` adds to the digits of `baseColWidth`: five pixels.
const BASE_PADDING_TWIPS: f64 = 75.0;

/// The width that `LibreOffice` gives the columns without a `<col>` of the sheet whose part begins
/// with `head`, with a digit of `digit` twips: `defaultColWidth` digits when it is above 0, else
/// `baseColWidth` digits (8 without the attribute) and five pixels, else, without
/// `<sheetFormatPr>` or with a `baseColWidth` of 0, eight digits and a half; each rounded to whole
/// twips.
pub(crate) fn read_default_width(head: &[u8], digit: f64, part: &str) -> Result<Size, Error> {
    let mut reader = Reader::from_reader(head);
    reader.config_mut().check_end_names = false;
    let mut buffer = Vec::new();
    let mut twips = (DIGITS_WITHOUT_FORMAT * digit).round();
    loop {
        match reader
            .read_event_into(&mut buffer)
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Start(element) | Event::Empty(element)
                if element.local_name().as_ref() == "sheetFormatPr" =>
            {
                let number = |name| -> Result<Option<f64>, Error> {
                    Ok(attribute(&element, name, part)?
                        .and_then(|text| text.trim().parse::<f64>().ok())
                        .filter(|number| number.is_finite() && *number >= 0.0))
                };
                twips = match (number("defaultColWidth")?, number("baseColWidth")?) {
                    (Some(width), _) if width > 0.0 => (width * digit).round(),
                    (_, Some(0.0)) => twips,
                    (_, base) => (base.unwrap_or(BASE_WITHOUT_ATTRIBUTE) * digit
                        + BASE_PADDING_TWIPS)
                        .round(),
                };
                break;
            }
            Event::Start(element) if element.local_name().as_ref() == "sheetData" => break,
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    Ok(Size::Points(twips / 20.0))
}

/// Where the element `<cols>` is in `head`, as the start of its tag and the end of its element.
fn span(head: &str) -> Option<(usize, usize)> {
    let mut from = 0;
    while let Some(found) = head[from..].find("<cols") {
        let start = from + found;
        let after = start + "<cols".len();
        if !head[after..].starts_with(['>', '/', ' ']) {
            from = after;
            continue;
        }
        let tag_end = after + head[after..].find('>')? + 1;
        if head[start..tag_end].ends_with("/>") {
            return Some((start, tag_end));
        }
        let close = "</cols>";
        let end = tag_end + head[tag_end..].find(close)? + close.len();
        return Some((start, end));
    }
    None
}

/// Moves the elements `<col>` of `frame_head` into the attributes of the columns of `sheet`, from
/// every element `<cols>` it has. An element whose `min` and `max` are not numbers of columns of
/// the sheet is dropped (a `max` past the last column stops at it), and where the columns overlap
/// the first element keeps them. An element without `width` gives its columns the standard width,
/// as `LibreOffice` does whatever the default width of the sheet. With `digit`, a width in digits is
/// taken to points with a digit of `digit` twips, as `LibreOffice` does in a package without a
/// styles part.
pub(crate) fn take(
    frame_head: &mut Vec<u8>,
    sheet: &mut SheetBuilder<'_>,
    part: &str,
    digit: Option<f64>,
) -> Result<(), Error> {
    let mut head = String::from_utf8_lossy(frame_head).into_owned();
    let mut taken = false;
    while let Some((start, end)) = span(&head) {
        taken = true;
        read_cols(&head[start..end], sheet, part, digit)?;
        head.replace_range(start..end, "");
    }
    if taken {
        *frame_head = head.into_bytes();
    }
    Ok(())
}

/// The columns, first and last, that `head` gives a cell style.
pub(crate) fn styled_columns(head: &str) -> Vec<(u32, u32)> {
    let mut found = Vec::new();
    let mut rest = head;
    while let Some((start, end)) = span(rest) {
        push_styled_columns(&rest[start..end], &mut found);
        rest = &rest[end..];
    }
    found
}

/// Adds to `found` the columns that the element `<cols>` `text` gives a cell style.
fn push_styled_columns(text: &str, found: &mut Vec<(u32, u32)>) {
    let mut reader = Reader::from_str(text);
    reader.config_mut().check_end_names = false;
    // What cannot be read is reported when the columns are read.
    while let Ok(event) = reader.read_event() {
        match event {
            Event::Start(element) | Event::Empty(element)
                if element.local_name().as_ref() == "col" =>
            {
                let [min, max, style] = ["min", "max", "style"].map(|name| {
                    let text = attribute(&element, name, "").ok().flatten()?;
                    text.trim().parse::<u32>().ok()
                });
                if let (Some(min), Some(max), Some(_)) = (min, max, style)
                    && 1 <= min
                    && min <= max
                    && min <= MAX_COLS
                {
                    found.push((min - 1, max.min(MAX_COLS) - 1));
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
}

/// Tells `sheet` the columns that have a cell style, which the cells read next depend on; the
/// attributes of the columns are read after the cells.
pub(crate) fn expect_column_styles(sheet: &mut SheetBuilder<'_>, columns: &[(u32, u32)]) {
    for &(first, last) in columns {
        sheet.expect_column_style(first, last);
    }
}

/// Reads the elements `<col>` of the element `<cols>` `text` into the columns of `sheet`.
fn read_cols(
    text: &str,
    sheet: &mut SheetBuilder<'_>,
    part: &str,
    digit: Option<f64>,
) -> Result<(), Error> {
    let mut reader = Reader::from_str(text);
    reader.config_mut().check_end_names = false;
    loop {
        match reader
            .read_event()
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Start(element) | Event::Empty(element)
                if element.local_name().as_ref() == "col" =>
            {
                let bounds = [
                    attribute(&element, "min", part)?,
                    attribute(&element, "max", part)?,
                ]
                .map(|text| text.and_then(|text| text.trim().parse::<u32>().ok()));
                let mut attrs = line_attributes(&element, &["min", "max"], &COLUMN_NAMES, part)?;
                // The style 0 is that of a column without style.
                attrs.style = attrs.style.filter(|style| *style != 0);
                attrs.size = Some(match (attrs.size, digit) {
                    (None, _) => Size::STANDARD_COLUMN,
                    (Some(Size::Characters(characters)), Some(digit)) if characters > 0.0 => {
                        Size::Points((characters * digit).round() / 20.0)
                    }
                    (Some(size), _) => size,
                });
                if let [Some(min), Some(max)] = bounds
                    && 1 <= min
                    && min <= max
                    && min <= MAX_COLS
                {
                    sheet.set_column_attrs(min - 1, max.min(MAX_COLS) - 1, &attrs);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

/// The `<sheetFormatPr>` of a sheet whose part and styles the writer builds: the width of a column
/// without a `<col>` is the default width of `sheet`, or the standard width of `LibreOffice` when it
/// has none, in characters of a digit of `digit`
/// twips, and the height of a row is the one `LibreOffice` writes for its default font (12.8
/// points). Without it `LibreOffice` gives such a column the width of eight characters and a half.
pub(crate) fn sheet_format(sheet: SheetView<'_>, digit: f64) -> String {
    format!(
        r#"<sheetFormatPr defaultColWidth="{}" defaultRowHeight="12.8"/>"#,
        sheet
            .default_column_width()
            .unwrap_or(Size::STANDARD_COLUMN)
            .in_characters_with(digit)
    )
}

/// Writes the element `<col>` of the columns `first` to `last`, a column without a width of its own with
/// `default`, the default width of its sheet.
fn write_col(
    out: &mut String,
    (first, last): (u32, u32),
    attrs: &LineAttrs,
    extra: bool,
    digit: f64,
    default: Size,
) {
    let _ = write!(out, r#"<col min="{}" max="{}""#, first + 1, last + 1);
    let width = attrs.size.unwrap_or(default).in_characters_with(digit);
    let _ = write!(out, r#" width="{width}""#);
    if extra && !attrs.extra.is_empty() {
        out.push(' ');
        out.push_str(&attrs.extra);
    }
    if attrs.visibility.is_hidden() {
        out.push_str(r#" hidden="1""#);
    }
    if attrs.custom {
        out.push_str(r#" customWidth="1""#);
    }
    if let Some(style) = attrs.style {
        let _ = write!(out, r#" style="{style}""#);
    }
    out.push_str("/>");
}

/// `head` with the `<cols>` of the columns of `sheet` written where the schema puts it, before the
/// cells, with the widths in characters of a digit of `digit` twips; the attributes that the model
/// does not interpret are written when `extra` is set.
pub(crate) fn put(head: &str, sheet: SheetView<'_>, extra: bool, digit: f64) -> String {
    let mut out = match span(head) {
        Some((start, end)) => format!("{}{}", &head[..start], &head[end..]),
        None => head.to_owned(),
    };
    let mut cols = String::new();
    let default = sheet
        .default_column_width()
        .unwrap_or(Size::STANDARD_COLUMN);
    for (first, last, attrs) in sheet.column_attrs() {
        write_col(&mut cols, (first, last), attrs, extra, digit, default);
    }
    if !cols.is_empty() {
        out.push_str("<cols>");
        out.push_str(&cols);
        out.push_str("</cols>");
    }
    out
}

#[cfg(test)]
mod tests {
    use super::span;

    #[test]
    fn an_element_is_found_whole_and_not_mistaken_for_another_that_starts_alike() {
        let head = r#"<sheetFormatPr/><colsX/><cols><col min="1" max="2"/></cols>"#;
        let (start, end) = span(head).expect("found");
        assert_eq!(&head[start..end], r#"<cols><col min="1" max="2"/></cols>"#);
        assert_eq!(span("<cols/>"), Some((0, 7)));
        assert_eq!(span("<sheetFormatPr/>"), None);
    }
}
