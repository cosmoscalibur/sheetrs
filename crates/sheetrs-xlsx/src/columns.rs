//! The `<cols>` element of a worksheet part: its elements are read into the attributes of the
//! columns of the model, and written again from them.

use std::fmt::Write as _;

use quick_xml::Reader;
use quick_xml::events::Event;
use sheetrs_core::{LineAttrs, MAX_COLS, SheetBuilder, SheetView, Size};

use crate::Error;
use crate::xml::{COLUMN_NAMES, attribute, line_attributes};

/// The width, in characters, that a hidden column without a width of its own gets when its sheet
/// gives no default width.
const FALLBACK_WIDTH: f64 = 8.43;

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

/// Moves the elements `<col>` of `frame_head` into the attributes of the columns of `sheet`. An
/// element whose `min` and `max` are not numbers of columns of the sheet is dropped, and where
/// the columns overlap the first element keeps them.
pub(crate) fn take(
    frame_head: &mut Vec<u8>,
    sheet: &mut SheetBuilder<'_>,
    part: &str,
) -> Result<(), Error> {
    let head = String::from_utf8_lossy(frame_head).into_owned();
    let Some((start, end)) = span(&head) else {
        return Ok(());
    };
    let mut reader = Reader::from_str(&head[start..end]);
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
                let attrs = line_attributes(&element, &["min", "max"], &COLUMN_NAMES, part)?;
                if let [Some(min), Some(max)] = bounds
                    && 1 <= min
                    && min <= max
                    && max <= MAX_COLS
                    && !attrs.is_default()
                {
                    sheet.set_column_attrs(min - 1, max - 1, &attrs);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let mut kept = head[..start].to_owned();
    kept.push_str(&head[end..]);
    *frame_head = kept.into_bytes();
    Ok(())
}

/// The `defaultColWidth` of the `sheetFormatPr` of `head`, which a hidden column with no width
/// of its own takes.
fn default_width(head: &str) -> f64 {
    head.find("<sheetFormatPr")
        .and_then(|start| {
            let end = start + head[start..].find('>')?;
            let tag = &head[start..=end];
            let at = tag.find(" defaultColWidth=\"")? + " defaultColWidth=\"".len();
            tag[at..].split('"').next()?.trim().parse::<f64>().ok()
        })
        .filter(|width| width.is_finite() && *width >= 0.0)
        .unwrap_or(FALLBACK_WIDTH)
}

/// The text of a width as an attribute holds it.
fn number(value: f64) -> String {
    let text = format!("{value:.4}");
    text.trim_end_matches('0').trim_end_matches('.').to_owned()
}

fn write_col(out: &mut String, first: u32, last: u32, attrs: &LineAttrs, width: f64, extra: bool) {
    let _ = write!(out, r#"<col min="{}" max="{}""#, first + 1, last + 1);
    let text = match attrs.size {
        Some(size @ Size::Characters(_)) => size.in_characters().to_string(),
        Some(points) => number(points.in_characters()),
        None => number(width),
    };
    let _ = write!(out, r#" width="{text}""#);
    if extra && !attrs.extra.is_empty() {
        out.push(' ');
        out.push_str(&attrs.extra);
    }
    if attrs.hidden {
        out.push_str(r#" hidden="1""#);
    }
    if attrs.custom {
        out.push_str(r#" customWidth="1""#);
    }
    out.push_str("/>");
}

/// `head` with the `<cols>` of the columns of `sheet` written where the schema puts it, before the
/// cells; the attributes that the model does not interpret are written when `extra` is set.
pub(crate) fn put(head: &str, sheet: SheetView<'_>, extra: bool) -> String {
    let mut out = match span(head) {
        Some((start, end)) => format!("{}{}", &head[..start], &head[end..]),
        None => head.to_owned(),
    };
    let width = default_width(head);
    let mut cols = String::new();
    for (first, last, attrs) in sheet.column_attrs() {
        write_col(&mut cols, first, last, attrs, width, extra);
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
    use super::{number, span};

    #[test]
    fn the_element_is_found_whole_and_not_mistaken_for_another() {
        let head = r#"<sheetFormatPr/><colsX/><cols><col min="1" max="2"/></cols>"#;
        let (start, end) = span(head).expect("found");
        assert_eq!(&head[start..end], r#"<cols><col min="1" max="2"/></cols>"#);
        assert_eq!(span("<cols/>"), Some((0, 7)));
        assert_eq!(span("<sheetFormatPr/>"), None);
    }

    #[test]
    fn a_width_is_written_without_trailing_zeros() {
        assert_eq!(number(8.43), "8.43");
        assert_eq!(number(12.0), "12");
        assert_eq!(number(0.0), "0");
    }
}
