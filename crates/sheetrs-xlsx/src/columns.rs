//! The `<cols>` element of a worksheet part: its elements are read into the attributes of the
//! columns of the model, and written again from them.

use std::fmt::Write as _;

use quick_xml::Reader;
use quick_xml::events::Event;
use sheetrs_core::{LineAttrs, MAX_COLS, SheetBuilder, SheetView, Size};

use crate::Error;
use crate::xml::{COLUMN_NAMES, attribute, line_attributes};

/// The size of a column whose element `<col>` has no `width`: the standard width of `LibreOffice`,
/// whatever `defaultColWidth` the sheet has.
const WIDTH_WITHOUT_ATTRIBUTE: Size = Size::Points(64.0);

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

fn write_col(out: &mut String, first: u32, last: u32, attrs: &LineAttrs, extra: bool) {
    let _ = write!(out, r#"<col min="{}" max="{}""#, first + 1, last + 1);
    let width = attrs
        .size
        .unwrap_or(WIDTH_WITHOUT_ATTRIBUTE)
        .in_characters();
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
    out.push_str("/>");
}

/// `head` with the `<cols>` of the columns of `sheet` written where the schema puts it, before the
/// cells; the attributes that the model does not interpret are written when `extra` is set.
pub(crate) fn put(head: &str, sheet: SheetView<'_>, extra: bool) -> String {
    let mut out = match span(head) {
        Some((start, end)) => format!("{}{}", &head[..start], &head[end..]),
        None => head.to_owned(),
    };
    let mut cols = String::new();
    for (first, last, attrs) in sheet.column_attrs() {
        write_col(&mut cols, first, last, attrs, extra);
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
    fn element_found_whole_not_mistaken() {
        let head = r#"<sheetFormatPr/><colsX/><cols><col min="1" max="2"/></cols>"#;
        let (start, end) = span(head).expect("found");
        assert_eq!(&head[start..end], r#"<cols><col min="1" max="2"/></cols>"#);
        assert_eq!(span("<cols/>"), Some((0, 7)));
        assert_eq!(span("<sheetFormatPr/>"), None);
    }
}
