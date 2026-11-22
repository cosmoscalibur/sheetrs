//! The `<autoFilter>` of a worksheet part: the rows it covers are the ones whose hidden state is
//! a filter's.

use quick_xml::Reader;
use quick_xml::events::Event;
use sheetrs_core::{MAX_ROWS, SheetBuilder};

use crate::Error;
use crate::xml::attribute;

/// The row, from zero, of a cell address such as `A3` or `$A$3`.
fn row_of(address: &str) -> Option<u32> {
    let digits = address.trim_start_matches(|c: char| c == '$' || c.is_ascii_alphabetic());
    let row: u32 = digits.trim_start_matches('$').parse().ok()?;
    row.checked_sub(1).filter(|row| *row < MAX_ROWS)
}

/// The first and last row, from zero, of the `ref` of the `<autoFilter>` child of the worksheet
/// that `tail` holds, which is the part after its `<sheetData>`.
fn covered_rows(tail: &[u8], part: &str) -> Result<Option<(u32, u32)>, Error> {
    let mut reader = Reader::from_reader(tail);
    reader.config_mut().check_end_names = false;
    reader.config_mut().allow_unmatched_ends = true;
    let mut depth = 0_usize;
    loop {
        match reader
            .read_event()
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Start(element) | Event::Empty(element)
                if depth == 0 && element.local_name().as_ref() == "autoFilter" =>
            {
                let Some(reference) = attribute(&element, "ref", part)? else {
                    return Ok(None);
                };
                let (first, last) = reference
                    .split_once(':')
                    .unwrap_or((reference.as_str(), reference.as_str()));
                return Ok(row_of(first.trim())
                    .zip(row_of(last.trim()))
                    .filter(|(first, last)| first <= last));
            }
            Event::Start(_) => depth += 1,
            Event::End(_) => depth = depth.saturating_sub(1),
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// Makes filtered the rows of `sheet` that the `<autoFilter>` in `tail` hides: a stretch of
/// consecutive hidden rows that starts inside the rows the filter covers is filtered up to
/// where the filter ends, and a stretch that starts before them stays hidden by hand.
pub(crate) fn mark(tail: &[u8], sheet: &mut SheetBuilder<'_>, part: &str) -> Result<(), Error> {
    if let Some((first, last)) = covered_rows(tail, part)? {
        sheet.mark_filtered_rows(first, last);
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rows_follow_filter_reference() {
        let rows = |tail: &str| covered_rows(tail.as_bytes(), "p").expect("well formed");
        assert_eq!(
            rows(r#"<autoFilter ref="A3:B10"><filterColumn colId="0"/></autoFilter></worksheet>"#),
            Some((2, 9))
        );
        assert_eq!(rows(r#"<autoFilter ref="$C$2:$D$4"/>"#), Some((1, 3)));
        assert_eq!(rows(r#"<autoFilter ref="B7"/>"#), Some((6, 6)));
        assert_eq!(rows(r#"<autoFilter ref="B7:B3"/>"#), None);
        assert_eq!(rows(r#"<autoFilter ref="B0:B3"/>"#), None);
        assert_eq!(rows(r"<autoFilter/>"), None);
        assert_eq!(
            rows(r#"<extLst><ext><autoFilter ref="A1:A9"/></ext></extLst></worksheet>"#),
            None
        );
        assert_eq!(rows("</worksheet>"), None);
    }
}
