//! Hiding and showing columns, as the `<col>` elements of the part of the sheet that the model
//! carries without reading.

use std::fmt::Write;

use sheetrs_core::{MAX_COLS, Workbook};

use crate::Error;
use crate::frame::attribute;

/// The width, in characters, that a column hidden without an element of its own gets when its
/// sheet gives no default width.
const FALLBACK_WIDTH: &str = "8.43";

/// Hides the columns of `runs`, each as its first column and how many follow, in the `<cols>` of
/// the sheet; the widths and styles that the columns have stay.
pub(crate) fn hide_columns(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
) -> Result<(), Error> {
    set_hidden(workbook, sheet, runs, true)
}

/// Shows the columns of `runs`, each as its first column and how many follow; a column that is
/// not hidden stays as it is.
pub(crate) fn show_columns(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
) -> Result<(), Error> {
    set_hidden(workbook, sheet, runs, false)
}

fn set_hidden(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
    hidden: bool,
) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    // The columns of the XML are counted from one.
    let mut ranges = Vec::new();
    for (first, count) in runs.iter().filter(|(_, count)| *count > 0) {
        let end = first
            .checked_add(*count)
            .filter(|end| *end <= MAX_COLS)
            .ok_or(Error::OutOfRange)?;
        ranges.push((first + 1, end));
    }
    let has_frame = workbook
        .sheets()
        .nth(index)
        .is_some_and(|view| view.opaque().is_some());
    if !has_frame {
        // No column is hidden in a sheet that keeps none, so showing has nothing to do.
        return if hidden && !ranges.is_empty() {
            Err(Error::ColumnsNotKept)
        } else {
            Ok(())
        };
    }
    let mut result = Ok(());
    workbook.edit_sheet_opaque(index, |opaque| {
        result = String::from_utf8(opaque.frame.head.clone())
            .map_err(|_| Error::ColumnsNotKept)
            .and_then(|head| with_hidden_columns(&head, &ranges, hidden))
            .map(|changed| {
                if let Some(changed) = changed {
                    opaque.frame.head = changed.into_bytes();
                }
            });
    })?;
    result
}

/// A `<col>` element: the columns it covers, from one, and its other attributes in order.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Col {
    min: u32,
    max: u32,
    rest: Vec<(String, String)>,
}

impl Col {
    fn is_hidden(&self) -> bool {
        self.rest
            .iter()
            .any(|(name, value)| name == "hidden" && matches!(value.as_str(), "1" | "true"))
    }

    /// The same columns, hidden or shown.
    fn with_hidden(mut self, hidden: bool) -> Self {
        if self.is_hidden() == hidden {
            return self;
        }
        self.rest.retain(|(name, _)| name != "hidden");
        if hidden {
            self.rest.push(("hidden".to_owned(), "1".to_owned()));
        }
        self
    }

    fn write(&self, out: &mut String) {
        let _ = write!(out, r#"<col min="{}" max="{}""#, self.min, self.max);
        for (name, value) in &self.rest {
            let _ = write!(out, r#" {name}="{value}""#);
        }
        out.push_str("/>");
    }
}

/// The element `<col>` that `tag` is; `None` when it has no `min` and `max` that are numbers or
/// has an attribute that is not quoted with `"`.
fn parse_col(tag: &str) -> Option<Col> {
    let body = tag
        .strip_prefix("<col")?
        .trim_end_matches('>')
        .trim_end_matches('/');
    let (mut min, mut max, mut rest) = (None, None, Vec::new());
    let mut remaining = body.trim_start();
    while let Some((name, after)) = remaining.split_once("=\"") {
        let (value, next) = after.split_once('"')?;
        match name.trim() {
            "min" => min = value.parse().ok(),
            "max" => max = value.parse().ok(),
            other => rest.push((other.to_owned(), value.to_owned())),
        }
        remaining = next.trim_start();
    }
    remaining.is_empty().then_some(())?;
    let (min, max) = (min?, max?);
    (1 <= min && min <= max && max <= MAX_COLS).then_some(())?;
    Some(Col { min, max, rest })
}

/// Where the element `<cols>` is in `head`, as the start of its tag and the end of its element.
fn cols_span(head: &str) -> Option<(usize, usize)> {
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

/// The elements `<col>` of the text between `<cols>` and `</cols>`; `None` when one cannot be
/// read.
fn parse_cols(inner: &str) -> Option<Vec<Col>> {
    let mut cols = Vec::new();
    let mut from = 0;
    while let Some(found) = inner[from..].find("<col") {
        let start = from + found;
        let after = start + "<col".len();
        let tag_end = after + inner[after..].find('>')? + 1;
        if inner[after..].starts_with([' ', '/', '>']) {
            cols.push(parse_col(&inner[start..tag_end])?);
        }
        from = tag_end;
    }
    Some(cols)
}

/// The width that a column hidden without an element of its own is given: the default of the
/// sheet.
fn default_width(head: &str) -> String {
    head.find("<sheetFormatPr")
        .and_then(|start| {
            let end = start + head[start..].find('>')?;
            attribute(&head[start..=end], "defaultColWidth").map(|(_, _, width)| width.to_owned())
        })
        .unwrap_or_else(|| FALLBACK_WIDTH.to_owned())
}

/// The elements of `cols` with the columns `low..=high` hidden or shown. An element is split
/// where the range cuts it, and the columns of the range that no element covers get one when
/// they are hidden. Elements that touch and say the same become one.
fn toggled(cols: Vec<Col>, (low, high): (u32, u32), hidden: bool, width: &str) -> Vec<Col> {
    let mut out = Vec::new();
    let mut inside = Vec::new();
    for col in cols {
        if col.max < low || col.min > high {
            out.push(col);
            continue;
        }
        if col.min < low {
            out.push(Col {
                max: low - 1,
                ..col.clone()
            });
        }
        if col.max > high {
            out.push(Col {
                min: high + 1,
                ..col.clone()
            });
        }
        inside.push(
            Col {
                min: col.min.max(low),
                max: col.max.min(high),
                ..col
            }
            .with_hidden(hidden),
        );
    }
    if hidden {
        inside.sort_by_key(|col| col.min);
        let mut gaps = Vec::new();
        let mut next = low;
        for col in &inside {
            if col.min > next {
                gaps.push((next, col.min - 1));
            }
            next = next.max(col.max + 1);
        }
        if next <= high {
            gaps.push((next, high));
        }
        inside.extend(gaps.into_iter().map(|(min, max)| Col {
            min,
            max,
            rest: vec![
                ("width".to_owned(), width.to_owned()),
                ("hidden".to_owned(), "1".to_owned()),
            ],
        }));
    }
    out.extend(inside);
    out.sort_by_key(|col| (col.min, col.max));
    let mut merged: Vec<Col> = Vec::with_capacity(out.len());
    for col in out {
        match merged.last_mut() {
            Some(last) if last.max + 1 == col.min && last.rest == col.rest => last.max = col.max,
            _ => merged.push(col),
        }
    }
    merged
}

/// `head`, the part of the sheet before its cells, with the columns of `ranges` (first and last,
/// from one) hidden or shown; `None` when it stays as it is.
///
/// # Errors
///
/// [`Error::ColumnsNotKept`] when the head has no `<worksheet>` or its columns cannot be read.
fn with_hidden_columns(
    head: &str,
    ranges: &[(u32, u32)],
    hidden: bool,
) -> Result<Option<String>, Error> {
    if !head.contains("<worksheet") {
        return Err(Error::ColumnsNotKept);
    }
    let (start, end) = cols_span(head).unwrap_or((head.len(), head.len()));
    let current = if start == end {
        Vec::new()
    } else {
        let inner = head[start..end]
            .strip_suffix("</cols>")
            .and_then(|element| element.split_once('>'))
            .map_or("", |(_, inner)| inner);
        parse_cols(inner).ok_or(Error::ColumnsNotKept)?
    };
    let width = default_width(head);
    let changed = ranges.iter().fold(current.clone(), |cols, range| {
        toggled(cols, *range, hidden, &width)
    });
    if changed == current {
        return Ok(None);
    }
    let mut out = String::with_capacity(head.len() + 64);
    out.push_str(&head[..start]);
    if !changed.is_empty() {
        out.push_str("<cols>");
        for col in &changed {
            col.write(&mut out);
        }
        out.push_str("</cols>");
    }
    out.push_str(&head[end..]);
    Ok(Some(out))
}

#[cfg(test)]
mod tests {
    use super::with_hidden_columns;

    const OPEN: &str = r#"<?xml version="1.0"?><worksheet xmlns="x">"#;

    fn hide(head: &str, ranges: &[(u32, u32)]) -> Option<String> {
        with_hidden_columns(head, ranges, true).ok().flatten()
    }

    fn show(head: &str, ranges: &[(u32, u32)]) -> Option<String> {
        with_hidden_columns(head, ranges, false).ok().flatten()
    }

    #[test]
    fn a_sheet_without_columns_gets_them_before_its_cells() {
        let head = format!("{OPEN}<sheetFormatPr defaultRowHeight=\"15\"/>");
        assert_eq!(
            hide(&head, &[(2, 3)]),
            Some(format!(
                r#"{head}<cols><col min="2" max="3" width="8.43" hidden="1"/></cols>"#
            ))
        );
    }

    #[test]
    fn a_hidden_gap_has_the_default_width_of_the_sheet() {
        let head = format!(r#"{OPEN}<sheetFormatPr defaultColWidth="12.5"/>"#);
        assert_eq!(
            hide(&head, &[(1, 1)]),
            Some(format!(
                r#"{head}<cols><col min="1" max="1" width="12.5" hidden="1"/></cols>"#
            ))
        );
    }

    #[test]
    fn an_element_is_split_where_the_range_cuts_it_and_keeps_its_attributes() {
        let head = format!(r#"{OPEN}<cols><col min="1" max="5" width="9" style="3"/></cols>"#);
        assert_eq!(
            hide(&head, &[(2, 3)]),
            Some(format!(
                r#"{OPEN}<cols><col min="1" max="1" width="9" style="3"/><col min="2" max="3" width="9" style="3" hidden="1"/><col min="4" max="5" width="9" style="3"/></cols>"#
            ))
        );
    }

    #[test]
    fn showing_the_columns_that_were_hidden_joins_the_pieces_again() {
        let head = format!(r#"{OPEN}<cols><col min="1" max="5" width="9" style="3"/></cols>"#);
        let hidden = hide(&head, &[(2, 3)]).expect("changed");
        assert_eq!(show(&hidden, &[(2, 3)]), Some(head));
    }

    #[test]
    fn hidden_columns_that_touch_and_say_the_same_become_one_element() {
        let same = format!(r#"{OPEN}<cols><col min="2" max="3" width="8.43" hidden="1"/></cols>"#);
        assert_eq!(
            hide(&same, &[(4, 4)]),
            Some(format!(
                r#"{OPEN}<cols><col min="2" max="4" width="8.43" hidden="1"/></cols>"#
            ))
        );
        let other = format!(r#"{OPEN}<cols><col min="2" max="3" width="9" hidden="1"/></cols>"#);
        assert_eq!(
            hide(&other, &[(4, 4)]),
            Some(format!(
                r#"{OPEN}<cols><col min="2" max="3" width="9" hidden="1"/><col min="4" max="4" width="8.43" hidden="1"/></cols>"#
            ))
        );
    }

    #[test]
    fn showing_the_last_hidden_column_of_an_element_that_only_hides_keeps_its_width() {
        let head = format!(r#"{OPEN}<cols><col min="2" max="2" width="8.43" hidden="1"/></cols>"#);
        assert_eq!(
            show(&head, &[(2, 2)]),
            Some(format!(
                r#"{OPEN}<cols><col min="2" max="2" width="8.43"/></cols>"#
            ))
        );
    }

    #[test]
    fn a_state_that_is_already_there_leaves_the_head_as_it_was() {
        let head = format!(r#"{OPEN}<cols><col min="2" max="3" width="9" hidden="true"/></cols>"#);
        assert_eq!(hide(&head, &[(2, 3)]), None);
        assert_eq!(show(&head, &[(5, 9)]), None);
        assert_eq!(show(OPEN, &[(1, 9)]), None);
        assert_eq!(hide(&head, &[]), None);
    }

    #[test]
    fn a_head_that_cannot_be_read_stays() {
        let single = format!(r"{OPEN}<cols><col min='2' max='3'/></cols>");
        assert_eq!(hide(&single, &[(1, 1)]), None);
        assert_eq!(hide("", &[(1, 1)]), None);
    }

    #[test]
    fn a_col_out_of_the_sheet_is_not_readable() {
        for cols in [
            r#"<col min="1" max="4294967295"/>"#,
            r#"<col min="0" max="3"/>"#,
            r#"<col min="5" max="3"/>"#,
        ] {
            let head = format!("{OPEN}<cols>{cols}</cols>");
            assert!(
                with_hidden_columns(&head, &[(1, 1)], true).is_err(),
                "{cols}"
            );
        }
    }

    #[test]
    fn a_col_inside_another_leaves_no_gap_that_overlaps() {
        let head = format!(r#"{OPEN}<cols><col min="2" max="10"/><col min="3" max="4"/></cols>"#);
        let changed = hide(&head, &[(1, 10)]).unwrap_or_default();
        assert!(!changed.contains(r#"min="5" max="10" width"#), "{changed}");
    }
}
