//! The drawings (charts, pictures, shapes) of an XLSX sheet, which the package keeps in parts of
//! their own, each anchored to the cells it goes from and to. When rows or columns are inserted or
//! deleted the anchors follow as the oracle saves them.

use sheetrs_core::markup::spans;
use sheetrs_core::{OpaquePackage, Workbook};

use crate::lines::Axis;
use crate::notes::{Steps, related};

/// Where the line `index` of an anchor is after `steps`. One inside deleted lines keeps its
/// number, as in the oracle.
fn anchored_after(mut index: u32, steps: Steps<'_>) -> u32 {
    for &(inserted, first, count) in steps {
        if inserted && index >= first {
            index = index.saturating_add(count);
        } else if !inserted && index >= first.saturating_add(count) {
            index -= count;
        }
    }
    index
}

/// Whether one of the deletions of `steps` takes every line from `from` to `to`.
fn all_deleted(mut from: u32, mut to: u32, steps: Steps<'_>) -> bool {
    for &(inserted, first, count) in steps {
        if !inserted && from >= first && to < first.saturating_add(count) {
            return true;
        }
        let step = [(inserted, first, count)];
        (from, to) = (anchored_after(from, &step), anchored_after(to, &step));
    }
    false
}

const NAMESPACE: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

/// The prefix, with its colon, that the drawing `xml` gives the names of its anchors; empty when
/// their namespace is the default one.
fn prefix_of(xml: &str) -> String {
    let declared = xml
        .find(NAMESPACE)
        .and_then(|at| xml[..at].rfind("xmlns").map(|start| &xml[start + 5..at]))
        .and_then(|between| between.split('=').next());
    match declared.map(str::trim) {
        Some("") => String::new(),
        Some(name) => format!("{}:", name.trim_start_matches(':')),
        None => "xdr:".to_owned(),
    }
}

/// The line of `axis` in the `from` or `to` of `anchor` that `end` names, whose names have
/// `prefix`, and where its digits are.
fn line_of(
    anchor: &str,
    prefix: &str,
    end: &str,
    axis: Axis,
) -> Option<(u32, std::ops::Range<usize>)> {
    let tag = match axis {
        Axis::Rows => format!("{prefix}row"),
        Axis::Columns => format!("{prefix}col"),
    };
    let block = spans(anchor, &format!("{prefix}{end}"))
        .into_iter()
        .next()?;
    let inside = &anchor[block.clone()];
    let element = spans(inside, &tag).into_iter().next()?;
    let start = block.start + element.start + tag.len() + 2;
    let digits = &anchor[start..];
    let length = digits.find('<')?;
    let number = digits[..length].trim().parse().ok()?;
    Some((number, start..start + length))
}

/// The anchor `anchor` after `steps` on `axis`, or `None` when it goes with its lines.
fn adjust_anchor(anchor: &str, prefix: &str, axis: Axis, steps: Steps<'_>) -> Option<String> {
    let tag = &anchor[..anchor.find('>').unwrap_or(anchor.len())];
    let moves = !tag.contains("editAs=\"absolute\"");
    let keeps_size =
        tag.contains("editAs=\"oneCell\"") || tag.starts_with(&format!("<{prefix}oneCellAnchor"));
    let (true, Some((from, from_at))) = (moves, line_of(anchor, prefix, "from", axis)) else {
        return Some(anchor.to_owned());
    };
    let to = line_of(anchor, prefix, "to", axis);
    // An anchor that names no last cell stays: the lines it covers are not known from it.
    if to
        .as_ref()
        .is_some_and(|(to, _)| all_deleted(from, *to, steps))
    {
        return None;
    }
    let new_from = anchored_after(from, steps);
    let mut out = anchor.to_owned();
    // The later of the two first, so that the place of the earlier one holds.
    if let Some((to, to_at)) = to {
        let new_to = if keeps_size {
            new_from.saturating_add(to.saturating_sub(from))
        } else {
            // An end at the very start of a line is the end of the line before, as the oracle
            // keeps it: lines inserted there do not stretch the drawing.
            let offset = match axis {
                Axis::Rows => format!("<{prefix}rowOff>0</{prefix}rowOff>"),
                Axis::Columns => format!("<{prefix}colOff>0</{prefix}colOff>"),
            };
            let block = spans(anchor, &format!("{prefix}to")).into_iter().next();
            let at_start = block.is_some_and(|block| anchor[block].contains(&offset));
            if at_start && to > from {
                anchored_after(to - 1, steps) + 1
            } else {
                anchored_after(to, steps)
            }
        };
        out.replace_range(to_at, &new_to.to_string());
    }
    out.replace_range(from_at, &new_from.to_string());
    Some(out)
}

/// The drawing part `xml` with its anchors after `steps` on `axis`.
fn adjust_drawing(xml: &str, axis: Axis, steps: Steps<'_>) -> String {
    let prefix = prefix_of(xml);
    let mut anchors = spans(xml, &format!("{prefix}twoCellAnchor"));
    anchors.extend(spans(xml, &format!("{prefix}oneCellAnchor")));
    anchors.sort_by_key(|found| std::cmp::Reverse(found.start));
    let mut out = xml.to_owned();
    for found in anchors {
        match adjust_anchor(&xml[found.clone()], &prefix, axis, steps) {
            Some(written) => out.replace_range(found, &written),
            None => out.replace_range(found, ""),
        }
    }
    out
}

/// The names of the drawing parts of the sheet at index `sheet`.
fn drawings_of(workbook: &Workbook, sheet: usize) -> Vec<String> {
    let Some(part) = workbook
        .sheets()
        .nth(sheet)
        .and_then(|view| view.opaque().map(|opaque| opaque.part.as_str()))
    else {
        return Vec::new();
    };
    workbook
        .opaque()
        .map_or_else(Vec::new, |package| related(package, part, "drawing"))
}

/// Whether the sheet at index `sheet` has drawings. Where their anchors go after two deletions
/// is not where they go after the one deletion of the lines of both.
pub(crate) fn has_drawings(workbook: &Workbook, sheet: usize) -> bool {
    !drawings_of(workbook, sheet).is_empty()
}

/// Moves the drawings of the sheet at index `sheet` as the lines `steps` of `axis` move its cells.
pub(crate) fn after_lines_changed(
    workbook: &mut Workbook,
    sheet: usize,
    axis: Axis,
    steps: Steps<'_>,
) {
    let drawings = drawings_of(workbook, sheet);
    let Some(package) = workbook.opaque().filter(|_| !drawings.is_empty()) else {
        return;
    };
    let mut changed: OpaquePackage = package.clone();
    for entry in &mut changed.parts {
        if drawings.contains(&entry.name)
            && let Ok(text) = std::str::from_utf8(&entry.bytes)
        {
            entry.bytes = adjust_drawing(text, axis, steps).into_bytes();
        }
    }
    workbook.set_opaque(changed);
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The rows that an anchor from row 2 to row 6 goes from and to after `steps`.
    fn rows_after(edit_as: &str, steps: Steps<'_>) -> Option<(u32, u32)> {
        let anchor = format!(
            "<xdr:twoCellAnchor{edit_as}><xdr:from><xdr:row>2</xdr:row></xdr:from><xdr:to>\
             <xdr:row>6</xdr:row></xdr:to></xdr:twoCellAnchor>"
        );
        let written = adjust_drawing(&anchor, Axis::Rows, steps);
        let line = |end| line_of(&written, "xdr:", end, Axis::Rows).map(|(line, _)| line);
        Some((line("from")?, line("to")?))
    }

    const ONE_CELL: &str = " editAs=\"oneCell\"";

    #[test]
    fn an_anchor_grows_with_an_insertion_inside_it() {
        assert_eq!(rows_after("", &[(true, 4, 3)]), Some((2, 9)));
    }

    #[test]
    fn an_anchor_that_keeps_its_size_does_not_grow() {
        assert_eq!(rows_after(ONE_CELL, &[(true, 4, 3)]), Some((2, 6)));
    }

    #[test]
    fn an_anchor_that_keeps_its_size_moves_with_its_first_cell() {
        assert_eq!(rows_after(ONE_CELL, &[(true, 0, 3)]), Some((5, 9)));
    }

    #[test]
    fn an_absolute_anchor_stays() {
        let steps = &[(true, 0, 3)];
        assert_eq!(rows_after(" editAs=\"absolute\"", steps), Some((2, 6)));
    }

    #[test]
    fn an_end_of_an_anchor_in_deleted_lines_keeps_its_line() {
        assert_eq!(rows_after("", &[(false, 0, 4)]), Some((2, 2)));
    }

    #[test]
    fn an_anchor_goes_when_all_its_lines_are_deleted() {
        assert_eq!(rows_after("", &[(false, 1, 9)]), None);
    }

    #[test]
    fn an_anchor_without_a_prefix_moves_too() {
        let drawing = format!(
            "<wsDr xmlns=\"{NAMESPACE}\"><twoCellAnchor><from><row>2</row></from><to><row>6</row>\
             </to></twoCellAnchor></wsDr>"
        );
        let written = adjust_drawing(&drawing, Axis::Rows, &[(true, 0, 1)]);
        assert!(
            written.contains("<row>3</row>") && written.contains("<row>7</row>"),
            "{written}"
        );
    }

    #[test]
    fn an_anchor_without_a_last_cell_stays_when_its_first_line_is_deleted() {
        let anchor = "<xdr:oneCellAnchor><xdr:from><xdr:row>2</xdr:row></xdr:from>\
                      </xdr:oneCellAnchor>";
        assert_eq!(adjust_drawing(anchor, Axis::Rows, &[(false, 2, 1)]), anchor);
    }

    #[test]
    fn lines_inserted_where_an_anchor_ends_do_not_stretch_it() {
        let anchor = "<xdr:twoCellAnchor><xdr:from><xdr:row>2</xdr:row></xdr:from><xdr:to>\
                      <xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to></xdr:twoCellAnchor>";
        assert_eq!(adjust_drawing(anchor, Axis::Rows, &[(true, 6, 3)]), anchor);
    }
}
