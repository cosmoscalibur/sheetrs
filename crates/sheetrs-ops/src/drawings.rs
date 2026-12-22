//! The drawings (charts, pictures, shapes) of an XLSX sheet, which the package keeps in parts of
//! their own, each anchored to the cells it goes from and to. When rows or columns are inserted or
//! deleted the anchors follow as the oracle saves them.

use sheetrs_core::{OpaquePackage, Workbook};

use crate::lines::Axis;
use crate::notes::{Steps, related, spans};

/// Where the line `index` of an anchor is after `steps`. One inside deleted lines keeps its
/// number, as in the oracle.
fn anchored_after(mut index: u32, steps: Steps<'_>) -> u32 {
    for &(inserted, first, count) in steps {
        if inserted && index >= first {
            index += count;
        } else if !inserted && index >= first + count {
            index -= count;
        }
    }
    index
}

/// Whether one of the deletions of `steps` takes every line from `from` to `to`.
fn all_deleted(mut from: u32, mut to: u32, steps: Steps<'_>) -> bool {
    for &(inserted, first, count) in steps {
        if !inserted && from >= first && to < first + count {
            return true;
        }
        let step = [(inserted, first, count)];
        (from, to) = (anchored_after(from, &step), anchored_after(to, &step));
    }
    false
}

/// The line of `axis` in the `<xdr:from>` or `<xdr:to>` called `end` of `anchor`, and where its
/// digits are.
fn line_of(anchor: &str, end: &str, axis: Axis) -> Option<(u32, std::ops::Range<usize>)> {
    let tag = match axis {
        Axis::Rows => "xdr:row",
        Axis::Columns => "xdr:col",
    };
    let block = spans(anchor, end).into_iter().next()?;
    let inside = &anchor[block.clone()];
    let element = spans(inside, tag).into_iter().next()?;
    let start = block.start + element.start + tag.len() + 2;
    let digits = &anchor[start..];
    let length = digits.find('<')?;
    let number = digits[..length].trim().parse().ok()?;
    Some((number, start..start + length))
}

/// The anchor `anchor` after `steps` on `axis`, or `None` when it goes with its lines.
fn adjust_anchor(anchor: &str, axis: Axis, steps: Steps<'_>) -> Option<String> {
    let tag = &anchor[..anchor.find('>').unwrap_or(anchor.len())];
    let moves = !tag.contains("editAs=\"absolute\"");
    let keeps_size = tag.contains("editAs=\"oneCell\"") || tag.starts_with("<xdr:oneCellAnchor");
    let (true, Some((from, from_at))) = (moves, line_of(anchor, "xdr:from", axis)) else {
        return Some(anchor.to_owned());
    };
    let to = line_of(anchor, "xdr:to", axis);
    if all_deleted(from, to.as_ref().map_or(from, |(to, _)| *to), steps) {
        return None;
    }
    let new_from = anchored_after(from, steps);
    let mut out = anchor.to_owned();
    // The later of the two first, so that the place of the earlier one holds.
    if let Some((to, to_at)) = to {
        let new_to = if keeps_size {
            new_from + to.saturating_sub(from)
        } else {
            anchored_after(to, steps)
        };
        out.replace_range(to_at, &new_to.to_string());
    }
    out.replace_range(from_at, &new_from.to_string());
    Some(out)
}

/// The drawing part `xml` with its anchors after `steps` on `axis`.
fn adjust_drawing(xml: &str, axis: Axis, steps: Steps<'_>) -> String {
    let mut anchors = spans(xml, "xdr:twoCellAnchor");
    anchors.extend(spans(xml, "xdr:oneCellAnchor"));
    anchors.sort_by_key(|found| std::cmp::Reverse(found.start));
    let mut out = xml.to_owned();
    for found in anchors {
        match adjust_anchor(&xml[found.clone()], axis, steps) {
            Some(written) => out.replace_range(found, &written),
            None => out.replace_range(found, ""),
        }
    }
    out
}

/// Moves the drawings of the sheet at index `sheet` as the lines `steps` of `axis` move its cells.
pub(crate) fn after_lines_changed(
    workbook: &mut Workbook,
    sheet: usize,
    axis: Axis,
    steps: Steps<'_>,
) {
    let Some(part) = workbook
        .sheets()
        .nth(sheet)
        .and_then(|view| view.opaque().map(|opaque| opaque.part.clone()))
    else {
        return;
    };
    let Some(package) = workbook.opaque() else {
        return;
    };
    let drawings = related(package, &part, "drawing");
    if drawings.is_empty() {
        return;
    }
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
        let line = |end| line_of(&written, end, Axis::Rows).map(|(line, _)| line);
        Some((line("xdr:from")?, line("xdr:to")?))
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
}
