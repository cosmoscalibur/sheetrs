//! The notes (comments) of the cells, which an XLSX package keeps in parts of their own: the part
//! with the texts (`xl/commentsN.xml`, one `<comment ref="B5">` for each) and the legacy drawing that
//! places them (`xl/drawings/vmlDrawingN.vml`, one shape for each, with the row and the column in
//! `<x:Row>`, `<x:Column>` and `<x:Anchor>`). The model carries both parts as they were read, so when
//! rows or columns are inserted or deleted the notes follow their cells here, and a note whose cell is
//! deleted goes with it.

use sheetrs_core::{OpaquePackage, Workbook};

use crate::lines::Axis;

/// A change of the rows or columns of a sheet: inserted (`true`) or deleted (`false`) lines, as how
/// many from which one.
pub(crate) type Steps<'a> = &'a [(bool, u32, u32)];

/// Where the line `index` is after `steps`, or `None` when it was deleted.
fn line_after(mut index: u32, steps: Steps<'_>) -> Option<u32> {
    for &(inserted, first, count) in steps {
        if inserted {
            if index >= first {
                index += count;
            }
        } else if index >= first + count {
            index -= count;
        } else if index >= first {
            return None;
        }
    }
    Some(index)
}

/// Where the cell `(row, column)` is after `steps` on `axis`, or `None` when its line was deleted.
fn cell_after(row: u32, column: u32, axis: Axis, steps: Steps<'_>) -> Option<(u32, u32)> {
    match axis {
        Axis::Rows => line_after(row, steps).map(|row| (row, column)),
        Axis::Columns => line_after(column, steps).map(|column| (row, column)),
    }
}

/// The row and the column, from zero, that an A1 reference of one cell names.
pub(crate) fn parse_cell(text: &str) -> Option<(u32, u32)> {
    let text = text.trim().replace('$', "");
    let letters: String = text.chars().take_while(char::is_ascii_alphabetic).collect();
    let digits = &text[letters.len()..];
    if letters.is_empty() || digits.is_empty() || !digits.bytes().all(|byte| byte.is_ascii_digit())
    {
        return None;
    }
    let column = letters
        .bytes()
        .try_fold(0_u32, |total, byte| {
            total
                .checked_mul(26)?
                .checked_add(u32::from(byte.to_ascii_uppercase() - b'A') + 1)
        })?
        .checked_sub(1)?;
    let row = digits.parse::<u32>().ok()?.checked_sub(1)?;
    Some((row, column))
}

/// The A1 reference of the cell at `row` and `column`, from zero.
pub(crate) fn cell_name(row: u32, column: u32) -> String {
    let mut name = String::new();
    let mut rest = column + 1;
    while rest > 0 {
        let digit = u8::try_from((rest - 1) % 26).unwrap_or(0);
        name.insert(0, char::from(b'A' + digit));
        rest = (rest - 1) / 26;
    }
    format!("{name}{}", row + 1)
}

/// The value of the attribute `name` of the tag that starts at `tag`, and where its value is.
pub(crate) fn attribute<'t>(tag: &'t str, name: &str) -> Option<(&'t str, std::ops::Range<usize>)> {
    let needle = format!(" {name}=\"");
    let start = tag.find(&needle)? + needle.len();
    let end = start + tag[start..].find('"')?;
    Some((&tag[start..end], start..end))
}

/// The part with the texts of the notes, with the notes of `steps` moved and the ones whose cell is
/// deleted removed.
fn adjust_comments(xml: &str, axis: Axis, steps: Steps<'_>) -> String {
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(at) = rest.find("<comment ") {
        out.push_str(&rest[..at]);
        let from = &rest[at..];
        let Some(tag_end) = from.find('>') else {
            out.push_str(from);
            return out;
        };
        let tag = &from[..=tag_end];
        // A comment ends with its closing tag, or with the end of the tag when it is empty.
        let element_end = if tag.ends_with("/>") {
            tag_end + 1
        } else {
            from.find("</comment>")
                .map_or(from.len(), |close| close + "</comment>".len())
        };
        let moved = attribute(tag, "ref")
            .and_then(|(text, _)| parse_cell(text))
            .map(|(row, column)| cell_after(row, column, axis, steps));
        match moved {
            Some(None) => {}
            Some(Some((row, column))) => {
                let (_, range) = attribute(tag, "ref").unwrap_or(("", 0..0));
                out.push_str(&tag[..range.start]);
                out.push_str(&cell_name(row, column));
                out.push_str(&tag[range.end..]);
                out.push_str(&from[tag.len()..element_end]);
            }
            None => out.push_str(&from[..element_end]),
        }
        rest = &from[element_end..];
    }
    out.push_str(rest);
    out
}

/// The text between `<name>` and `</name>` in `shape`, and where it is.
fn element<'t>(shape: &'t str, name: &str) -> Option<(&'t str, std::ops::Range<usize>)> {
    let open = format!("<{name}>");
    let start = shape.find(&open)? + open.len();
    let end = start + shape[start..].find(&format!("</{name}>"))?;
    Some((&shape[start..end], start..end))
}

/// The shape of a note, with its row, column and anchor moved by `steps`, or `None` when its cell
/// is deleted. A shape that is not a note is given back as it is.
fn adjust_shape(shape: &str, axis: Axis, steps: Steps<'_>) -> Option<String> {
    if !shape.contains("ObjectType=\"Note\"") {
        return Some(shape.to_owned());
    }
    let row = element(shape, "x:Row").and_then(|(text, _)| text.trim().parse::<u32>().ok());
    let column = element(shape, "x:Column").and_then(|(text, _)| text.trim().parse::<u32>().ok());
    let (Some(row), Some(column)) = (row, column) else {
        return Some(shape.to_owned());
    };
    let (new_row, new_column) = cell_after(row, column, axis, steps)?;
    let mut text = shape.to_owned();
    // The later elements first, so that the places of the earlier ones hold.
    let mut edits: Vec<(std::ops::Range<usize>, String)> = Vec::new();
    for (name, new) in [("x:Row", new_row), ("x:Column", new_column)] {
        if let Some((_, range)) = element(shape, name) {
            edits.push((range, new.to_string()));
        }
    }
    if let Some((anchor, range)) = element(shape, "x:Anchor") {
        let mut values: Vec<i64> = anchor
            .split(',')
            .filter_map(|part| part.trim().parse().ok())
            .collect();
        if values.len() == 8 {
            let (rows, columns) = (
                i64::from(new_row) - i64::from(row),
                i64::from(new_column) - i64::from(column),
            );
            values[0] += columns;
            values[4] += columns;
            values[2] += rows;
            values[6] += rows;
            let joined: Vec<String> = values.iter().map(i64::to_string).collect();
            edits.push((range, joined.join(", ")));
        }
    }
    edits.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
    for (range, value) in edits {
        text.replace_range(range, &value);
    }
    Some(text)
}

/// The legacy drawing, with the shapes of the notes moved and the ones whose cell is deleted removed.
fn adjust_drawing(xml: &str, axis: Axis, steps: Steps<'_>) -> String {
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(at) = rest.find("<v:shape ") {
        out.push_str(&rest[..at]);
        let from = &rest[at..];
        let end = from
            .find("</v:shape>")
            .map_or(from.len(), |close| close + "</v:shape>".len());
        if let Some(shape) = adjust_shape(&from[..end], axis, steps) {
            out.push_str(&shape);
        }
        rest = &from[end..];
    }
    out.push_str(rest);
    out
}

/// The parts that the sheet whose part is `sheet_part` relates to as `kind` (`comments` or
/// `vmlDrawing`), as paths in the package.
pub(crate) fn related(package: &OpaquePackage, sheet_part: &str, kind: &str) -> Vec<String> {
    let (directory, file) = sheet_part.rsplit_once('/').unwrap_or(("", sheet_part));
    let rels = format!("{directory}/_rels/{file}.rels");
    let Some(part) = package.parts.iter().find(|part| part.name == rels) else {
        return Vec::new();
    };
    let text = String::from_utf8_lossy(&part.bytes);
    let suffix = format!("/{kind}");
    let mut found = Vec::new();
    let mut rest = text.as_ref();
    while let Some(at) = rest.find("<Relationship ") {
        let from = &rest[at..];
        let end = from.find('>').map_or(from.len(), |end| end + 1);
        let tag = &from[..end];
        let is_kind = attribute(tag, "Type").is_some_and(|(value, _)| value.ends_with(&suffix));
        if let (true, Some((target, _))) = (is_kind, attribute(tag, "Target")) {
            found.push(resolve(directory, target));
        }
        rest = &from[end..];
    }
    found
}

/// The path in the package of `target`, a relationship target that is relative to `directory`.
pub(crate) fn resolve(directory: &str, target: &str) -> String {
    if let Some(absolute) = target.strip_prefix('/') {
        return absolute.to_owned();
    }
    let mut parts: Vec<&str> = directory
        .split('/')
        .filter(|part| !part.is_empty())
        .collect();
    for step in target.split('/') {
        match step {
            ".." => {
                parts.pop();
            }
            "." | "" => {}
            other => parts.push(other),
        }
    }
    parts.join("/")
}

/// Moves the notes of the sheet at index `sheet` as the lines `steps` of `axis` move its cells.
pub(crate) fn after_lines_changed(
    workbook: &mut Workbook,
    sheet: usize,
    axis: Axis,
    steps: Steps<'_>,
) {
    let Some(package) = workbook.opaque() else {
        return;
    };
    let Some(part) = workbook
        .sheets()
        .nth(sheet)
        .and_then(|view| view.opaque().map(|opaque| opaque.part.clone()))
    else {
        return;
    };
    let comments = related(package, &part, "comments");
    let drawings = related(package, &part, "vmlDrawing");
    if comments.is_empty() && drawings.is_empty() {
        return;
    }
    let mut changed = package.clone();
    for entry in &mut changed.parts {
        let adjust: fn(&str, Axis, Steps<'_>) -> String = if comments.contains(&entry.name) {
            adjust_comments
        } else if drawings.contains(&entry.name) {
            adjust_drawing
        } else {
            continue;
        };
        let text = String::from_utf8_lossy(&entry.bytes).into_owned();
        entry.bytes = adjust(&text, axis, steps).into_bytes();
    }
    workbook.set_opaque(changed);
}

#[cfg(test)]
mod tests {
    use super::*;

    const COMMENTS: &str = r#"<comments><commentList><comment ref="A1" authorId="0"><text><t>one</t></text></comment><comment ref="B2" authorId="0"><text><t>two</t></text></comment><comment ref="C3" authorId="0"><text><t>three</t></text></comment></commentList></comments>"#;

    fn refs(xml: &str) -> Vec<String> {
        xml.split("ref=\"")
            .skip(1)
            .filter_map(|part| part.split('"').next().map(str::to_owned))
            .collect()
    }

    #[test]
    fn the_note_of_a_deleted_row_goes() {
        assert_eq!(
            refs(&adjust_comments(COMMENTS, Axis::Rows, &[(false, 1, 1)])),
            ["A1", "C2"]
        );
    }

    #[test]
    fn the_notes_move_down_with_an_insertion_of_rows() {
        assert_eq!(
            refs(&adjust_comments(COMMENTS, Axis::Rows, &[(true, 0, 2)])),
            ["A3", "B4", "C5"]
        );
    }

    #[test]
    fn the_notes_of_deleted_columns_go() {
        assert_eq!(
            refs(&adjust_comments(COMMENTS, Axis::Columns, &[(false, 0, 2)])),
            ["A3"]
        );
    }

    #[test]
    fn the_notes_move_right_with_an_insertion_of_a_column() {
        assert_eq!(
            refs(&adjust_comments(COMMENTS, Axis::Columns, &[(true, 2, 1)])),
            ["A1", "B2", "D3"]
        );
    }

    #[test]
    fn a_shape_of_a_note_moves_its_row_and_column() {
        let shape = "<v:shape id=\"s\"><x:ClientData ObjectType=\"Note\"><x:Anchor>2, 15, 3, 2, 4, 15, 7, 4</x:Anchor><x:Row>4</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>";
        let moved = adjust_shape(shape, Axis::Rows, &[(true, 0, 2)]).unwrap_or_default();
        assert!(moved.contains("<x:Row>6</x:Row>") && moved.contains("<x:Column>1</x:Column>"));
    }

    #[test]
    fn the_anchor_of_a_shape_of_a_note_moves() {
        let shape = "<v:shape id=\"s\"><x:ClientData ObjectType=\"Note\"><x:Anchor>2, 15, 3, 2, 4, 15, 7, 4</x:Anchor><x:Row>4</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>";
        let moved = adjust_shape(shape, Axis::Rows, &[(true, 0, 2)]).unwrap_or_default();
        assert!(moved.contains("<x:Anchor>2, 15, 5, 2, 4, 15, 9, 4</x:Anchor>"));
    }

    #[test]
    fn a_shape_of_a_note_whose_row_is_deleted_goes() {
        let shape = "<v:shape id=\"s\"><x:ClientData ObjectType=\"Note\"><x:Anchor>2, 15, 3, 2, 4, 15, 7, 4</x:Anchor><x:Row>4</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>";
        assert_eq!(adjust_shape(shape, Axis::Rows, &[(false, 4, 1)]), None);
    }

    #[test]
    fn relationship_targets_are_resolved_from_the_part() {
        assert_eq!(
            resolve("xl/worksheets", "../comments1.xml"),
            "xl/comments1.xml"
        );
        assert_eq!(
            resolve("xl/worksheets", "/xl/comments1.xml"),
            "xl/comments1.xml"
        );
    }
}
