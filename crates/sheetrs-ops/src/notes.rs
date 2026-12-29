//! The notes (comments) of the cells, which an XLSX package keeps in parts of their own: the part
//! with the texts (`xl/commentsN.xml`, one `<comment ref="B5">` for each) and the legacy drawing that
//! places them (`xl/drawings/vmlDrawingN.vml`, one shape for each, with the row and the column in
//! `<x:Row>`, `<x:Column>` and `<x:Anchor>`). The model carries both parts as they were read, so when
//! rows or columns are inserted or deleted the notes follow their cells here, and a note whose cell is
//! deleted goes with it.

use std::sync::Arc;

use sheetrs_core::{CellNote, CellPos, OpaquePackage, OpaquePart, PackageFormat, Workbook};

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
#[must_use]
pub fn attribute<'t>(tag: &'t str, name: &str) -> Option<(&'t str, std::ops::Range<usize>)> {
    // The attributes are walked one by one, as the value of one may hold the name of another.
    let ends_a_name = |c: char| c.is_ascii_whitespace() || matches!(c, '=' | '/' | '>');
    let mut rest = tag;
    if rest.starts_with('<') {
        rest = &rest[rest.find(|c| c != '/' && ends_a_name(c))?..];
    }
    loop {
        rest = rest.trim_start();
        let (found, after) = rest.split_at(rest.find(ends_a_name)?);
        if found.is_empty() {
            return None;
        }
        let value = after.trim_start().strip_prefix('=')?.trim_start();
        let quote = value.chars().next().filter(|c| matches!(c, '"' | '\''))?;
        let start = tag.len() - value.len() + 1;
        let end = start + tag[start..].find(quote)?;
        if found == name {
            return Some((&tag[start..end], start..end));
        }
        rest = &tag[end + 1..];
    }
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
            // A shape drawn above or left of its cell stays in the sheet.
            for place in [0, 2, 4, 6] {
                values[place] = values[place].max(0);
            }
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
    workbook.move_notes(sheet, &|pos| {
        cell_after(pos.row, pos.col, axis, steps).map(|(row, col)| CellPos { row, col })
    });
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

const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// A note taken from a cell, to be placed at another one.
#[derive(Debug, Clone)]
pub(crate) struct Note {
    /// Its cell, from the first one of the rectangle it was taken with.
    pub(crate) offset: (u32, u32),
    author: String,
    /// What its `<comment>` holds.
    body: String,
    /// The shape that places it and its cell, when the drawing has one.
    shape: Option<(String, (u32, u32))>,
    /// The note as the model holds it, when it was taken from there.
    model: Option<Arc<CellNote>>,
}

impl Note {
    /// The note that the model holds as `note`, written as a package writes one too.
    fn from_model(offset: (u32, u32), note: &Arc<CellNote>) -> Self {
        let text = note.paragraphs.join("\n");
        Self {
            offset,
            author: escaped(&note.author),
            body: format!(
                "<text><t xml:space=\"preserve\">{}</t></text>",
                escaped(&text)
            ),
            shape: None,
            model: Some(Arc::clone(note)),
        }
    }

    /// The note as the model holds it: the text of one that was taken from a package is that of
    /// its runs, without their fonts.
    pub(crate) fn to_model(&self) -> Arc<CellNote> {
        if let Some(note) = &self.model {
            return Arc::clone(note);
        }
        let text: String = spans(&self.body, "t")
            .into_iter()
            .map(|found| unescaped(inner(&self.body[found])))
            .collect();
        Arc::new(CellNote {
            author: unescaped(&self.author),
            paragraphs: text.split('\n').map(str::to_owned).collect(),
            ..CellNote::default()
        })
    }
}

fn escaped(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

/// The characters that the references of XML in `text` stand for.
fn unescaped(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(at) = rest.find('&') {
        out.push_str(&rest[..at]);
        rest = &rest[at..];
        let Some(end) = rest.find(';') else {
            break;
        };
        let name = &rest[1..end];
        let number = |digits: &str, radix| {
            u32::from_str_radix(digits, radix)
                .ok()
                .and_then(char::from_u32)
        };
        let found = match name {
            "amp" => Some('&'),
            "lt" => Some('<'),
            "gt" => Some('>'),
            "quot" => Some('"'),
            "apos" => Some('\''),
            _ => name
                .strip_prefix("#x")
                .and_then(|digits| number(digits, 16))
                .or_else(|| name.strip_prefix('#').and_then(|digits| number(digits, 10))),
        };
        match found {
            Some(character) => out.push(character),
            None => out.push_str(&rest[..=end]),
        }
        rest = &rest[end + 1..];
    }
    out.push_str(rest);
    out
}

/// Whether the notes of `workbook` are in the parts of its package, not in the model.
pub(crate) fn in_package(workbook: &Workbook) -> bool {
    workbook
        .opaque()
        .is_some_and(|package| package.format == PackageFormat::Xlsx)
}

/// The elements of `xml` that start with `<name ` or `<name>`, as their places in it.
#[must_use]
pub fn spans(xml: &str, name: &str) -> Vec<std::ops::Range<usize>> {
    let (open, close) = (format!("<{name}"), format!("</{name}>"));
    let mut found = Vec::new();
    let mut at = 0;
    while let Some(start) = xml[at..].find(&open).map(|found| at + found) {
        let after = start + open.len();
        at = after;
        if !xml[after..].starts_with(|c: char| c.is_ascii_whitespace() || matches!(c, '>' | '/')) {
            continue;
        }
        let Some(tag_end) = xml[after..].find('>').map(|end| after + end) else {
            break;
        };
        let end = if xml[..tag_end].ends_with('/') {
            tag_end + 1
        } else {
            xml[tag_end..]
                .find(&close)
                .map_or(xml.len(), |found| tag_end + found + close.len())
        };
        found.push(start..end);
        at = end;
    }
    found
}

/// What the element `xml` holds between its tags.
fn inner(xml: &str) -> &str {
    let start = xml.find('>').map_or(xml.len(), |end| end + 1);
    let end = xml.rfind("</").filter(|end| *end >= start).unwrap_or(start);
    &xml[start..end]
}

fn part_text(package: &OpaquePackage, name: &str) -> Option<String> {
    let part = package.parts.iter().find(|part| part.name == name)?;
    Some(String::from_utf8_lossy(&part.bytes).into_owned())
}

fn put_part(package: &mut OpaquePackage, name: &str, text: String) {
    match package.parts.iter_mut().find(|part| part.name == name) {
        Some(part) => part.bytes = text.into_bytes(),
        None => package.parts.push(OpaquePart {
            name: name.to_owned(),
            bytes: text.into_bytes(),
        }),
    }
}

fn shape_cell(shape: &str) -> Option<(u32, u32)> {
    if !shape.contains("ObjectType=\"Note\"") {
        return None;
    }
    let number = |name| element(shape, name)?.0.trim().parse::<u32>().ok();
    Some((number("x:Row")?, number("x:Column")?))
}

/// The part of the sheet at index `sheet` in the package of `workbook`.
fn sheet_part(workbook: &Workbook, sheet: usize) -> Option<String> {
    let view = workbook.sheets().nth(sheet)?;
    view.opaque().map(|opaque| opaque.part.clone())
}

/// The notes of the cells from `first` to `last` of the sheet at index `sheet`.
pub(crate) fn taken(
    workbook: &Workbook,
    sheet: usize,
    (first, last): (CellPos, CellPos),
) -> Vec<Note> {
    if !in_package(workbook) {
        let inside = |pos: CellPos| {
            (first.row..=last.row).contains(&pos.row) && (first.col..=last.col).contains(&pos.col)
        };
        return workbook.sheets().nth(sheet).map_or_else(Vec::new, |view| {
            view.notes()
                .filter(|(pos, _)| inside(*pos))
                .map(|(pos, note)| {
                    Note::from_model((pos.row - first.row, pos.col - first.col), note)
                })
                .collect()
        });
    }
    let (Some(package), Some(part)) = (workbook.opaque(), sheet_part(workbook, sheet)) else {
        return Vec::new();
    };
    let mut shapes = std::collections::HashMap::new();
    for drawing in related(package, &part, "vmlDrawing") {
        let Some(text) = part_text(package, &drawing) else {
            continue;
        };
        for found in spans(&text, "v:shape") {
            if let Some(cell) = shape_cell(&text[found.clone()]) {
                shapes.insert(cell, text[found].to_owned());
            }
        }
    }
    let mut notes = Vec::new();
    for comments in related(package, &part, "comments") {
        let Some(text) = part_text(package, &comments) else {
            continue;
        };
        let authors: Vec<&str> = spans(&text, "author")
            .into_iter()
            .map(|found| inner(&text[found]))
            .collect();
        for found in spans(&text, "comment") {
            let element = &text[found];
            let Some((row, col)) = attribute(element, "ref").and_then(|(cell, _)| parse_cell(cell))
            else {
                continue;
            };
            if !(first.row..=last.row).contains(&row) || !(first.col..=last.col).contains(&col) {
                continue;
            }
            let author = attribute(element, "authorId")
                .and_then(|(number, _)| authors.get(number.parse::<usize>().ok()?))
                .copied()
                .unwrap_or_default();
            notes.push(Note {
                offset: (row - first.row, col - first.col),
                author: author.to_owned(),
                body: inner(element).to_owned(),
                shape: shapes
                    .get(&(row, col))
                    .map(|shape| (shape.clone(), (row, col))),
                model: None,
            });
        }
    }
    notes
}

/// Removes the notes of the cells of the sheet at index `sheet` that `gone` names.
pub(crate) fn remove(workbook: &mut Workbook, sheet: usize, gone: &dyn Fn(u32, u32) -> bool) {
    workbook.move_notes(sheet, &|pos| (!gone(pos.row, pos.col)).then_some(pos));
    let (Some(package), Some(part)) = (workbook.opaque(), sheet_part(workbook, sheet)) else {
        return;
    };
    let mut changes = Vec::new();
    for comments in related(package, &part, "comments") {
        let Some(mut text) = part_text(package, &comments) else {
            continue;
        };
        let before = text.len();
        for found in spans(&text, "comment").into_iter().rev() {
            let cell = attribute(&text[found.clone()], "ref").and_then(|(c, _)| parse_cell(c));
            if cell.is_some_and(|(row, col)| gone(row, col)) {
                text.replace_range(found, "");
            }
        }
        if text.len() != before {
            changes.push((comments, text));
        }
    }
    for drawing in related(package, &part, "vmlDrawing") {
        let Some(mut text) = part_text(package, &drawing) else {
            continue;
        };
        let before = text.len();
        for found in spans(&text, "v:shape").into_iter().rev() {
            if shape_cell(&text[found.clone()]).is_some_and(|(row, col)| gone(row, col)) {
                text.replace_range(found, "");
            }
        }
        if text.len() != before {
            changes.push((drawing, text));
        }
    }
    if changes.is_empty() {
        return;
    }
    let mut kept = package.clone();
    for (name, text) in changes {
        put_part(&mut kept, &name, text);
    }
    workbook.set_opaque(kept);
}

/// The first of `<prefix><number><suffix>` that no part of `package` has.
fn free_name(package: &OpaquePackage, prefix: &str, suffix: &str) -> String {
    let taken: std::collections::HashSet<&str> = package
        .parts
        .iter()
        .map(|part| part.name.as_str())
        .collect();
    (1..=taken.len() + 1)
        .map(|number| format!("{prefix}{number}{suffix}"))
        .find(|name| !taken.contains(name.as_str()))
        .unwrap_or_default()
}

/// The target of the relationship `id` of the sheet part `sheet_part`.
fn target_of(package: &OpaquePackage, sheet_part: &str, id: &str) -> Option<String> {
    let (directory, file) = sheet_part.rsplit_once('/').unwrap_or(("", sheet_part));
    let text = part_text(package, &format!("{directory}/_rels/{file}.rels"))?;
    spans(&text, "Relationship")
        .into_iter()
        .map(|found| &text[found])
        .find(|tag| attribute(tag, "Id").is_some_and(|(value, _)| value == id))
        .and_then(|tag| attribute(tag, "Target"))
        .map(|(target, _)| resolve(directory, target))
}

/// Adds to the sheet part `sheet_part` a part at `name` holding `text`, related as `kind`. Gives
/// the identifier of the relationship.
fn add_part(
    package: &mut OpaquePackage,
    sheet_part: &str,
    kind: &str,
    name: &str,
    text: &str,
) -> String {
    let (directory, file) = sheet_part.rsplit_once('/').unwrap_or(("", sheet_part));
    let rels = format!("{directory}/_rels/{file}.rels");
    let mut held = part_text(package, &rels).unwrap_or_else(|| {
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships \
         xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>"
            .to_owned()
    });
    // One more than the relationships has a number that none of them uses.
    let id = (1..=held.matches("Id=\"").count() + 1)
        .map(|number| format!("rId{number}"))
        .find(|id| !held.contains(&format!("Id=\"{id}\"")))
        .unwrap_or_default();
    let element =
        format!("<Relationship Id=\"{id}\" Type=\"{RELATIONSHIPS}/{kind}\" Target=\"/{name}\"/>");
    let close = held.rfind("</Relationships>").unwrap_or(held.len());
    held.insert_str(close, &element);
    put_part(package, &rels, held);
    put_part(package, name, text.to_owned());
    id
}

/// Declares in the content types of `package` the part `comments` and the drawings of notes.
fn declare(package: &mut OpaquePackage, comments: &str) {
    let Some(mut types) = part_text(package, "[Content_Types].xml") else {
        return;
    };
    let mut added = String::new();
    if !types.contains("Extension=\"vml\"") {
        added.push_str(
            "<Default Extension=\"vml\" \
             ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>",
        );
    }
    if !types.contains(&format!("PartName=\"/{comments}\"")) {
        added.extend([
            "<Override PartName=\"/",
            comments,
            "\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.\
             comments+xml\"/>",
        ]);
    }
    if let Some(at) = types.rfind("</Types>") {
        types.insert_str(at, &added);
        put_part(package, "[Content_Types].xml", types);
    }
}

/// The shape of `note` at the cell `(row, col)`, with the number `number` for its identifier; a
/// note with no shape gets a hidden one beside its cell.
fn shape_at(note: &Note, (row, col): (u32, u32), number: usize) -> String {
    let shape = note
        .shape
        .as_ref()
        .and_then(|(shape, (from_row, from_col))| {
            // The shape moves as inserted and deleted lines would move it.
            let steps = |from: u32, to: u32| {
                if to >= from {
                    [(true, 0, to - from)]
                } else {
                    [(false, 0, from - to)]
                }
            };
            let moved = adjust_shape(shape, Axis::Rows, &steps(*from_row, row))?;
            adjust_shape(&moved, Axis::Columns, &steps(*from_col, col))
        });
    let shape = shape.unwrap_or_else(|| {
        format!(
            "<v:shape id=\"_x0000_s0\" type=\"#_x0000_t202\" style=\"position:absolute;\
             visibility:hidden\" fillcolor=\"#ffffe1\"><v:textbox/><x:ClientData \
             ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{}, 15, {}, 2, {}, \
             15, {}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row>\
             <x:Column>{col}</x:Column></x:ClientData></v:shape>",
            col + 1,
            row,
            col + 3,
            row + 3,
        )
    });
    match shape.find(" id=\"").map(|at| at + " id=\"".len()) {
        Some(start) => {
            let end = shape[start..].find('"').map_or(start, |end| start + end);
            format!("{}_x0000_s{number}{}", &shape[..start], &shape[end..])
        }
        None => shape,
    }
}

/// Puts each of `notes` at its cell of the sheet at index `sheet`, whose part is in the package;
/// `drawing` is the identifier by which the sheet names the drawing of its notes, when it has one.
/// Gives the identifier of the relationship to a drawing that the sheet did not have.
pub(crate) fn place(
    workbook: &mut Workbook,
    sheet: usize,
    drawing: Option<&str>,
    notes: &[(&Note, (u32, u32))],
) -> Option<String> {
    if notes.is_empty() {
        return None;
    }
    let part = sheet_part(workbook, sheet)?;
    let mut package = workbook.opaque()?.clone();
    let comments = if let Some(found) = related(&package, &part, "comments").into_iter().next() {
        found
    } else {
        let name = free_name(&package, "xl/comments", ".xml");
        add_part(
            &mut package,
            &part,
            "comments",
            &name,
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<comments \
             xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><authors>\
             </authors><commentList></commentList></comments>",
        );
        name
    };
    declare(&mut package, &comments);
    let mut linked = None;
    let drawing = if let Some(found) = drawing.and_then(|id| target_of(&package, &part, id)) {
        found
    } else {
        let name = free_name(&package, "xl/drawings/vmlDrawing", ".vml");
        linked = Some(add_part(
            &mut package,
            &part,
            "vmlDrawing",
            &name,
            "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" \
             xmlns:o=\"urn:schemas-microsoft-com:office:office\" \
             xmlns:x=\"urn:schemas-microsoft-com:office:excel\" \
             xmlns:w10=\"urn:schemas-microsoft-com:office:word\"><v:shapetype id=\"_x0000_t202\" \
             coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"/></xml>",
        ));
        name
    };
    let mut text = part_text(&package, &comments)?;
    let mut authors: Vec<String> = spans(&text, "author")
        .into_iter()
        .map(|found| inner(&text[found]).to_owned())
        .collect();
    let mut new_authors = String::new();
    let mut new_comments = String::new();
    for (note, (row, col)) in notes {
        let found = authors.iter().position(|author| *author == note.author);
        let number = found.unwrap_or_else(|| {
            new_authors.extend(["<author>", &note.author, "</author>"]);
            authors.push(note.author.clone());
            authors.len() - 1
        });
        new_comments.extend([
            "<comment ref=\"",
            &cell_name(*row, *col),
            "\" authorId=\"",
            &number.to_string(),
            "\">",
            &note.body,
            "</comment>",
        ]);
    }
    for (container, added) in [("authors", new_authors), ("commentList", new_comments)] {
        let empty = format!("<{container}/>");
        text = text.replacen(&empty, &format!("<{container}></{container}>"), 1);
        if let Some(at) = text.find(&format!("</{container}>")) {
            text.insert_str(at, &added);
        }
    }
    put_part(&mut package, &comments, text);
    let mut drawn = part_text(&package, &drawing)?;
    // The identifiers of the shapes of the drawings of a package start at 1025.
    let first = drawn
        .match_indices("_x0000_s")
        .filter_map(|(at, found)| {
            let digits: String = drawn[at + found.len()..]
                .chars()
                .take_while(char::is_ascii_digit)
                .collect();
            digits.parse::<usize>().ok()
        })
        .max()
        .map_or(1025, |highest| highest + 1);
    let shapes: String = notes
        .iter()
        .zip(first..)
        .map(|((note, cell), number)| shape_at(note, *cell, number))
        .collect();
    if let Some(at) = drawn.rfind("</xml>") {
        drawn.insert_str(at, &shapes);
    }
    put_part(&mut package, &drawing, drawn);
    workbook.set_opaque(package);
    linked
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

    #[test]
    fn the_text_of_a_packaged_note_is_that_of_its_runs() {
        let note = Note {
            offset: (0, 0),
            author: "A &amp; B".to_owned(),
            body: "<text><r><rPr><b/></rPr><t>x &lt; </t></r><r><t>&#x41;\ny</t></r></text>"
                .to_owned(),
            shape: None,
            model: None,
        };
        let model = note.to_model();
        assert_eq!(
            (model.author.as_str(), model.paragraphs.clone()),
            ("A & B", vec!["x < A".to_owned(), "y".to_owned()])
        );
    }

    #[test]
    fn an_attribute_is_found_whatever_separates_and_quotes_it() {
        let tag = "<xf\n\tapplyNumberFormat = '1' numFmtId=\"4\">";
        let value = |name| attribute(tag, name).map(|(value, _)| value);
        assert_eq!(
            (value("applyNumberFormat"), value("numFmtId"), value("Id")),
            (Some("1"), Some("4"), None)
        );
    }
}
