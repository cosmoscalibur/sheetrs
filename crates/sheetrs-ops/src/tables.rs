//! The tables of an XLSX sheet, which the package keeps in parts of their own
//! (`xl/tables/tableN.xml`: the range of the table, of its filter and its columns). The model carries
//! them as they were read, so when rows or columns are inserted or deleted the tables follow their
//! cells here, as the oracle has them when it saves: a table grows or shrinks with the lines inside
//! it and moves with those before it, its columns follow the columns of the sheet, and a table left
//! with no row under its header, or with no column, goes with its relationship, its content type
//! and its entry in the sheet. A table part that the scanner does not read stays as it is.

use sheetrs_core::markup::attribute;
use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS, OpaquePackage, Workbook};

use crate::Error;
use crate::lines::Axis;
use crate::notes::{Steps, related};

/// What a table part becomes after a change of the lines.
#[derive(Debug, PartialEq, Eq)]
pub(crate) enum Table {
    /// The part, written again or as it was.
    Kept(String),
    /// Nothing of the table is left.
    Dropped,
}

/// Moves the lines from `low` to `high` of an axis of `limit` lines by `steps`; `None` when all of
/// them were deleted. A deletion takes the lines it covers out and moves the ones after it; an
/// insertion inside the span grows it, one at its first line or before moves it, and one after it
/// changes nothing. A span pushed past the last line of the sheet ends there.
fn move_span(mut low: u32, mut high: u32, limit: u32, steps: Steps<'_>) -> Option<(u32, u32)> {
    let last = limit - 1;
    for &(inserted, first, count) in steps {
        if inserted {
            if first <= low {
                low = low.saturating_add(count).min(last);
                high = high.saturating_add(count).min(last);
            } else if first <= high {
                high = high.saturating_add(count).min(last);
            }
        } else {
            let end = first.saturating_add(count);
            if high < first {
                continue;
            }
            if low >= end {
                low -= count;
                high -= count;
                continue;
            }
            if low >= first && high < end {
                return None;
            }
            let new_high = if high >= end { high - count } else { first - 1 };
            low = low.min(first);
            high = new_high;
        }
    }
    Some((low, high))
}

/// The four corners of an A1 range, from zero: first column, first row, last column, last row.
fn parse_range(text: &str) -> Option<(u32, u32, u32, u32)> {
    let (from, to) = text.split_once(':').unwrap_or((text, text));
    let (row1, col1) = crate::notes::parse_cell(from)?;
    let (row2, col2) = crate::notes::parse_cell(to)?;
    Some((
        col1.min(col2),
        row1.min(row2),
        col1.max(col2),
        row1.max(row2),
    ))
}

fn write_range(cols: (u32, u32), rows: (u32, u32)) -> String {
    format!(
        "{}:{}",
        crate::notes::cell_name(rows.0, cols.0),
        crate::notes::cell_name(rows.1, cols.1)
    )
}

/// Moves the range of `corners` (as [`parse_range`] gives them) by `steps` on `axis` and writes it;
/// `None` when nothing of it is left.
fn move_range(corners: (u32, u32, u32, u32), axis: Axis, steps: Steps<'_>) -> Option<String> {
    let (col1, row1, col2, row2) = corners;
    match axis {
        Axis::Rows => {
            move_span(row1, row2, MAX_ROWS, steps).map(|rows| write_range((col1, col2), rows))
        }
        Axis::Columns => {
            move_span(col1, col2, MAX_COLS, steps).map(|cols| write_range(cols, (row1, row2)))
        }
    }
}

/// Writes `value` as the attribute `name` of `tag`.
fn set_attribute(tag: &str, name: &str, value: &str) -> String {
    match attribute(tag, name) {
        Some((_, range)) => {
            // The value is escaped for double quotes; the attribute keeps its own.
            let value = if tag[..range.start].ends_with('\'') {
                value.replace('\'', "&apos;")
            } else {
                value.to_owned()
            };
            format!("{}{value}{}", &tag[..range.start], &tag[range.end..])
        }
        None => tag.to_owned(),
    }
}

/// Finds the columns of the table `xml` as their elements, and where the list of them is.
fn find_columns(xml: &str) -> Option<(Vec<String>, std::ops::Range<usize>)> {
    let start = xml.find("<tableColumns")?;
    let close = "</tableColumns>";
    let end = start + xml[start..].find(close)?;
    let open_end = start + xml[start..].find('>')? + 1;
    let mut found = Vec::new();
    let mut rest = &xml[open_end..end];
    while let Some(at) = rest.find("<tableColumn") {
        let from = &rest[at..];
        let tag_end = from.find('>')? + 1;
        let element_end = if from[..tag_end].ends_with("/>") {
            tag_end
        } else {
            from.find("</tableColumn>")? + "</tableColumn>".len()
        };
        found.push(from[..element_end].to_owned());
        rest = &from[element_end..];
    }
    Some((found, start..end + close.len()))
}

/// Moves the columns `list` of a table whose first column is `low` by `steps` on the columns of
/// the sheet: a deleted column goes, and an inserted one inside the table is a new column named
/// `Column` and its place, or the next number that no other column of the table has.
fn move_columns(mut list: Vec<String>, low: u32, steps: Steps<'_>) -> Option<Vec<String>> {
    let mut low = usize::try_from(low).ok()?;
    for &(inserted, first, count) in steps {
        let (first, count) = (usize::try_from(first).ok()?, usize::try_from(count).ok()?);
        let high = (low + list.len()).checked_sub(1)?;
        if inserted {
            if first <= low {
                low += count;
            } else if first <= high {
                for place in first - low..first - low + count {
                    let taken = |name: &str| {
                        list.iter()
                            .any(|column| column.contains(&format!(" name=\"{name}\"")))
                    };
                    let name = (place + 1..=place + 1 + list.len())
                        .map(|number| format!("Column{number}"))
                        .find(|name| !taken(name))?;
                    list.insert(place, format!("<tableColumn id=\"0\" name=\"{name}\"/>"));
                }
            }
        } else {
            let end = first + count;
            let (from, to) = (first.max(low), (end - 1).min(high));
            if from <= to {
                list.drain(from - low..=to - low);
            }
            if low >= end {
                low -= count;
            } else if low > first {
                low = first;
            }
        }
    }
    Some(list)
}

/// The part of a table after `steps` on `axis`.
pub(crate) fn adjust_table(xml: &str, axis: Axis, steps: Steps<'_>) -> Table {
    let read = (|| {
        let open = xml.find("<table ")?;
        let tag_end = open + xml[open..].find('>')? + 1;
        let tag = &xml[open..tag_end];
        let (reference, _) = attribute(tag, "ref")?;
        Some((open, tag_end, tag, parse_range(reference)?))
    })();
    let Some((open, tag_end, tag, corners)) = read else {
        return Table::Kept(xml.to_owned());
    };
    let Some(moved) = move_range(corners, axis, steps) else {
        return Table::Dropped;
    };
    let Some((_, new_row1, _, new_row2)) = parse_range(&moved) else {
        return Table::Kept(xml.to_owned());
    };
    let count = |name: &str, default: u32| {
        attribute(tag, name)
            .and_then(|(value, _)| value.parse::<u32>().ok())
            .unwrap_or(default)
    };
    if new_row2 - new_row1 < count("headerRowCount", 1) + count("totalsRowCount", 0) {
        return Table::Dropped;
    }
    let mut out = format!(
        "{}{}{}",
        &xml[..open],
        set_attribute(tag, "ref", &moved),
        &xml[tag_end..]
    );
    if axis == Axis::Columns
        && let Some((list, range)) = find_columns(&out)
    {
        let Some(kept) = move_columns(list, corners.0, steps) else {
            return Table::Kept(xml.to_owned());
        };
        if kept.is_empty() {
            return Table::Dropped;
        }
        let renumbered: Vec<String> = kept
            .iter()
            .enumerate()
            .map(|(index, element)| {
                let end = element.find('>').unwrap_or(element.len());
                let tag = set_attribute(&element[..end], "id", &(index + 1).to_string());
                format!("{tag}{}", &element[end..])
            })
            .collect();
        let list_tag_end = out[range.start..].find('>').map_or(0, |at| at + 1);
        let list_tag = set_attribute(
            &out[range.start..range.start + list_tag_end],
            "count",
            &kept.len().to_string(),
        );
        out = format!(
            "{}{list_tag}{}</tableColumns>{}",
            &out[..range.start],
            renumbered.concat(),
            &out[range.end..]
        );
    }
    if axis == Axis::Columns {
        let new_low = attribute_of_table(&out).map_or(corners.0, |moved| moved.0);
        out = move_filter_columns(&out, corners.0, new_low, steps);
    }
    out = move_sort_conditions(&out, axis, steps);
    for element in ["<autoFilter ", "<sortState "] {
        let Some(at) = out.find(element) else {
            continue;
        };
        let end = at + out[at..].find('>').map_or(0, |end| end + 1);
        let tag = &out[at..end];
        if let Some(filtered) = attribute(tag, "ref")
            .and_then(|(value, _)| parse_range(value))
            .and_then(|corners| move_range(corners, axis, steps))
        {
            let rewritten = set_attribute(tag, "ref", &filtered);
            out.replace_range(at..end, &rewritten);
        }
    }
    Table::Kept(out)
}

/// Moves the tables of the sheet `from` that the cells from `first` to `last` hold whole, which a
/// cut pasted at `corner` of the sheet `to` moves, as the oracle does; a table that the cut takes a
/// part of stays. A table that a package keeps in a part stays in its sheet: it moves only within
/// it.
pub(crate) fn move_with_cut(
    workbook: &mut Workbook,
    (from, (first, last)): (usize, (CellPos, CellPos)),
    (to, corner): (usize, CellPos),
) {
    let Some(view) = workbook.sheets().nth(from) else {
        return;
    };
    let framed = view
        .opaque()
        .map(|opaque| opaque.part.clone())
        .filter(|part| {
            workbook
                .opaque()
                .is_some_and(|package| !related(package, part, "table").is_empty())
        });
    // A part that cannot be written again keeps its table where it is.
    let unreadable = framed.as_ref().is_some_and(|sheet_part| {
        workbook.opaque().is_some_and(|package| {
            let tables = related(package, sheet_part, "table");
            package.parts.iter().any(|part| {
                tables.contains(&part.name)
                    && !String::from_utf8_lossy(&part.bytes).contains("<table ")
            })
        })
    });
    if unreadable || (framed.is_some() && from != to) {
        return;
    }
    let held = |pos: CellPos| {
        (first.row..=last.row).contains(&pos.row) && (first.col..=last.col).contains(&pos.col)
    };
    let moved = |pos: CellPos| CellPos {
        row: (pos.row - first.row + corner.row).min(MAX_ROWS - 1),
        col: (pos.col - first.col + corner.col).min(MAX_COLS - 1),
    };
    let taken: Vec<(String, (CellPos, CellPos))> = view
        .named_tables()
        .iter()
        .filter(|table| held(table.area.0) && held(table.area.1))
        .map(|table| {
            (
                table.name.clone(),
                (moved(table.area.0), moved(table.area.1)),
            )
        })
        .collect();
    if taken.is_empty() {
        return;
    }
    for (name, area) in &taken {
        if let Some(mut table) = workbook.take_table(from, name) {
            table.area = *area;
            workbook.add_table(to, table);
        }
    }
    if let Some(part) = framed {
        move_parts(workbook, &part, &taken);
    }
    workbook.mark_formulas_stale();
}

/// Writes the new ranges of the tables of `moved`, by name, in the table parts of the sheet whose
/// part is `sheet_part`.
fn move_parts(workbook: &mut Workbook, sheet_part: &str, moved: &[(String, (CellPos, CellPos))]) {
    let Some(package) = workbook.opaque() else {
        return;
    };
    let tables = related(package, sheet_part, "table");
    let mut changed = package.clone();
    for entry in &mut changed.parts {
        if !tables.contains(&entry.name) {
            continue;
        }
        let text = String::from_utf8_lossy(&entry.bytes).into_owned();
        let Some(open) = text.find("<table ") else {
            continue;
        };
        let tag = &text[open..open + text[open..].find('>').unwrap_or(0)];
        let name = attribute(tag, "displayName").or_else(|| attribute(tag, "name"));
        let found = name.and_then(|(name, _)| moved.iter().find(|(other, _)| other == name));
        let (Some((_, area)), Some(corners)) = (found, attribute_of_table(&text)) else {
            continue;
        };
        let rows = i64::from(area.0.row) - i64::from(corners.1);
        let columns = i64::from(area.0.col) - i64::from(corners.0);
        entry.bytes = shifted_ranges(&text, rows, columns).into_bytes();
    }
    workbook.set_opaque(changed);
}

/// Escapes `name` for the value of an attribute.
fn escape_attribute(name: &str) -> String {
    crate::frame::xml_escape(name)
        .replace('"', "&quot;")
        // Written raw, these are read back as spaces.
        .replace('\t', "&#9;")
        .replace('\n', "&#10;")
        .replace('\r', "&#13;")
}

/// Writes `names` as the names of the columns of the table called `table` in its part, when the
/// sheet at index `sheet` has it in one.
pub(crate) fn name_columns(workbook: &mut Workbook, sheet: usize, table: &str, names: &[String]) {
    let Some(sheet_part) = workbook
        .sheets()
        .nth(sheet)
        .and_then(|view| view.opaque().map(|opaque| opaque.part.clone()))
    else {
        return;
    };
    let Some(package) = workbook.opaque() else {
        return;
    };
    let parts = related(package, &sheet_part, "table");
    let mut changed = package.clone();
    for entry in &mut changed.parts {
        if !parts.contains(&entry.name) {
            continue;
        }
        let text = String::from_utf8_lossy(&entry.bytes).into_owned();
        let Some(open) = text.find("<table ") else {
            continue;
        };
        let tag = &text[open..open + text[open..].find('>').unwrap_or(0)];
        let found = attribute(tag, "displayName").or_else(|| attribute(tag, "name"));
        if found.is_none_or(|(found, _)| found != table) {
            continue;
        }
        let Some((list, range)) = find_columns(&text) else {
            continue;
        };
        let mut columns = String::new();
        for (element, name) in list.iter().zip(names) {
            let end = element.find('>').unwrap_or(element.len());
            columns += &set_attribute(&element[..end], "name", &escape_attribute(name));
            columns += &element[end..];
        }
        let list_tag = text[range.start..].find('>').map_or(0, |at| at + 1);
        entry.bytes = format!(
            "{}{columns}</tableColumns>{}",
            &text[..range.start + list_tag],
            &text[range.end..]
        )
        .into_bytes();
    }
    workbook.set_opaque(changed);
}

/// The table part `xml` with every `ref` of it `rows` down and `columns` to the right.
fn shifted_ranges(xml: &str, rows: i64, columns: i64) -> String {
    let at =
        |index: u32, by: i64| u32::try_from((i64::from(index) + by).max(0)).unwrap_or(u32::MAX);
    let mut out = xml.to_owned();
    for element in ["<table ", "<autoFilter ", "<sortState ", "<sortCondition "] {
        let mut from = 0;
        while let Some(start) = out[from..].find(element).map(|found| from + found) {
            let end = start + out[start..].find('>').map_or(0, |found| found + 1);
            let tag = &out[start..end];
            if let Some((column, row, last_column, last_row)) =
                attribute(tag, "ref").and_then(|(value, _)| parse_range(value))
            {
                let range = write_range(
                    (at(column, columns), at(last_column, columns)),
                    (at(row, rows), at(last_row, rows)),
                );
                let tag = set_attribute(tag, "ref", &range);
                out.replace_range(start..end, &tag);
            }
            from = start + element.len();
        }
    }
    out
}

/// The elements of `xml` called `name`, each as its place in it.
fn elements(xml: &str, name: &str) -> Vec<std::ops::Range<usize>> {
    let (open, close) = (format!("<{name}"), format!("</{name}>"));
    let mut found = Vec::new();
    let mut at = 0;
    while let Some(start) = xml[at..].find(&open).map(|found| at + found) {
        let Some(tag_end) = xml[start..].find('>').map(|end| start + end + 1) else {
            break;
        };
        // The name ends here: `filterColumns` is not `filterColumn`.
        if !xml[start + open.len()..].starts_with(char::is_whitespace) {
            at = tag_end;
            continue;
        }
        let end = if xml[..tag_end].ends_with("/>") {
            tag_end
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

/// The filters in `xml` of a sheet that the office writes after its lines change: none with a
/// dynamic condition, and, where the `buttons` do not stay hidden, none that only hides one and no
/// hidden button in the others.
pub(crate) fn filters_the_office_writes(xml: &str, buttons: bool) -> String {
    let mut out = xml.to_owned();
    for found in elements(xml, "filterColumn").into_iter().rev() {
        let element = &xml[found.clone()];
        let has_condition = [
            "<filters",
            "<customFilters",
            "<top10",
            "<colorFilter",
            "<iconFilter",
        ]
        .iter()
        .any(|criteria| element.contains(criteria));
        if element.contains("<dynamicFilter") || (!buttons && !has_condition) {
            out.replace_range(found, "");
        } else if !buttons {
            let mut written = element.to_owned();
            for name in [" hiddenButton=", " showButton="] {
                if let Some(at) = written.find(name)
                    && let Some(quote) = written[at + name.len()..].chars().next()
                    && let Some(end) = written[at + name.len() + 1..].find(quote)
                {
                    written.replace_range(at..at + name.len() + end + 2, "");
                }
            }
            out.replace_range(found, &written);
        }
    }
    out
}

/// The filters in `xml` of an automatic filter whose first column was `low` and is `new_low` once
/// `steps` move the columns, numbered from it. The one of a deleted column goes, and with its
/// conditions those of the columns that follow it, as the office drops them.
pub(crate) fn move_filter_columns(xml: &str, low: u32, new_low: u32, steps: Steps<'_>) -> String {
    let mut dropped = false;
    let changes: Vec<_> = elements(xml, "filterColumn")
        .into_iter()
        .filter_map(|found| {
            let element = &xml[found.clone()];
            // Only these hold a condition; one may say no more than how its button is shown.
            let has_condition = ["<filters", "<customFilters", "<top10"]
                .iter()
                .any(|criteria| element.contains(criteria));
            if dropped && has_condition {
                return Some((found, String::new()));
            }
            let column = attribute(element, "colId")
                .and_then(|(value, _)| value.parse::<u32>().ok())
                .and_then(|number| low.checked_add(number))?;
            let written = if let Some((moved, _)) = move_span(column, column, MAX_COLS, steps) {
                let number = moved.saturating_sub(new_low).to_string();
                set_attribute(element, "colId", &number)
            } else {
                dropped |= has_condition;
                String::new()
            };
            Some((found, written))
        })
        .collect();
    let mut out = xml.to_owned();
    for (found, written) in changes.into_iter().rev() {
        out.replace_range(found, &written);
    }
    out
}

/// The corners of the range of the table `xml`.
fn attribute_of_table(xml: &str) -> Option<(u32, u32, u32, u32)> {
    let open = xml.find("<table ")?;
    let tag_end = open + xml[open..].find('>')?;
    parse_range(attribute(&xml[open..tag_end], "ref")?.0)
}

/// The conditions of the sort of the table `xml` over the lines that `steps` on `axis` leave them;
/// the one whose lines are all deleted goes.
fn move_sort_conditions(xml: &str, axis: Axis, steps: Steps<'_>) -> String {
    let mut out = xml.to_owned();
    for found in elements(xml, "sortCondition").into_iter().rev() {
        let element = &xml[found.clone()];
        let Some(corners) = attribute(element, "ref").and_then(|(value, _)| parse_range(value))
        else {
            continue;
        };
        match move_range(corners, axis, steps) {
            Some(moved) => out.replace_range(found, &set_attribute(element, "ref", &moved)),
            None => out.replace_range(found, ""),
        }
    }
    out
}

/// Removes from `xml` the elements that `remove` picks among those that start with `start`, each up
/// to the end of its tag (they have no content).
fn remove_tags(xml: &str, start: &str, mut remove: impl FnMut(&str) -> bool) -> String {
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(at) = rest.find(start) {
        let from = &rest[at..];
        let end = from.find('>').map_or(from.len(), |end| end + 1);
        out.push_str(&rest[..at]);
        if !remove(&from[..end]) {
            out.push_str(&from[..end]);
        }
        rest = &from[end..];
    }
    out.push_str(rest);
    out
}

/// Takes the table at `table` out of `package`: the part, its own relationships, its content type
/// and its relationship in the relationships of the sheet at `sheet_part`, whose id the sheet
/// names; that id is returned.
fn drop_table(package: &mut OpaquePackage, sheet_part: &str, table: &str) -> Option<String> {
    let (directory, file) = sheet_part.rsplit_once('/').unwrap_or(("", sheet_part));
    let rels = format!("{directory}/_rels/{file}.rels");
    let mut id = None;
    for part in &mut package.parts {
        if part.name == rels {
            let text = String::from_utf8_lossy(&part.bytes).into_owned();
            let kept = remove_tags(&text, "<Relationship ", |tag| {
                let names_it = attribute(tag, "Target")
                    .is_some_and(|(target, _)| crate::notes::resolve(directory, target) == table);
                if names_it {
                    id = attribute(tag, "Id").map(|(value, _)| value.to_owned());
                }
                names_it
            });
            part.bytes = kept.into_bytes();
        } else if part.name == "[Content_Types].xml" {
            let text = String::from_utf8_lossy(&part.bytes).into_owned();
            let name = format!("\"/{table}\"");
            part.bytes = remove_tags(&text, "<Override ", |tag| tag.contains(&name)).into_bytes();
        }
    }
    let (table_directory, table_file) = table.rsplit_once('/').unwrap_or(("", table));
    let table_rels = format!("{table_directory}/_rels/{table_file}.rels");
    package
        .parts
        .retain(|part| part.name != table && part.name != table_rels);
    id
}

/// Removes from the tail of a sheet its entries for the tables of `ids`: a list left empty goes.
fn remove_table_parts(tail: &str, ids: &[String]) -> String {
    let kept = remove_tags(tail, "<tablePart ", |tag| {
        attribute(tag, "r:id").is_some_and(|(value, _)| ids.iter().any(|id| id == value))
    });
    let Some(start) = kept.find("<tableParts") else {
        return kept;
    };
    let close = "</tableParts>";
    let Some(end) = kept[start..]
        .find(close)
        .map(|end| start + end + close.len())
    else {
        return kept;
    };
    let left = kept[start..end].matches("<tablePart ").count();
    if left == 0 {
        return format!("{}{}", &kept[..start], &kept[end..]);
    }
    let tag_end = kept[start..].find('>').map_or(start, |at| start + at + 1);
    format!(
        "{}{}{}",
        &kept[..start],
        set_attribute(&kept[start..tag_end], "count", &left.to_string()),
        &kept[tag_end..]
    )
}

/// Moves the tables of the sheet at index `sheet` as the lines `steps` on `axis` move its cells.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when there is no sheet at `sheet`.
pub(crate) fn after_lines_changed(
    workbook: &mut Workbook,
    sheet: usize,
    axis: Axis,
    steps: Steps<'_>,
) -> Result<(), Error> {
    let Some(package) = workbook.opaque() else {
        return Ok(());
    };
    let Some(part) = workbook
        .sheets()
        .nth(sheet)
        .and_then(|view| view.opaque().map(|opaque| opaque.part.clone()))
    else {
        return Ok(());
    };
    let tables = related(package, &part, "table");
    if tables.is_empty() {
        return Ok(());
    }
    let mut changed = package.clone();
    let mut dropped = Vec::new();
    for entry in &mut changed.parts {
        if !tables.contains(&entry.name) {
            continue;
        }
        let text = String::from_utf8_lossy(&entry.bytes).into_owned();
        match adjust_table(&text, axis, steps) {
            Table::Kept(adjusted) => entry.bytes = adjusted.into_bytes(),
            Table::Dropped => dropped.push(entry.name.clone()),
        }
    }
    let ids: Vec<String> = dropped
        .iter()
        .filter_map(|table| drop_table(&mut changed, &part, table))
        .collect();
    workbook.set_opaque(changed);
    if !ids.is_empty() {
        workbook
            .edit_sheet_opaque(sheet, |opaque| {
                let tail = String::from_utf8_lossy(&opaque.frame.tail).into_owned();
                opaque.frame.tail = remove_table_parts(&tail, &ids).into_bytes();
            })
            .map_err(|_| Error::NoSuchSheet(sheet.to_string()))?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    const FILTERED: &str = r#"<table ref="A1:C5"><autoFilter ref="A1:C5"><filterColumn colId="1"><filters><filter val="1"/></filters></filterColumn></autoFilter><sortState ref="A2:C5"><sortCondition ref="C2:C5"/></sortState></table>"#;

    fn adjusted(steps: Steps<'_>) -> String {
        match adjust_table(FILTERED, Axis::Columns, steps) {
            Table::Kept(xml) => xml,
            Table::Dropped => String::new(),
        }
    }

    #[test]
    fn a_filter_shows_every_button_again_and_loses_its_dynamic_condition() {
        let written = filters_the_office_writes(
            r#"<filterColumn colId="0" hiddenButton="1"/><filterColumn colId="1"><dynamicFilter type="aboveAverage"/></filterColumn><filterColumn colId="2" showButton='0'><filters><filter val="1"/></filters></filterColumn>"#,
            false,
        );
        assert_eq!(
            written,
            r#"<filterColumn colId="2"><filters><filter val="1"/></filters></filterColumn>"#
        );
    }

    #[test]
    fn a_filter_whose_buttons_stay_hidden_keeps_them() {
        let xml = r#"<filterColumn colId="0" hiddenButton="1"/>"#;
        assert_eq!(filters_the_office_writes(xml, true), xml);
    }

    #[test]
    fn a_filter_keeps_its_column_when_one_before_it_is_deleted() {
        assert!(adjusted(&[(false, 0, 1)]).contains(r#"<filterColumn colId="0">"#));
    }

    #[test]
    fn a_filter_goes_with_its_deleted_column() {
        assert!(!adjusted(&[(false, 1, 1)]).contains("filterColumn"));
    }

    #[test]
    fn a_sort_condition_follows_its_column() {
        assert!(adjusted(&[(true, 1, 2)]).contains(r#"<sortCondition ref="E2:E5"/>"#));
    }

    #[test]
    fn two_deleted_rows_inside_a_span_shrink_it_as_one_after_the_other() {
        // Rows 5 and 3 (from zero: 4 and 2) deleted from the last, as a deletion of runs gives them.
        assert_eq!(
            move_span(1, 6, MAX_ROWS, &[(false, 4, 1), (false, 2, 1)]),
            Some((1, 4))
        );
    }

    #[test]
    fn a_span_deleted_by_two_runs_is_gone() {
        assert_eq!(
            move_span(3, 3, MAX_ROWS, &[(false, 4, 1), (false, 3, 1)]),
            None
        );
    }

    #[test]
    fn two_insertions_move_a_span_as_one_after_the_other() {
        assert_eq!(
            move_span(1, 6, MAX_ROWS, &[(true, 0, 2), (true, 5, 1)]),
            Some((3, 9))
        );
    }

    #[test]
    fn an_insertion_moves_a_span_that_reaches_the_last_row() {
        assert_eq!(
            move_span(1, MAX_ROWS - 2, MAX_ROWS, &[(true, 0, 5)]),
            Some((6, MAX_ROWS - 1))
        );
    }

    #[test]
    fn a_new_column_takes_a_name_that_no_column_has() {
        let list = vec![
            "<tableColumn id=\"1\" name=\"Column1\"/>".to_owned(),
            "<tableColumn id=\"2\" name=\"Column2\"/>".to_owned(),
        ];
        let moved = move_columns(list, 1, &[(true, 2, 1)]).unwrap_or_default();
        assert_eq!(moved.len(), 3);
        assert!(moved[1].contains("name=\"Column3\""), "{moved:?}");
    }

    #[test]
    fn a_table_part_that_is_not_read_stays() {
        let prefixed = "<x:table ref=\"B2:E7\"/>";
        assert_eq!(
            adjust_table(prefixed, Axis::Rows, &[(false, 0, 10)]),
            Table::Kept(prefixed.to_owned())
        );
    }

    #[test]
    fn a_table_that_loses_all_its_rows_is_dropped() {
        let table = "<table ref=\"B2:E7\"></table>";
        assert_eq!(
            adjust_table(table, Axis::Rows, &[(false, 0, 10)]),
            Table::Dropped
        );
    }

    #[test]
    fn the_name_of_a_column_is_escaped_as_an_attribute_that_keeps_its_line_breaks() {
        assert_eq!(escape_attribute("a>\"b\"\n"), "a&gt;&quot;b&quot;&#10;");
    }
}
