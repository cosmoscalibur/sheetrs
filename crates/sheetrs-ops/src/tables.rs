//! The tables of an XLSX sheet, which the package keeps in parts of their own
//! (`xl/tables/tableN.xml`: the range of the table, of its filter and its columns). The model carries
//! them as they were read, so when rows or columns are inserted or deleted the tables follow their
//! cells here, as the oracle has them when it saves: a table grows or shrinks with the lines inside
//! it and moves with those before it, its columns follow the columns of the sheet, and a table left
//! with no row under its header, or with no column, goes with its relationship, its content type
//! and its entry in the sheet.

use sheetrs_core::{OpaquePackage, Workbook};

use crate::Error;
use crate::lines::Axis;
use crate::notes::{Steps, attribute, related};

/// The lines from `low` to `high` after `steps`, or `None` when all of them were deleted. A
/// deletion takes the lines it covers out and moves the ones after it; an insertion inside the
/// span grows it, one at its first line or before moves it, and one after it changes nothing.
fn span_after(mut low: u32, mut high: u32, steps: Steps<'_>) -> Option<(u32, u32)> {
    for &(inserted, first, count) in steps {
        if inserted {
            if first <= low {
                low += count;
                high += count;
            } else if first <= high {
                high += count;
            }
        } else {
            let end = first + count;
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

/// The range `text` after `steps` on `axis`, written again; `None` when nothing of it is left.
fn range_after(text: &str, axis: Axis, steps: Steps<'_>) -> Option<String> {
    let (col1, row1, col2, row2) = parse_range(text)?;
    Some(match axis {
        Axis::Rows => write_range((col1, col2), span_after(row1, row2, steps)?),
        Axis::Columns => write_range(span_after(col1, col2, steps)?, (row1, row2)),
    })
}

/// `tag` with the value of its attribute `name` replaced by `value`.
fn with_attribute(tag: &str, name: &str, value: &str) -> String {
    match attribute(tag, name) {
        Some((_, range)) => format!("{}{value}{}", &tag[..range.start], &tag[range.end..]),
        None => tag.to_owned(),
    }
}

/// The columns of the table `xml` as their elements, and where the list of them is.
fn columns(xml: &str) -> Option<(Vec<String>, std::ops::Range<usize>)> {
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

/// The columns of a table whose first column is `low` after `steps` on the columns of the sheet:
/// a deleted column goes, and an inserted one inside the table is a new column named by its place.
fn columns_after(mut list: Vec<String>, mut low: u32, steps: Steps<'_>) -> Vec<String> {
    for &(inserted, first, count) in steps {
        let high = low + u32::try_from(list.len()).unwrap_or(u32::MAX) - 1;
        if inserted {
            if first <= low {
                low += count;
            } else if first <= high {
                let at = usize::try_from(first - low).unwrap_or(usize::MAX);
                for offset in 0..count {
                    let place = at + usize::try_from(offset).unwrap_or(0);
                    list.insert(
                        place,
                        format!("<tableColumn id=\"0\" name=\"Column{}\"/>", place + 1),
                    );
                }
            }
        } else {
            let end = first + count;
            let (from, to) = (first.max(low), (end - 1).min(high));
            if from <= to {
                let start = usize::try_from(from - low).unwrap_or(0);
                let stop = usize::try_from(to - low).unwrap_or(0);
                list.drain(start..=stop);
            }
            if low >= end {
                low -= count;
            } else if low > first {
                low = first;
            }
        }
    }
    list
}

/// The part of a table after `steps` on `axis`, or `None` when the table goes.
pub(crate) fn adjust_table(xml: &str, axis: Axis, steps: Steps<'_>) -> Option<String> {
    let open = xml.find("<table ")?;
    let tag_end = open + xml[open..].find('>')? + 1;
    let tag = &xml[open..tag_end];
    let (reference, _) = attribute(tag, "ref")?;
    let (first_column, ..) = parse_range(reference)?;
    let moved = range_after(reference, axis, steps)?;
    let (_, new_row1, _, new_row2) = parse_range(&moved)?;
    let count = |name: &str, default: u32| {
        attribute(tag, name)
            .and_then(|(value, _)| value.parse::<u32>().ok())
            .unwrap_or(default)
    };
    if new_row2 - new_row1 < count("headerRowCount", 1) + count("totalsRowCount", 0) {
        return None;
    }
    let mut out = format!(
        "{}{}{}",
        &xml[..open],
        with_attribute(tag, "ref", &moved),
        &xml[tag_end..]
    );
    if axis == Axis::Columns
        && let Some((list, range)) = columns(&out)
    {
        let kept = columns_after(list, first_column, steps);
        if kept.is_empty() {
            return None;
        }
        let renumbered: Vec<String> = kept
            .iter()
            .enumerate()
            .map(|(index, element)| {
                let end = element.find('>').unwrap_or(element.len());
                let tag = with_attribute(&element[..end], "id", &(index + 1).to_string());
                format!("{tag}{}", &element[end..])
            })
            .collect();
        let list_tag_end = out[range.start..].find('>').map_or(0, |at| at + 1);
        let list_tag = with_attribute(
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
    for element in ["<autoFilter ", "<sortState "] {
        let Some(at) = out.find(element) else {
            continue;
        };
        let end = at + out[at..].find('>').map_or(0, |end| end + 1);
        let tag = &out[at..end];
        if let Some(filtered) =
            attribute(tag, "ref").and_then(|(value, _)| range_after(value, axis, steps))
        {
            let rewritten = with_attribute(tag, "ref", &filtered);
            out.replace_range(at..end, &rewritten);
        }
    }
    Some(out)
}

/// `xml` without the elements that `remove` picks among those that start with `start`, each up to
/// the end of its tag (they have no content).
fn without_tags(xml: &str, start: &str, mut remove: impl FnMut(&str) -> bool) -> String {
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

/// Takes the table at `table` out of `package`: the part, its content type and its relationship
/// in the relationships of the sheet at `sheet_part`, whose id the sheet names; that id is
/// returned.
fn drop_table(package: &mut OpaquePackage, sheet_part: &str, table: &str) -> Option<String> {
    let (directory, file) = sheet_part.rsplit_once('/').unwrap_or(("", sheet_part));
    let rels = format!("{directory}/_rels/{file}.rels");
    let mut id = None;
    for part in &mut package.parts {
        if part.name == rels {
            let text = String::from_utf8_lossy(&part.bytes).into_owned();
            let kept = without_tags(&text, "<Relationship ", |tag| {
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
            part.bytes = without_tags(&text, "<Override ", |tag| tag.contains(&name)).into_bytes();
        }
    }
    package.parts.retain(|part| part.name != table);
    id
}

/// The tail of a sheet without its entries for the tables of `ids`: a list left empty goes.
fn without_table_parts(tail: &str, ids: &[String]) -> String {
    let kept = without_tags(tail, "<tablePart ", |tag| {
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
        with_attribute(&kept[start..tag_end], "count", &left.to_string()),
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
            Some(adjusted) => entry.bytes = adjusted.into_bytes(),
            None => dropped.push(entry.name.clone()),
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
                opaque.frame.tail = without_table_parts(&tail, &ids).into_bytes();
            })
            .map_err(|_| Error::NoSuchSheet(sheet.to_string()))?;
    }
    Ok(())
}
