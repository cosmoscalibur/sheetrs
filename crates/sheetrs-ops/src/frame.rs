//! The references that the XML around the cells of an XLSX sheet holds: the merged cells, the
//! validations, the hyperlinks, the filters and the conditional formats. A deletion or an
//! insertion moves them as it moves the cells.

use std::borrow::Cow;
use std::fmt::Write as _;

use crate::Error;
use sheetrs_core::Workbook;
use sheetrs_formula::{Axis, Edit};

/// A position in letters and digits, as `A1` or `$AB$12`, from zero.
pub(crate) fn parse_cell(text: &str) -> Option<(u32, u32, bool, bool)> {
    let bytes = text.as_bytes();
    let mut at = 0;
    let col_absolute = bytes.first() == Some(&b'$');
    if col_absolute {
        at += 1;
    }
    let letters_start = at;
    while bytes.get(at).is_some_and(u8::is_ascii_alphabetic) {
        at += 1;
    }
    if at == letters_start {
        return None;
    }
    let mut col: u32 = 0;
    for letter in &bytes[letters_start..at] {
        col = col
            .checked_mul(26)?
            .checked_add(u32::from(letter.to_ascii_uppercase() - b'A') + 1)?;
    }
    let row_absolute = bytes.get(at) == Some(&b'$');
    if row_absolute {
        at += 1;
    }
    let digits = &text[at..];
    if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let row: u32 = digits.parse().ok()?;
    Some((
        col.checked_sub(1)?,
        row.checked_sub(1)?,
        col_absolute,
        row_absolute,
    ))
}

fn column_letters(mut col: u32) -> String {
    let mut out = Vec::new();
    col += 1;
    while col > 0 {
        let rest = (col - 1) % 26;
        out.push(char::from(b'A' + u8::try_from(rest).unwrap_or(0)));
        col = (col - 1) / 26;
    }
    out.iter().rev().collect()
}

pub(crate) fn write_cell(col: u32, row: u32, col_absolute: bool, row_absolute: bool) -> String {
    format!(
        "{}{}{}{}",
        if col_absolute { "$" } else { "" },
        column_letters(col),
        if row_absolute { "$" } else { "" },
        row + 1
    )
}

/// One area of a list of areas, after the deletion; `None` when none of it is left.
fn area(element: &str, text: &str, edit: Edit) -> Option<String> {
    let (from, to) = text.split_once(':').unwrap_or((text, text));
    let (c1, r1, ca1, ra1) = parse_cell(from)?;
    let (c2, r2, ca2, ra2) = parse_cell(to)?;
    let (low_col, high_col) = (c1.min(c2), c1.max(c2));
    let (low_row, high_row) = (r1.min(r2), r1.max(r2));
    let span = |low, high| match element {
        "conditionalFormatting" | "dataValidation" => edit.rule_span(low, high),
        "mergeCell" if edit.unmerges(low) => None,
        _ => edit.span(low, high),
    };
    let (new_low_col, new_high_col, new_low_row, new_high_row) = match edit.axis() {
        Axis::Columns => {
            let (a, b) = span(low_col, high_col)?;
            (a, b, low_row, high_row)
        }
        Axis::Rows => {
            let (a, b) = span(low_row, high_row)?;
            (low_col, high_col, a, b)
        }
    };
    let first = write_cell(new_low_col, new_low_row, ca1, ra1);
    if (new_low_col, new_low_row) == (new_high_col, new_high_row) && !text.contains(':') {
        return Some(first);
    }
    Some(format!(
        "{first}:{}",
        write_cell(new_high_col, new_high_row, ca2, ra2)
    ))
}

/// A list of areas separated by spaces, after the deletion; `None` when none is left.
fn areas(element: &str, text: &str, edit: Edit) -> Option<String> {
    let kept: Vec<String> = text
        .split_whitespace()
        .filter_map(|part| area(element, part, edit))
        .collect();
    (!kept.is_empty()).then(|| kept.join(" "))
}

/// The value of the attribute `name` in the start tag `tag`.
pub(crate) fn attribute<'a>(tag: &'a str, name: &str) -> Option<(usize, usize, &'a str)> {
    let (value, range) = sheetrs_core::markup::attribute(tag, name)?;
    Some((range.start, range.end, value))
}

/// `tag` with `value`, escaped for text between double quotes, as that of the attribute `name`,
/// which keeps its quotes.
pub(crate) fn with_attribute(tag: &str, name: &str, value: &str) -> String {
    let Some((at, end, _)) = attribute(tag, name) else {
        return tag.to_owned();
    };
    let value = if tag[..at].ends_with('\'') {
        Cow::Owned(value.replace('\'', "&apos;"))
    } else {
        Cow::Borrowed(value)
    };
    format!("{}{value}{}", &tag[..at], &tag[end..])
}

/// The index of the end of the element that starts at `start`, which is a start tag.
pub(crate) fn element_end(text: &str, start: usize, name: &str) -> usize {
    let tag_end = text[start..]
        .find('>')
        .map_or(text.len(), |at| start + at + 1);
    if text[start..tag_end].ends_with("/>") {
        return tag_end;
    }
    let close = format!("</{name}>");
    text[tag_end..]
        .find(&close)
        .map_or(text.len(), |at| tag_end + at + close.len())
}

/// The attribute that holds the area of the element, if the element is one that holds areas.
fn area_attribute(name: &str) -> Option<&'static str> {
    match name {
        "mergeCell" | "hyperlink" | "autoFilter" | "sortState" | "sortCondition" => Some("ref"),
        "conditionalFormatting" | "dataValidation" | "ignoredError" => Some("sqref"),
        _ => None,
    }
}

/// Whether an element that has no area left is dropped.
fn dropped_without_area(name: &str) -> bool {
    matches!(
        name,
        "mergeCell"
            | "hyperlink"
            | "autoFilter"
            | "conditionalFormatting"
            | "dataValidation"
            | "ignoredError"
    )
}

/// The filters `content` of an automatic filter over the area `from`, numbered from the first
/// column of the area `to` that `edit` leaves; the one of a deleted column goes, and so does what
/// the office does not write of them.
fn renumbered_filters(content: &str, from: &str, to: &str, edit: Edit) -> String {
    let corners = |area: &str| {
        let (first, last) = area.split_once(':').unwrap_or((area, area));
        let (column, row, ..) = parse_cell(first)?;
        let (end_column, end_row, ..) = parse_cell(last)?;
        Some(((column, end_column), (row, end_row)))
    };
    let (Some((columns, rows)), Some(((new_low, _), _))) = (corners(from), corners(to)) else {
        return content.to_owned();
    };
    let (low, last) = if edit.axis() == Axis::Columns {
        columns
    } else {
        rows
    };
    let buttons = sheetrs_core::keeps_hidden_buttons(
        low,
        last,
        edit.is_insertion(),
        edit.first(),
        edit.count(),
    );
    let written = crate::tables::filters_the_office_writes(content, buttons);
    if edit.axis() == Axis::Rows {
        return written;
    }
    let steps = [(edit.is_insertion(), edit.first(), edit.count())];
    crate::tables::move_filter_columns(&written, columns.0, new_low, &steps)
}

/// The page breaks of the element `list`, `rowBreaks` or `colBreaks`, after `edit` of the lines
/// of `axis`: a break goes with the line that starts its page. Nothing when none is left.
fn moved_breaks(list: &str, axis: Axis, edit: Edit) -> Option<String> {
    if edit.axis() != axis {
        return Some(list.to_owned());
    }
    let open_end = list.find('>')? + 1;
    let close = list.rfind("</").filter(|&at| at >= open_end)?;
    let (mut kept, mut count, mut manual) = (String::new(), 0, 0);
    let mut rest = &list[open_end..close];
    while let Some(start) = rest.find("<brk ") {
        let end = element_end(rest, start, "brk");
        let element = &rest[start..end];
        rest = &rest[end..];
        let line = attribute(element, "id").and_then(|(_, _, id)| id.parse::<u32>().ok());
        let element = match line {
            Some(line) if edit.is_insertion() && line >= edit.first() => {
                with_attribute(element, "id", &(line + edit.count()).to_string())
            }
            Some(line) if !edit.is_insertion() && line >= edit.first() + edit.count() => {
                with_attribute(element, "id", &(line - edit.count()).to_string())
            }
            Some(line) if !edit.is_insertion() && line >= edit.first() => continue,
            _ => element.to_owned(),
        };
        count += 1;
        manual += u32::from(
            attribute(&element, "man").is_some_and(|(_, _, value)| matches!(value, "1" | "true")),
        );
        kept.push_str(&element);
    }
    if count == 0 {
        return None;
    }
    let open = with_attribute(&list[..open_end], "count", &count.to_string());
    let open = with_attribute(&open, "manualBreakCount", &manual.to_string());
    Some(format!("{open}{kept}{}", &list[close..]))
}

/// The XML `text` of a part of a sheet, after the change `edit`; `rewrite` writes again the
/// formulas it holds.
pub(crate) fn adjust(text: &str, edit: Edit, rewrite: &dyn Fn(&str) -> String) -> String {
    // The values of `cfvo` are written once, over the whole text.
    let moved = adjust_elements(text, edit, rewrite);
    recount(&rewrite_values(&moved, rewrite))
}

/// The elements of `text` after `edit`: their areas and the formulas of their own elements, those
/// inside an element with an area too.
fn adjust_elements(text: &str, edit: Edit, rewrite: &dyn Fn(&str) -> String) -> String {
    let mut out = String::with_capacity(text.len());
    let mut at = 0;
    while let Some(open) = text[at..].find('<').map(|found| at + found) {
        out.push_str(&text[at..open]);
        let tag_end = text[open..]
            .find('>')
            .map_or(text.len(), |found| open + found + 1);
        let tag = &text[open..tag_end];
        let name = tag[1..]
            .split(|c: char| c.is_whitespace() || c == '>' || c == '/')
            .next()
            .unwrap_or("");
        if let Some(attribute_name) = area_attribute(name)
            && let Some((_, _, value)) = attribute(tag, attribute_name)
        {
            match areas(name, value, edit) {
                Some(kept) => {
                    let rewritten = with_attribute(tag, attribute_name, &kept);
                    let end = element_end(text, open, name);
                    if end > tag_end {
                        // The element has content: its formulas are written again.
                        let mut content = adjust_elements(&text[tag_end..end], edit, rewrite);
                        if name == "autoFilter" {
                            content = renumbered_filters(&content, value, &kept, edit);
                        }
                        out.push_str(&rewritten);
                        out.push_str(&content);
                        at = end;
                    } else {
                        out.push_str(&rewritten);
                        at = tag_end;
                    }
                }
                None if dropped_without_area(name) => {
                    at = element_end(text, open, name);
                }
                None => {
                    out.push_str(tag);
                    at = tag_end;
                }
            }
            continue;
        }
        if matches!(name, "rowBreaks" | "colBreaks") {
            let axis = if name == "rowBreaks" {
                Axis::Rows
            } else {
                Axis::Columns
            };
            let end = element_end(text, open, name);
            out.push_str(&moved_breaks(&text[open..end], axis, edit).unwrap_or_default());
            at = end;
            continue;
        }
        if matches!(name, "formula" | "formula1" | "formula2") && !tag.ends_with("/>") {
            let close = format!("</{name}>");
            let end = text[tag_end..]
                .find(&close)
                .map_or(text.len(), |found| tag_end + found);
            out.push_str(tag);
            let original = xml_unescape(&text[tag_end..end]);
            let rewritten = rewrite(&original);
            if rewritten == original {
                out.push_str(&text[tag_end..end]);
            } else {
                out.push_str(&xml_escape(&rewritten));
            }
            at = end;
            continue;
        }
        out.push_str(tag);
        at = tag_end;
    }
    out.push_str(&text[at..]);
    out
}

fn xml_unescape(text: &str) -> String {
    text.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&amp;", "&")
}

pub(crate) fn xml_escape(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

/// The XML `text` of a part of a sheet with the formulas it holds, those of elements and those of
/// the values of `cfvo`, written again by `rewrite`, and nothing else changed.
pub(crate) fn rewrite_formulas(text: &str, rewrite: &dyn Fn(&str) -> String) -> String {
    let mut out = String::with_capacity(text.len());
    let mut at = 0;
    while let Some(open) = text[at..].find("<formula").map(|found| at + found) {
        let Some(tag_end) = text[open..].find('>').map(|found| open + found + 1) else {
            break;
        };
        let tag = &text[open..tag_end];
        let name = tag[1..]
            .split(|c: char| c.is_whitespace() || c == '>' || c == '/')
            .next()
            .unwrap_or("");
        let close = format!("</{name}>");
        let content_end = text[tag_end..].find(&close).map(|found| tag_end + found);
        let (true, Some(end)) = (
            matches!(name, "formula" | "formula1" | "formula2") && !tag.ends_with("/>"),
            content_end,
        ) else {
            out.push_str(&text[at..tag_end]);
            at = tag_end;
            continue;
        };
        out.push_str(&text[at..tag_end]);
        let original = xml_unescape(&text[tag_end..end]);
        let rewritten = rewrite(&original);
        if rewritten == original {
            out.push_str(&text[tag_end..end]);
        } else {
            out.push_str(&xml_escape(&rewritten));
        }
        at = end;
    }
    out.push_str(&text[at..]);
    rewrite_values(&out, rewrite)
}

/// `text` with the values of `cfvo` that are formulas written again by `rewrite`.
fn rewrite_values(text: &str, rewrite: &dyn Fn(&str) -> String) -> String {
    let mut out = String::with_capacity(text.len());
    let mut at = 0;
    while let Some(open) = tag_start(&text[at..], "cfvo").map(|found| at + found) {
        let Some(tag_end) = text[open..].find('>').map(|found| open + found + 1) else {
            break;
        };
        let tag = &text[open..tag_end];
        out.push_str(&text[at..open]);
        at = tag_end;
        let value = attribute(tag, "val").map(|(_, _, value)| xml_unescape(value));
        match value {
            Some(value) if value.parse::<f64>().is_err() => {
                let rewritten = rewrite(&value);
                if rewritten == value {
                    out.push_str(tag);
                } else {
                    let escaped = xml_escape(&rewritten).replace('"', "&quot;");
                    out.push_str(&with_attribute(tag, "val", &escaped));
                }
            }
            _ => out.push_str(tag),
        }
    }
    out.push_str(&text[at..]);
    out
}

/// The element `element` (a start tag, its text and the end tag) with its text written again by
/// `rewrite`.
pub(crate) fn rewrite_element_text(element: &str, rewrite: &dyn Fn(&str) -> String) -> String {
    let start = element.find('>').map(|found| found + 1);
    let end = element.rfind("</");
    let (Some(start), Some(end)) = (start, end) else {
        return element.to_owned();
    };
    if start > end {
        return element.to_owned();
    }
    let original = xml_unescape(&element[start..end]);
    let rewritten = rewrite(&original);
    if rewritten == original {
        return element.to_owned();
    }
    format!(
        "{}{}{}",
        &element[..start],
        xml_escape(&rewritten),
        &element[end..]
    )
}

/// `text` with what each element called `tag` holds written again by `rewrite`.
pub(crate) fn rewrite_tagged(text: &str, tag: &str, rewrite: &dyn Fn(&str) -> String) -> String {
    let (open, close) = (format!("<{tag}"), format!("</{tag}>"));
    let mut out = String::with_capacity(text.len());
    let mut at = 0;
    let mut from = 0;
    while let Some(start) = text[from..].find(&open).map(|found| from + found) {
        from = start + open.len();
        // Another element can start with the same letters, and an empty one holds nothing.
        if !text[from..].starts_with([' ', '>']) {
            continue;
        }
        let Some(tag_end) = text[from..].find('>').map(|found| from + found + 1) else {
            break;
        };
        if text[..tag_end].ends_with("/>") {
            continue;
        }
        let Some(end) = text[tag_end..]
            .find(&close)
            .map(|found| tag_end + found + close.len())
        else {
            break;
        };
        out.push_str(&text[at..start]);
        out.push_str(&rewrite_element_text(&text[start..end], rewrite));
        at = end;
        from = end;
    }
    out.push_str(&text[at..]);
    out
}

/// The source of a pivot table, a sheet and a range of it, as it is after an edit; `None` when it
/// stays.
pub(crate) type MovedSource<'a> = dyn Fn(&str, &str) -> Option<(String, String)> + 'a;

/// Writes again what the parts of the package of `workbook` that no sheet holds read in its
/// sheets: the formulas of the series of charts and of the columns of tables by `formula`, which
/// takes the index of the sheet that holds the table, and the sources of pivot tables by `source`.
pub(crate) fn rewrite_package_readers(
    workbook: &mut Workbook,
    formula: &dyn Fn(&str, Option<usize>) -> String,
    source: &MovedSource<'_>,
) {
    let Some(package) = workbook.opaque() else {
        return;
    };
    let tables: std::collections::HashMap<String, usize> = workbook
        .sheets()
        .enumerate()
        .filter_map(|(index, view)| Some((index, view.opaque()?.part.clone())))
        .flat_map(|(index, part)| {
            crate::notes::related(package, &part, "table")
                .into_iter()
                .map(move |table| (table, index))
        })
        .collect();
    let mut changed = Vec::new();
    for (number, part) in package.parts.iter().enumerate() {
        let chart = part.name.starts_with("xl/charts/") && !part.name.contains("/_rels/");
        let pivot = part.name.starts_with("xl/pivotCache/pivotCacheDefinition");
        let table = tables.get(&part.name).copied();
        if !chart && !pivot && table.is_none() {
            continue;
        }
        let Ok(text) = std::str::from_utf8(&part.bytes) else {
            continue;
        };
        let written = if let Some(sheet) = table {
            let of_table = |text: &str| formula(text, Some(sheet));
            let written = rewrite_tagged(text, "calculatedColumnFormula", &of_table);
            rewrite_tagged(&written, "totalsRowFormula", &of_table)
        } else if chart {
            let written = rewrite_tagged(text, "c:f", &|text| formula(text, None));
            rewrite_tagged(&written, "cx:f", &|text| formula(text, None))
        } else {
            rewrite_source(text, source)
        };
        if written != text {
            changed.push((number, written.into_bytes()));
        }
    }
    if changed.is_empty() {
        return;
    }
    let mut package = package.clone();
    for (number, bytes) in changed {
        package.parts[number].bytes = bytes;
    }
    workbook.set_opaque(package);
}

/// The definition of a pivot cache with its source on a sheet as `source` gives it.
fn rewrite_source(text: &str, source: &MovedSource<'_>) -> String {
    let Some(start) = text.find("<worksheetSource ") else {
        return text.to_owned();
    };
    let Some(end) = text[start..].find('>').map(|found| start + found + 1) else {
        return text.to_owned();
    };
    let tag = &text[start..end];
    let (Some((_, _, sheet)), Some((_, _, range))) =
        (attribute(tag, "sheet"), attribute(tag, "ref"))
    else {
        return text.to_owned();
    };
    let Some((new_sheet, new_range)) = source(&xml_unescape(sheet), range) else {
        return text.to_owned();
    };
    // The text of an attribute cannot hold its quote.
    let tag = with_attribute(tag, "sheet", &xml_escape(&new_sheet).replace('"', "&quot;"));
    let tag = with_attribute(&tag, "ref", &new_range);
    format!("{}{tag}{}", &text[..start], &text[end..])
}

/// The elements that the schema of a worksheet puts after its validations.
const AFTER_VALIDATIONS: [&str; 20] = [
    "<hyperlinks",
    "<printOptions",
    "<pageMargins",
    "<pageSetup",
    "<headerFooter",
    "<rowBreaks",
    "<colBreaks",
    "<customProperties",
    "<cellWatches",
    "<ignoredErrors",
    "<smartTags",
    "<drawing",
    "<legacyDrawing",
    "<drawingHF",
    "<picture",
    "<oleObjects",
    "<controls",
    "<webPublishItems",
    "<tableParts",
    "<extLst",
];

/// Writes the validations of the `x14` extension of each sheet as the others are, before the areas
/// of a sheet are moved.
pub(crate) fn unfold_validations(workbook: &mut Workbook) -> Result<(), Error> {
    let sheets = workbook.sheets().len();
    for index in 0..sheets {
        let tail = workbook
            .sheets()
            .nth(index)
            .and_then(|view| view.opaque())
            .and_then(|opaque| standard_validations(&String::from_utf8_lossy(&opaque.frame.tail)));
        if let Some(tail) = tail {
            workbook.edit_sheet_opaque(index, |opaque| opaque.frame.tail = tail.into_bytes())?;
        }
    }
    Ok(())
}

/// The elements before the validations in that schema that may hold others, among them some with
/// the names of those after.
const BEFORE_VALIDATIONS: [&str; 8] = [
    "</protectedRanges>",
    "</scenarios>",
    "</autoFilter>",
    "</sortState>",
    "</dataConsolidate>",
    "</customSheetViews>",
    "</mergeCells>",
    "</conditionalFormatting>",
];

/// The tail of a sheet with the validations of its `x14` extension written as the others are, as
/// `LibreOffice` saves them; `None` when it has none.
pub(crate) fn standard_validations(tail: &str) -> Option<String> {
    let mut rest = tail.to_owned();
    let mut converted = String::new();
    while let Some(list) = rest.find("<x14:dataValidations") {
        let start = rest[..list].rfind("<ext ")?;
        let end = element_end(&rest, start, "ext");
        let mut at = list;
        let open = "<x14:dataValidation";
        while let Some(found) = rest[at..end].find(open).map(|found| at + found) {
            let next = rest[found + open.len()..].chars().next()?;
            if next.is_whitespace() || next == '>' || next == '/' {
                at = element_end(&rest, found, "x14:dataValidation");
                converted.push_str(&standard_validation(&rest[found..at])?);
            } else {
                at = found + open.len();
            }
        }
        rest.replace_range(start..end, "");
    }
    if converted.is_empty() {
        return None;
    }
    rest = rest.replace("<extLst></extLst>", "");
    if let Some(close) = rest.find("</dataValidations>") {
        rest.insert_str(close, &converted);
    } else {
        // What the elements before hold, as their extensions, is not of the sheet.
        let from = BEFORE_VALIDATIONS
            .iter()
            .filter_map(|close| rest.rfind(close).map(|found| found + close.len()))
            .max()
            .unwrap_or(0);
        let place = AFTER_VALIDATIONS
            .iter()
            .filter_map(|name| rest[from..].find(name).map(|found| from + found))
            .min()
            .or_else(|| rest.find("</worksheet>"))?;
        rest.insert_str(
            place,
            &format!("<dataValidations count=\"0\">{converted}</dataValidations>"),
        );
    }
    Some(recount(&rest))
}

/// An `x14:dataValidation` element as a `dataValidation`: the attributes of its own, with its
/// areas, and its formulas.
fn standard_validation(element: &str) -> Option<String> {
    let tag = &element[..element.find('>')?];
    let inside = |name: &str| {
        let open = element.find(&format!("<{name}>"))? + name.len() + 2;
        let close = open + element[open..].find(&format!("</{name}>"))?;
        Some(&element[open..close])
    };
    let mut out = String::from("<dataValidation");
    // The attributes of other namespaces go: the list may not declare them.
    for attribute in tag
        .trim_end_matches('/')
        .split('"')
        .collect::<Vec<_>>()
        .chunks(2)
    {
        let [name, value] = attribute else {
            continue;
        };
        let name = name.rsplit(char::is_whitespace).next()?;
        if !name.contains(':') {
            let _ = write!(out, " {name}\"{value}\"");
        }
    }
    let _ = write!(out, " sqref=\"{}\">", inside("xm:sqref")?);
    for formula in ["formula1", "formula2"] {
        let start = element.find(&format!("<x14:{formula}>"));
        if let Some(start) = start {
            let end = element_end(element, start, &format!("x14:{formula}"));
            let text = &element[start..end];
            let open = text.find("<xm:f>")? + "<xm:f>".len();
            let close = open + text[open..].find("</xm:f>")?;
            let _ = write!(out, "<{formula}>{}</{formula}>", &text[open..close]);
        }
    }
    out.push_str("</dataValidation>");
    Some(out)
}

/// Gives the lists whose elements were dropped their `count`, where they say one, and removes
/// those left with none: the schema asks each for one element at least.
pub(crate) fn recount(text: &str) -> String {
    let mut out = text.to_owned();
    for (list, item) in [
        ("mergeCells", "mergeCell"),
        ("dataValidations", "dataValidation"),
        ("hyperlinks", "hyperlink"),
        ("ignoredErrors", "ignoredError"),
    ] {
        let Some(start) = tag_start(&out, list) else {
            continue;
        };
        let tag_end = out[start..]
            .find('>')
            .map_or(out.len(), |found| start + found + 1);
        if out[start..tag_end].ends_with("/>") {
            out.replace_range(start..tag_end, "");
            continue;
        }
        let closing = format!("</{list}>");
        let Some(close) = out[start..].find(&closing).map(|found| start + found) else {
            continue;
        };
        let (mut count, mut inside) = (0, &out[tag_end..close]);
        while let Some(found) = tag_start(inside, item) {
            count += 1;
            inside = &inside[found + 1..];
        }
        if count == 0 {
            out.replace_range(start..close + closing.len(), "");
            continue;
        }
        let tag = out[start..tag_end].to_owned();
        let fixed = with_attribute(&tag, "count", &count.to_string());
        out.replace_range(start..tag_end, &fixed);
    }
    out
}

/// Where the first start tag of an element called `name` is in `text`.
fn tag_start(text: &str, name: &str) -> Option<usize> {
    let open = format!("<{name}");
    text.match_indices(&open).map(|(at, _)| at).find(|at| {
        text[at + open.len()..]
            .starts_with(|next: char| next.is_whitespace() || next == '>' || next == '/')
    })
}

#[cfg(test)]
mod tests {
    use sheetrs_formula::{Axis, Edit};

    use super::*;

    fn columns(text: &str, first: u32, count: u32) -> String {
        adjust(
            text,
            Edit::delete(0, Axis::Columns, first, count),
            &|formula| formula.to_owned(),
        )
    }

    fn rows(text: &str, first: u32, count: u32) -> String {
        adjust(
            text,
            Edit::delete(0, Axis::Rows, first, count),
            &|formula| formula.to_owned(),
        )
    }

    #[test]
    fn an_attribute_in_single_quotes_is_moved_and_keeps_them() {
        let text = "<mergeCells count='1'><mergeCell ref='B2:B3'/></mergeCells>";
        assert_eq!(
            adjust(text, Edit::insert(0, Axis::Rows, 0, 1), &str::to_owned),
            "<mergeCells count='1'><mergeCell ref='B3:B4'/></mergeCells>"
        );
    }

    #[test]
    fn a_name_inside_the_value_of_another_attribute_is_not_that_attribute() {
        assert_eq!(
            attribute(
                "<a tooltip=\"see ref=A1\" prompt=\"set ref='C9'\" ref=\"B2\"/>",
                "ref"
            )
            .map(|(.., value)| value),
            Some("B2")
        );
    }

    #[test]
    fn an_apostrophe_written_into_single_quotes_is_escaped() {
        assert_eq!(
            with_attribute("<cfvo val='A1'/>", "val", "'a b'!A1"),
            "<cfvo val='&apos;a b&apos;!A1'/>"
        );
    }

    #[test]
    fn the_source_of_a_pivot_cache_is_written_where_it_moved() {
        let text = r#"<cacheSource type="worksheet"><worksheetSource ref="A1:B5" sheet="S&amp;1"/></cacheSource>"#;
        let moved = rewrite_source(text, &|sheet, range| {
            (sheet == "S&1" && range == "A1:B5").then(|| ("S&2".to_owned(), "A1:B4".to_owned()))
        });
        assert_eq!(
            moved,
            r#"<cacheSource type="worksheet"><worksheetSource ref="A1:B4" sheet="S&amp;2"/></cacheSource>"#
        );
    }

    #[test]
    fn the_quote_of_a_sheet_name_is_escaped_in_the_source_of_a_pivot_cache() {
        let text = r#"<worksheetSource ref="A1:B5" sheet="S1"/>"#;
        let moved = rewrite_source(text, &|_, range| {
            Some(("5\" pipe".to_owned(), range.to_owned()))
        });
        assert_eq!(
            moved,
            r#"<worksheetSource ref="A1:B5" sheet="5&quot; pipe"/>"#
        );
    }

    #[test]
    fn a_formula_of_an_extension_is_written_again() {
        let text = "<ext><xm:f>S1!A1</xm:f><xm:sqref>B1</xm:sqref></ext>";
        let written = rewrite_tagged(text, "xm:f", &|formula| formula.replace("S1", "S2"));
        assert_eq!(
            written,
            "<ext><xm:f>S2!A1</xm:f><xm:sqref>B1</xm:sqref></ext>"
        );
    }

    #[test]
    fn merged_cells_move_shrink_and_go_with_the_rows() {
        let text = r#"<mergeCells count="3"><mergeCell ref="A1:C1"/><mergeCell ref="B2:B3"/><mergeCell ref="D4:E4"/></mergeCells>"#;
        assert_eq!(
            rows(text, 1, 2),
            r#"<mergeCells count="2"><mergeCell ref="A1:C1"/><mergeCell ref="D2:E2"/></mergeCells>"#
        );
    }

    #[test]
    fn merged_cells_move_shrink_and_go_with_the_columns() {
        let text = r#"<mergeCells count="3"><mergeCell ref="A1:C1"/><mergeCell ref="B2:B3"/><mergeCell ref="D4:E4"/></mergeCells>"#;
        assert_eq!(
            columns(text, 1, 1),
            r#"<mergeCells count="2"><mergeCell ref="A1:B1"/><mergeCell ref="C4:D4"/></mergeCells>"#
        );
    }

    #[test]
    fn the_validations_of_the_extension_are_written_as_the_others() {
        let text = concat!(
            r#"<pageMargins/><extLst><ext uri="v" xmlns:x14="x"><x14:dataValidations count="1">"#,
            r#"<x14:dataValidation type="list" allowBlank="1" xr:uid="{1}">"#,
            "<x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B2:B5 D2</xm:sqref>",
            "</x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>"
        );
        let expected = concat!(
            r#"<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="B2:B5 D2">"#,
            "<formula1>Lists!$A$1:$A$3</formula1></dataValidation></dataValidations>",
            "<pageMargins/></worksheet>"
        );
        assert_eq!(standard_validations(text).as_deref(), Some(expected));
    }

    #[test]
    fn the_converted_validations_go_after_what_holds_the_views() {
        let text = concat!(
            "<customSheetViews><customSheetView><pageMargins/></customSheetView></customSheetViews>",
            r#"<pageMargins/><extLst><ext uri="v"><x14:dataValidations><x14:dataValidation>"#,
            "<xm:sqref>B2</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"
        );
        let expected = concat!(
            "<customSheetViews><customSheetView><pageMargins/></customSheetView></customSheetViews>",
            r#"<dataValidations count="1"><dataValidation sqref="B2"></dataValidation></dataValidations>"#,
            "<pageMargins/>"
        );
        assert_eq!(standard_validations(text).as_deref(), Some(expected));
    }

    #[test]
    fn a_list_that_loses_every_element_goes() {
        let text = concat!(
            r#"<mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>"#,
            r#"<dataValidations count="1"><dataValidation sqref="C2"/></dataValidations>"#,
            r#"<hyperlinks><hyperlink ref="B2"/></hyperlinks>"#,
            r#"<ignoredErrors><ignoredError sqref="B2"/></ignoredErrors><pageMargins/>"#
        );
        let deleted = Edit::delete(0, Axis::Rows, 1, 1);
        assert_eq!(adjust(text, deleted, &str::to_owned), "<pageMargins/>");
    }

    #[test]
    fn the_formulas_of_the_values_of_a_scale_are_written_again_on_a_change_of_lines() {
        let text = r#"<conditionalFormatting sqref="B9"><cfvo type="formula" val="A5"/></conditionalFormatting>"#;
        let deleted = Edit::delete(0, Axis::Rows, 0, 1);
        // A rewrite that is not the same applied twice, as a move by rows is not.
        assert_eq!(
            adjust(text, deleted, &|formula| format!("{formula}-1")),
            r#"<conditionalFormatting sqref="B8"><cfvo type="formula" val="A5-1"/></conditionalFormatting>"#
        );
    }

    #[test]
    fn a_list_keeps_the_elements_that_stay_however_they_are_written() {
        let text = "<dataValidations><dataValidation\nsqref=\"B3\"/></dataValidations>";
        let deleted = Edit::delete(0, Axis::Rows, 9, 1);
        assert_eq!(adjust(text, deleted, &str::to_owned), text);
        let above = Edit::delete(0, Axis::Rows, 0, 1);
        assert_eq!(
            adjust(text, above, &str::to_owned),
            text.replace("B3", "B2")
        );
    }

    #[test]
    fn validations_and_hyperlinks_follow_the_lines() {
        let text = r#"<dataValidations count="1"><dataValidation sqref="C2:C9" type="list"><formula1>$A$1:$A$3</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="B2" display="x"/></hyperlinks>"#;
        let out = adjust(text, Edit::delete(0, Axis::Rows, 0, 1), &|formula| {
            formula.replace("$A$1:$A$3", "$A$1:$A$2")
        });
        assert_eq!(
            out,
            r#"<dataValidations count="1"><dataValidation sqref="C1:C8" type="list"><formula1>$A$1:$A$2</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="B1" display="x"/></hyperlinks>"#
        );
    }

    fn inserted(text: &str, axis: Axis, first: u32, count: u32) -> String {
        adjust(text, Edit::insert(0, axis, first, count), &|formula| {
            formula.to_owned()
        })
    }

    const MERGES: &str = r#"<mergeCells count="2"><mergeCell ref="E10:F11"/><mergeCell ref="E14:F14"/></mergeCells>"#;

    #[test]
    fn a_validation_takes_the_rows_inserted_right_after_it() {
        let text = r#"<dataValidation sqref="B5:D8 F8"/><mergeCell ref="B5:D8"/>"#;
        let edit = Edit::insert(0, Axis::Rows, 8, 1);
        assert_eq!(
            adjust(text, edit, &str::to_owned),
            r#"<dataValidation sqref="B5:D9 F8:F9"/><mergeCell ref="B5:D8"/>"#
        );
    }

    #[test]
    fn a_merge_goes_with_its_first_column() {
        let text = r#"<mergeCell ref="B2:C4"/><hyperlink ref="B2:C4"/>"#;
        let edit = Edit::delete(0, Axis::Columns, 1, 1);
        assert_eq!(
            adjust(text, edit, &str::to_owned),
            r#"<hyperlink ref="B2:B4"/>"#
        );
    }

    #[test]
    fn a_merge_grows_with_an_insertion_inside_it() {
        let text = MERGES;
        assert_eq!(
            inserted(text, Axis::Rows, 10, 1),
            r#"<mergeCells count="2"><mergeCell ref="E10:F12"/><mergeCell ref="E15:F15"/></mergeCells>"#
        );
    }

    #[test]
    fn a_merge_moves_with_an_insertion_before_it() {
        let text = MERGES;
        assert_eq!(
            inserted(text, Axis::Rows, 9, 1),
            r#"<mergeCells count="2"><mergeCell ref="E11:F12"/><mergeCell ref="E15:F15"/></mergeCells>"#
        );
    }

    #[test]
    fn a_merge_stays_with_an_insertion_after_its_last_row() {
        let text = MERGES;
        assert_eq!(
            inserted(text, Axis::Rows, 11, 1),
            r#"<mergeCells count="2"><mergeCell ref="E10:F11"/><mergeCell ref="E15:F15"/></mergeCells>"#
        );
    }

    #[test]
    fn a_merge_grows_with_an_insertion_of_a_column_inside_it() {
        let text = MERGES;
        assert_eq!(
            inserted(text, Axis::Columns, 5, 1),
            r#"<mergeCells count="2"><mergeCell ref="E10:G11"/><mergeCell ref="E14:G14"/></mergeCells>"#
        );
    }

    #[test]
    fn an_element_left_empty_is_dropped() {
        let text = r#"<hyperlinks><hyperlink ref="B2"/><hyperlink ref="C3"/></hyperlinks>"#;
        assert_eq!(
            rows(text, 1, 1),
            r#"<hyperlinks><hyperlink ref="C2"/></hyperlinks>"#
        );
    }

    #[test]
    fn the_formulas_of_an_element_are_rewritten() {
        let text = r"<x><formula>S1!A1&gt;0</formula><formula1>1</formula1><formula2/><other>S1</other></x>";
        let renamed = super::rewrite_formulas(text, &|formula| formula.replace("S1", "S2"));
        assert_eq!(
            renamed,
            r"<x><formula>S2!A1&gt;0</formula><formula1>1</formula1><formula2/><other>S1</other></x>"
        );
    }

    #[test]
    fn the_text_of_a_defined_name_is_rewritten() {
        let element = r#"<definedName name="n" hidden="1">S1!$A$1&amp;"&lt;"</definedName>"#;
        assert_eq!(
            super::rewrite_element_text(element, &|formula| formula.replace("S1", "S2")),
            r#"<definedName name="n" hidden="1">S2!$A$1&amp;"&lt;"</definedName>"#
        );
    }

    /// The rows are those that `LibreOffice` 26.8 saves for the same changes.
    #[test]
    fn page_breaks_go_with_the_line_that_starts_their_page() {
        let text = r#"<rowBreaks count="2" manualBreakCount="2"><brk id="10" max="16383" man="1"/><brk id="16" max="16383" man="1"/></rowBreaks>"#;
        let ids = |edit: Edit| -> Vec<String> {
            adjust(text, edit, &str::to_owned)
                .split("<brk id=\"")
                .skip(1)
                .filter_map(|rest| rest.split('"').next().map(str::to_owned))
                .collect()
        };
        let delete = |first, count| Edit::delete(0, Axis::Rows, first, count);
        let insert = |first, count| Edit::insert(0, Axis::Rows, first, count);
        assert_eq!(ids(delete(9, 1)), ["9", "15"]);
        assert_eq!(ids(delete(10, 1)), ["15"]);
        assert_eq!(ids(delete(10, 6)), ["10"]);
        assert_eq!(ids(insert(10, 1)), ["11", "17"]);
        assert_eq!(ids(insert(11, 1)), ["10", "17"]);
        assert_eq!(adjust(text, delete(10, 7), &str::to_owned), "");
        assert_eq!(
            adjust(text, Edit::delete(0, Axis::Columns, 0, 1), &str::to_owned),
            text
        );
    }
}
