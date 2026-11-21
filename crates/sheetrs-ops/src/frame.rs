//! The references that the XML around the cells of an XLSX sheet holds: the widths of the
//! columns, the merged cells, the validations, the hyperlinks, the filters and the conditional
//! formats. A deletion or an insertion moves them as it moves the cells.

use sheetrs_core::MAX_COLS;
use sheetrs_formula::{Axis, Edit};

/// A position in letters and digits, as `A1` or `$AB$12`, from zero.
fn parse_cell(text: &str) -> Option<(u32, u32, bool, bool)> {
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

fn write_cell(col: u32, row: u32, col_absolute: bool, row_absolute: bool) -> String {
    format!(
        "{}{}{}{}",
        if col_absolute { "$" } else { "" },
        column_letters(col),
        if row_absolute { "$" } else { "" },
        row + 1
    )
}

/// One area of a list of areas, after the deletion; `None` when none of it is left.
fn area(text: &str, edit: Edit) -> Option<String> {
    let (from, to) = text.split_once(':').unwrap_or((text, text));
    let (c1, r1, ca1, ra1) = parse_cell(from)?;
    let (c2, r2, ca2, ra2) = parse_cell(to)?;
    let (low_col, high_col) = (c1.min(c2), c1.max(c2));
    let (low_row, high_row) = (r1.min(r2), r1.max(r2));
    let (new_low_col, new_high_col, new_low_row, new_high_row) = match edit.axis() {
        Axis::Columns => {
            let (a, b) = edit.span(low_col, high_col)?;
            (a, b, low_row, high_row)
        }
        Axis::Rows => {
            let (a, b) = edit.span(low_row, high_row)?;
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
fn areas(text: &str, edit: Edit) -> Option<String> {
    let kept: Vec<String> = text
        .split_whitespace()
        .filter_map(|part| area(part, edit))
        .collect();
    (!kept.is_empty()).then(|| kept.join(" "))
}

/// The value of the attribute `name` in the start tag `tag`.
pub(crate) fn attribute<'a>(tag: &'a str, name: &str) -> Option<(usize, usize, &'a str)> {
    let needle = format!(" {name}=\"");
    let at = tag.find(&needle)? + needle.len();
    let end = at + tag[at..].find('"')?;
    Some((at, end, &tag[at..end]))
}

fn with_attribute(tag: &str, name: &str, value: &str) -> String {
    match attribute(tag, name) {
        Some((at, end, _)) => format!("{}{}{}", &tag[..at], value, &tag[end..]),
        None => tag.to_owned(),
    }
}

/// The index of the end of the element that starts at `start`, which is a start tag.
fn element_end(text: &str, start: usize, name: &str) -> usize {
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
        "mergeCell" | "hyperlink" | "autoFilter" | "sortState" => Some("ref"),
        "conditionalFormatting" | "dataValidation" | "ignoredError" => Some("sqref"),
        _ => None,
    }
}

/// Whether an element that has no area left is dropped.
fn dropped_without_area(name: &str) -> bool {
    matches!(
        name,
        "mergeCell" | "hyperlink" | "conditionalFormatting" | "dataValidation" | "ignoredError"
    )
}

/// The XML `text` of a part of a sheet, after the change `edit`; `rewrite` writes again the
/// formulas it holds.
pub(crate) fn adjust(text: &str, edit: Edit, rewrite: &dyn Fn(&str) -> String) -> String {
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
        if name == "col" && edit.axis() == Axis::Columns {
            if let Some(rewritten) = column_run(tag, edit) {
                out.push_str(&rewritten);
            }
            at = tag_end;
            continue;
        }
        if let Some(attribute_name) = area_attribute(name)
            && let Some((_, _, value)) = attribute(tag, attribute_name)
        {
            match areas(value, edit) {
                Some(kept) => {
                    let rewritten = with_attribute(tag, attribute_name, &kept);
                    let end = element_end(text, open, name);
                    if end > tag_end {
                        // The element has content: its formulas are written again.
                        out.push_str(&rewritten);
                        out.push_str(&adjust(&text[tag_end..end], edit, rewrite));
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
    recount(&out)
}

/// The element `<col>` after the deletion or insertion of columns; `None` when all its columns
/// are deleted or pushed out of the sheet. A run that starts at or before the insertion point and
/// reaches it grows: the new columns have the width and visibility of the column they displace.
fn column_run(tag: &str, edit: Edit) -> Option<String> {
    let (_, _, min) = attribute(tag, "min")?;
    let (_, _, max) = attribute(tag, "max")?;
    let (min, max): (u32, u32) = (min.parse().ok()?, max.parse().ok()?);
    let (low, high) = (min.checked_sub(1)?, max.checked_sub(1)?);
    let (low, high) = if edit.is_insertion() && low <= edit.first() && edit.first() <= high {
        (low, high.saturating_add(edit.count()).min(MAX_COLS - 1))
    } else {
        edit.span(low, high)?
    };
    let moved = with_attribute(tag, "min", &(low + 1).to_string());
    Some(with_attribute(&moved, "max", &(high + 1).to_string()))
}

fn xml_unescape(text: &str) -> String {
    text.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&amp;", "&")
}

fn xml_escape(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

/// The XML `text` of a part of a sheet with the formulas it holds written again by `rewrite`,
/// and nothing else changed.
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

/// The `count` of the lists whose elements were dropped; a `<cols>` left without columns is
/// dropped too, as an empty one is not valid.
fn recount(text: &str) -> String {
    let mut out = text.replace("<cols></cols>", "");
    for (list, item) in [
        ("mergeCells", "mergeCell"),
        ("dataValidations", "dataValidation"),
    ] {
        let Some(start) = out.find(&format!("<{list} ")) else {
            continue;
        };
        let Some(close) = out[start..]
            .find(&format!("</{list}>"))
            .map(|found| start + found)
        else {
            continue;
        };
        let count = out[start..close].matches(&format!("<{item} ")).count();
        let tag_end = out[start..]
            .find('>')
            .map_or(out.len(), |found| start + found + 1);
        let tag = out[start..tag_end].to_owned();
        let fixed = with_attribute(&tag, "count", &count.to_string());
        out.replace_range(start..tag_end, &fixed);
    }
    out
}

#[cfg(test)]
mod tests {
    use sheetrs_formula::{Axis, Edit};

    use super::adjust;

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
    fn column_widths_move_with_the_columns() {
        let text = r#"<cols><col min="1" max="1" width="5"/><col min="2" max="4" width="9"/><col min="6" max="6" width="7"/></cols>"#;
        assert_eq!(
            columns(text, 1, 2),
            r#"<cols><col min="1" max="1" width="5"/><col min="2" max="2" width="9"/><col min="4" max="4" width="7"/></cols>"#
        );
    }

    #[test]
    fn the_cols_whose_columns_are_all_deleted_go() {
        let text = r#"<sheetFormatPr/><cols><col min="2" max="3" width="9"/></cols><sheetData"#;
        assert_eq!(columns(text, 1, 2), r"<sheetFormatPr/><sheetData");
    }

    #[test]
    fn merged_cells_move_shrink_and_go() {
        let text = r#"<mergeCells count="3"><mergeCell ref="A1:C1"/><mergeCell ref="B2:B3"/><mergeCell ref="D4:E4"/></mergeCells>"#;
        assert_eq!(
            rows(text, 1, 2),
            r#"<mergeCells count="2"><mergeCell ref="A1:C1"/><mergeCell ref="D2:E2"/></mergeCells>"#
        );
        assert_eq!(
            columns(text, 1, 1),
            r#"<mergeCells count="2"><mergeCell ref="A1:B1"/><mergeCell ref="C4:D4"/></mergeCells>"#
        );
    }

    #[test]
    fn validations_and_hyperlinks_follow_and_their_formulas_are_written_again() {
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

    #[test]
    fn a_merged_cell_with_the_insertion_point_inside_grows_and_one_before_it_moves() {
        let text = r#"<mergeCells count="2"><mergeCell ref="E10:F11"/><mergeCell ref="E14:F14"/></mergeCells>"#;
        assert_eq!(
            inserted(text, Axis::Rows, 10, 1),
            r#"<mergeCells count="2"><mergeCell ref="E10:F12"/><mergeCell ref="E15:F15"/></mergeCells>"#
        );
        assert_eq!(
            inserted(text, Axis::Rows, 9, 1),
            r#"<mergeCells count="2"><mergeCell ref="E11:F12"/><mergeCell ref="E15:F15"/></mergeCells>"#
        );
        assert_eq!(
            inserted(text, Axis::Rows, 11, 1),
            r#"<mergeCells count="2"><mergeCell ref="E10:F11"/><mergeCell ref="E15:F15"/></mergeCells>"#
        );
        assert_eq!(
            inserted(text, Axis::Columns, 5, 1),
            r#"<mergeCells count="2"><mergeCell ref="E10:G11"/><mergeCell ref="E14:G14"/></mergeCells>"#
        );
    }

    #[test]
    fn the_run_of_columns_at_the_insertion_point_grows() {
        let text = r#"<cols><col min="1" max="1" width="5"/><col min="2" max="3" width="9"/><col min="5" max="5" width="7"/></cols>"#;
        assert_eq!(
            inserted(text, Axis::Columns, 1, 2),
            r#"<cols><col min="1" max="1" width="5"/><col min="2" max="5" width="9"/><col min="7" max="7" width="7"/></cols>"#
        );
        assert_eq!(
            inserted(text, Axis::Columns, 3, 1),
            r#"<cols><col min="1" max="1" width="5"/><col min="2" max="3" width="9"/><col min="6" max="6" width="7"/></cols>"#
        );
    }

    #[test]
    fn an_element_whose_cells_are_all_deleted_is_dropped() {
        let text = r#"<hyperlinks><hyperlink ref="B2"/><hyperlink ref="C3"/></hyperlinks>"#;
        assert_eq!(
            rows(text, 1, 1),
            r#"<hyperlinks><hyperlink ref="C2"/></hyperlinks>"#
        );
    }

    #[test]
    fn the_formulas_of_the_elements_are_written_again_and_the_rest_stays() {
        let text = r"<x><formula>S1!A1&gt;0</formula><formula1>1</formula1><formula2/><other>S1</other></x>";
        let renamed = super::rewrite_formulas(text, &|formula| formula.replace("S1", "S2"));
        assert_eq!(
            renamed,
            r"<x><formula>S2!A1&gt;0</formula><formula1>1</formula1><formula2/><other>S1</other></x>"
        );
        let element = r#"<definedName name="n" hidden="1">S1!$A$1&amp;"&lt;"</definedName>"#;
        assert_eq!(
            super::rewrite_element_text(element, &|formula| formula.replace("S1", "S2")),
            r#"<definedName name="n" hidden="1">S2!$A$1&amp;"&lt;"</definedName>"#
        );
    }
}
