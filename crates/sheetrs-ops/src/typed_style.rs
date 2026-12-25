//! The style that a cell of the General format takes with the number format of what is typed into
//! it: the one the cell has, with that format. In the package of an XLSX workbook it is added to
//! the styles part, after the one it is made from.

use std::collections::HashMap;

use sheetrs_core::{CellPos, CellStyle, PackageFormat, Workbook};

use crate::notes::{attribute, spans};

const STYLES: &str = "xl/styles.xml";
/// The first number of a format that a package defines.
const FIRST_DEFINED_FORMAT: u32 = 164;

fn escaped(code: &str) -> String {
    code.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('"', "&quot;")
}

/// The place of the content of the element `name` of `xml`, and of its start tag.
fn content_of(xml: &str, name: &str) -> Option<(usize, usize, usize)> {
    let start = xml.find(&format!("<{name}"))?;
    let open_end = start + xml[start..].find('>')? + 1;
    let close = xml[start..].find(&format!("</{name}>"))? + start;
    Some((start, open_end, close))
}

/// Sets the `count` of the element `name` to the number of its `items`.
fn recount(xml: &mut String, name: &str, item: &str) {
    let Some((start, open_end, close)) = content_of(xml, name) else {
        return;
    };
    let count = spans(&xml[open_end..close], item).len().to_string();
    if let Some((_, range)) = attribute(&xml[start..open_end], "count") {
        xml.replace_range(start + range.start..start + range.end, &count);
    }
}

/// The number of the format `code` in the styles part `xml`, which is defined when it is not.
/// The formats of the conditional formats (`<dxfs>`) are of their own and are not looked at.
fn format_number(xml: &mut String, code: &str) -> Option<u32> {
    let written = escaped(code);
    let mut next = FIRST_DEFINED_FORMAT;
    let list = spans(xml, "numFmts").into_iter().next();
    for found in list
        .iter()
        .flat_map(|list| spans(&xml[list.clone()], "numFmt"))
    {
        let element = &xml[list.as_ref()?.clone()][found];
        let number = attribute(element, "numFmtId")?.0.parse::<u32>().ok()?;
        if attribute(element, "formatCode").is_some_and(|(held, _)| held == written) {
            return Some(number);
        }
        next = next.max(number + 1);
    }
    let element = format!("<numFmt numFmtId=\"{next}\" formatCode=\"{written}\"/>");
    let alone = format!("<numFmts count=\"1\">{element}</numFmts>");
    match list {
        Some(list) if xml[list.clone()].ends_with("</numFmts>") => {
            xml.insert_str(list.end - "</numFmts>".len(), &element);
            recount(xml, "numFmts", "numFmt");
        }
        // An empty list that is one tag.
        Some(list) => xml.replace_range(list, &alone),
        // The formats go before the fonts, which every styles part that has formats has after them.
        None => {
            let at = xml.find("<fonts")?;
            xml.insert_str(at, &alone);
        }
    }
    Some(next)
}

/// The index of the cell format of the styles part `xml` that is the one at `base` with the number
/// format `code`, which is added when there is none.
fn cell_format(xml: &mut String, base: usize, code: &str) -> Option<usize> {
    let number = format_number(xml, code)?;
    let (_, open_end, close) = content_of(xml, "cellXfs")?;
    let list: Vec<&str> = spans(&xml[open_end..close], "xf")
        .into_iter()
        .map(|found| &xml[open_end..close][found])
        .collect();
    let mut wanted = (*list.get(base)?).to_owned();
    for (name, value) in [
        ("numFmtId", number.to_string()),
        ("applyNumberFormat", "1".to_owned()),
    ] {
        match attribute(&wanted, name) {
            Some((_, range)) => wanted.replace_range(range, &value),
            None => wanted.insert_str("<xf".len(), &format!(" {name}=\"{value}\"")),
        }
    }
    if let Some(found) = list.iter().position(|xf| **xf == wanted) {
        return Some(found);
    }
    let added = list.len();
    xml.insert_str(close, &wanted);
    recount(xml, "cellXfs", "xf");
    Some(added)
}

/// The styles that the formats of what is typed have given, by the style they were made from and
/// the format: the package is read and written once for each, not once for each cell.
pub(crate) type Given = HashMap<(u32, String), Option<u32>>;

/// Gives the cell at `pos` of the sheet at index `sheet` the number format `code` when it has the
/// General one.
pub(crate) fn give_format(
    workbook: &mut Workbook,
    given: &mut Given,
    sheet: usize,
    pos: CellPos,
    code: &str,
) {
    let own = workbook
        .sheets()
        .nth(sheet)
        .and_then(|view| view.style_at(pos));
    let base = own.unwrap_or_else(|| {
        let default = workbook.default_cell_style().clone();
        if default == CellStyle::default() {
            0
        } else {
            workbook.style_for(default)
        }
    });
    let held = workbook.cell_styles().get(base as usize);
    if held.is_some_and(|style| &*style.number_format != "General") {
        return;
    }
    let number = *given
        .entry((base, code.to_owned()))
        .or_insert_with(|| with_format(workbook, base, code));
    if let Some(number) = number {
        workbook.set_cell_style(sheet, pos, number);
    }
}

/// The number of the style that is the one numbered `base` with the number format `code`.
fn with_format(workbook: &mut Workbook, base: u32, code: &str) -> Option<u32> {
    let style = CellStyle {
        number_format: code.into(),
        ..workbook
            .cell_styles()
            .get(base as usize)
            .cloned()
            .unwrap_or_default()
    };
    match workbook.opaque() {
        Some(package) if package.format == PackageFormat::Xlsx => {
            let mut package = package.clone();
            let index = package
                .parts
                .iter_mut()
                .find(|part| part.name == STYLES)
                .and_then(|part| {
                    let mut xml = String::from_utf8(part.bytes.clone()).ok()?;
                    let index = cell_format(&mut xml, base as usize, code)?;
                    part.bytes = xml.into_bytes();
                    u32::try_from(index).ok()
                });
            index.inspect(|&index| {
                workbook.set_opaque(package);
                if index as usize >= workbook.cell_styles().len() {
                    workbook.add_cell_style(style);
                }
            })
        }
        // The other writers take the styles from the model.
        _ => Some(workbook.style_for(style)),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The styles part with the list of formats `formats` after `0%` is given to its only style.
    fn given(formats: &str) -> String {
        let mut xml = format!(
            "<styleSheet>{formats}<fonts count=\"1\"/><cellXfs count=\"1\"><xf numFmtId=\"0\"/></cellXfs>\
             <dxfs><dxf><numFmt numFmtId=\"170\" formatCode=\"0.000\"/></dxf></dxfs></styleSheet>"
        );
        cell_format(&mut xml, 0, "0.000").expect("a style");
        xml
    }

    #[test]
    fn a_format_of_a_conditional_format_is_not_taken_for_that_of_a_cell() {
        let xml = given("");
        assert!(
            xml.contains("<numFmts count=\"1\"><numFmt numFmtId=\"164\""),
            "{xml}"
        );
    }

    #[test]
    fn an_empty_list_of_formats_of_one_tag_is_filled() {
        let xml = given("<numFmts count=\"0\"/>");
        assert_eq!(xml.matches("<numFmts").count(), 1, "{xml}");
    }

    #[test]
    fn a_typed_format_keeps_the_protection_of_the_default_style() {
        let mut workbook = Workbook::new();
        workbook.set_default_cell_style(CellStyle {
            protection: sheetrs_core::CellProtection {
                locked: false,
                formula_hidden: false,
            },
            ..CellStyle::default()
        });
        workbook.sheet_builder("S1").finish();
        let pos = CellPos { row: 0, col: 0 };
        give_format(&mut workbook, &mut Given::new(), 0, pos, "0%");
        assert_eq!(workbook.number_format_of(0, pos), "0%");
        assert!(!workbook.protection_of(0, pos).locked);
    }
}
