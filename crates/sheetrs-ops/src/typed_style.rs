//! The style that a cell of the General format takes with the number format of what is typed into
//! it: the one the cell has, with that format. In the package of an XLSX workbook it is added to
//! the styles part, after the one it is made from.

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
fn format_number(xml: &mut String, code: &str) -> Option<u32> {
    let written = escaped(code);
    let mut next = FIRST_DEFINED_FORMAT;
    for found in spans(xml, "numFmt") {
        let element = &xml[found];
        let number = attribute(element, "numFmtId")?.0.parse::<u32>().ok()?;
        if attribute(element, "formatCode").is_some_and(|(held, _)| held == written) {
            return Some(number);
        }
        next = next.max(number + 1);
    }
    let element = format!("<numFmt numFmtId=\"{next}\" formatCode=\"{written}\"/>");
    if let Some((_, _, close)) = content_of(xml, "numFmts") {
        xml.insert_str(close, &element);
        recount(xml, "numFmts", "numFmt");
    } else {
        // The formats go before the fonts, which every styles part that has formats has after them.
        let at = xml.find("<fonts")?;
        xml.insert_str(at, &format!("<numFmts count=\"1\">{element}</numFmts>"));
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

/// Gives the cell at `pos` of the sheet at index `sheet` the number format `code` when it has the
/// General one. A package other than XLSX keeps its styles as they are.
pub(crate) fn give_format(workbook: &mut Workbook, sheet: usize, pos: CellPos, code: &str) {
    let base = workbook
        .sheets()
        .nth(sheet)
        .and_then(|view| view.style_at(pos))
        .unwrap_or(0);
    let held = workbook.cell_styles().get(base as usize);
    if held.is_some_and(|style| &*style.number_format != "General") {
        return;
    }
    let style = CellStyle {
        number_format: code.into(),
        ..held.cloned().unwrap_or_default()
    };
    let number = match workbook.opaque() {
        None => Some(workbook.style_for(style)),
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
        Some(_) => None,
    };
    if let Some(number) = number {
        workbook.set_cell_style(sheet, pos, number);
    }
}
