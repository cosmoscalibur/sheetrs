//! The cell formats that the styles of the model add to those of the package: one for each style
//! past its last one, in their order, so that the number of a style is that of its format.

use sheetrs_core::{CellStyle, Workbook};
use sheetrs_ops::{xml_attribute as attribute, xml_elements as elements};

use crate::styles::{FIRST_CUSTOM_ID, built_in_id};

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
    let count = elements(&xml[open_end..close], item).len().to_string();
    if let Some((_, range)) = attribute(&xml[start..open_end], "count") {
        xml.replace_range(start + range.start..start + range.end, &count);
    }
}

/// The prefix, with its colon, of the names of the elements of the styles part `xml`, which some
/// producers give them.
fn prefix_of(xml: &str) -> &str {
    let Some(name) = xml.find("styleSheet") else {
        return "";
    };
    let start = xml[..name].rfind('<').map_or(name, |at| at + 1);
    &xml[start..name]
}

/// The number of the format `code` in the styles part `xml`, which is defined when it is not. A
/// part can give an id of a built-in format another code, so its own formats are looked at first;
/// those of the conditional formats (`<dxfs>`) are of their own and are not.
fn format_number(xml: &mut String, prefix: &str, code: &str) -> Option<u32> {
    let written = code
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('"', "&quot;");
    let (lists, items) = (format!("{prefix}numFmts"), format!("{prefix}numFmt"));
    let built_in = built_in_id(code);
    let mut taken = false;
    let mut next = FIRST_CUSTOM_ID;
    let list = elements(xml, &lists).into_iter().next();
    for found in list
        .iter()
        .flat_map(|list| elements(&xml[list.clone()], &items))
    {
        let element = &xml[list.as_ref()?.clone()][found];
        let number = attribute(element, "numFmtId")?.0.parse::<u32>().ok()?;
        if attribute(element, "formatCode").is_some_and(|(held, _)| held == written) {
            return Some(number);
        }
        taken |= Some(number) == built_in;
        next = next.max(number + 1);
    }
    if let Some(number) = built_in
        && !taken
    {
        return Some(number);
    }
    let element = format!("<{items} numFmtId=\"{next}\" formatCode=\"{written}\"/>");
    let alone = format!("<{lists} count=\"1\">{element}</{lists}>");
    let close = format!("</{lists}>");
    match list {
        Some(list) if xml[list.clone()].ends_with(&close) => {
            xml.insert_str(list.end - close.len(), &element);
            recount(xml, &lists, &items);
        }
        // An empty list that is one tag.
        Some(list) => xml.replace_range(list, &alone),
        // The formats go first, before the fonts.
        None => {
            let at = xml
                .find(&format!("<{prefix}fonts"))
                .or_else(|| xml.find(&format!("<{prefix}cellStyleXfs")))
                .or_else(|| xml.find(&format!("<{prefix}cellXfs")))?;
            xml.insert_str(at, &alone);
        }
    }
    Some(next)
}

/// Gives the `xf` element `element` the attribute `name` with `value`.
fn set_attribute(element: &mut String, name: &str, value: &str) {
    if let Some((_, range)) = attribute(element, name) {
        element.replace_range(range, value);
    } else {
        let at = element
            .find(|c: char| c.is_ascii_whitespace() || matches!(c, '/' | '>'))
            .unwrap_or(element.len());
        element.insert_str(at, &format!(" {name}=\"{value}\""));
    }
}

/// The formats of the list `name` of `xml`.
fn formats<'x>(xml: &'x str, prefix: &str, name: &str) -> Option<Vec<&'x str>> {
    let (_, open_end, close) = content_of(xml, &format!("{prefix}{name}"))?;
    let list = &xml[open_end..close];
    Some(
        elements(list, &format!("{prefix}xf"))
            .into_iter()
            .map(|found| &list[found])
            .collect(),
    )
}

/// The entry of `cellStyleXfs` that the built-in style `Normal` names, as an entry of `cellXfs`
/// based on it.
fn normal_format(xml: &str, prefix: &str) -> Option<String> {
    let number = |element: &str, name| attribute(element, name)?.0.parse::<usize>().ok();
    let entry = elements(xml, &format!("{prefix}cellStyle"))
        .into_iter()
        .map(|found| &xml[found])
        .find(|element| number(element, "builtinId") == Some(0))
        .and_then(|element| number(element, "xfId"))?;
    let mut element = (*formats(xml, prefix, "cellStyleXfs")?.get(entry)?).to_owned();
    set_attribute(&mut element, "xfId", &entry.to_string());
    if element.contains(&format!("<{prefix}protection")) {
        set_attribute(&mut element, "applyProtection", "1");
    }
    Some(element)
}

/// The styles part `xml` with a cell format for each style of `workbook` past its last one, or
/// `None` when there is none. The format of a derived style is that of its base with the number
/// format of the style (see [`Workbook::derived_style`]).
pub(super) fn styles_part(xml: &str, workbook: &Workbook) -> Option<String> {
    let styles = workbook.cell_styles();
    let prefix = prefix_of(xml);
    let held = formats(xml, prefix, "cellXfs")?.len();
    if styles.len() <= held {
        return None;
    }
    let locale = workbook.document_locale();
    let mut xml = xml.to_owned();
    for (number, style) in styles.iter().enumerate().skip(held) {
        let base = u32::try_from(number)
            .ok()
            .and_then(|number| workbook.style_base(number))
            .unwrap_or(Some(0));
        let code = sheetrs_io::xlsx_number_format(&style.number_format, &locale);
        let id = format_number(&mut xml, prefix, &code)?;
        let list = formats(&xml, prefix, "cellXfs")?;
        let normal = (base.is_none() && *workbook.default_cell_style() != CellStyle::default())
            .then(|| normal_format(&xml, prefix))
            .flatten();
        let mut format = if let Some(format) = normal {
            format
        } else {
            (*list.get(base.unwrap_or(0) as usize)?).to_owned()
        };
        set_attribute(&mut format, "numFmtId", &id.to_string());
        set_attribute(&mut format, "applyNumberFormat", "1");
        let (_, _, close) = content_of(&xml, &format!("{prefix}cellXfs"))?;
        xml.insert_str(close, &format);
    }
    recount(
        &mut xml,
        &format!("{prefix}cellXfs"),
        &format!("{prefix}xf"),
    );
    Some(xml)
}

#[cfg(test)]
mod tests {
    use super::*;

    const PART: &str = concat!(
        "<styleSheet><fonts count=\"1\"/><cellStyleXfs count=\"1\"><xf numFmtId=\"0\">",
        "<protection locked=\"0\"/></xf></cellStyleXfs><cellXfs count=\"2\"><xf numFmtId=\"0\"/>",
        "<xf numFmtId=\"0\" fontId=\"3\" borderId=\"2\"><alignment horizontal=\"center\"/></xf></cellXfs>",
        "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>",
        "<dxfs><dxf><numFmt numFmtId=\"170\" formatCode=\"0.000\"/></dxf></dxfs></styleSheet>"
    );

    /// A workbook with the two styles of `PART`, both of which the model reads as the same one.
    fn read() -> Workbook {
        let mut workbook = Workbook::new();
        workbook.set_cell_styles(vec![CellStyle::default(), CellStyle::default()]);
        workbook
    }

    #[test]
    fn a_derived_style_keeps_the_font_the_borders_and_the_alignment_of_its_base() {
        let mut workbook = read();
        assert_eq!(workbook.derived_style(Some(1), "#,##0"), 2);
        let xml = styles_part(PART, &workbook).expect("a new format");
        assert!(xml.contains("<cellXfs count=\"3\">"), "{xml}");
        assert!(
            xml.contains(
                "<xf applyNumberFormat=\"1\" numFmtId=\"3\" fontId=\"3\" borderId=\"2\">\
                 <alignment horizontal=\"center\"/></xf></cellXfs>"
            ) || xml.contains(
                "<xf numFmtId=\"3\" applyNumberFormat=\"1\" fontId=\"3\" borderId=\"2\">\
                 <alignment horizontal=\"center\"/></xf></cellXfs>"
            ),
            "{xml}"
        );
    }

    #[test]
    fn a_format_of_a_conditional_format_is_not_taken_for_that_of_a_cell() {
        let mut workbook = read();
        workbook.derived_style(Some(0), "0.000");
        let xml = styles_part(PART, &workbook).expect("a new format");
        assert!(
            xml.contains("<numFmts count=\"1\"><numFmt numFmtId=\"164\""),
            "{xml}"
        );
    }

    #[test]
    fn an_empty_list_of_formats_of_one_tag_is_filled() {
        let mut workbook = read();
        workbook.derived_style(Some(0), "0.000");
        let part = PART.replace("<fonts", "<numFmts count=\"0\"/><fonts");
        let xml = styles_part(&part, &workbook).expect("a new format");
        assert_eq!(xml.matches("<numFmts").count(), 1, "{xml}");
    }

    #[test]
    fn a_style_derived_from_the_default_one_is_made_from_normal() {
        let mut workbook = read();
        workbook.set_default_cell_style(CellStyle {
            protection: sheetrs_core::CellProtection {
                locked: false,
                formula_hidden: false,
            },
            ..CellStyle::default()
        });
        workbook.derived_style(None, "0%");
        let xml = styles_part(PART, &workbook).expect("a new format");
        assert!(
            xml.contains("<protection locked=\"0\"/></xf></cellXfs>"),
            "{xml}"
        );
    }

    #[test]
    fn a_built_in_id_that_the_part_gives_another_code_is_not_taken() {
        let mut workbook = read();
        workbook.derived_style(Some(0), "0%");
        let part = PART.replace(
            "<fonts",
            "<numFmts count=\"1\"><numFmt numFmtId=\"9\" formatCode=\"0.0\"/></numFmts><fonts",
        );
        let xml = styles_part(&part, &workbook).expect("a new format");
        assert!(xml.contains("numFmtId=\"164\" formatCode=\"0%\""), "{xml}");
    }

    #[test]
    fn a_part_whose_names_have_a_prefix_takes_the_new_format() {
        let mut workbook = read();
        workbook.derived_style(Some(1), "0.000");
        let part = PART
            .replace("</dxfs>", "")
            .replace(
                "<dxfs><dxf><numFmt numFmtId=\"170\" formatCode=\"0.000\"/></dxf>",
                "",
            )
            .replace("</", "</x:")
            .replace('<', "<x:")
            .replace("<x:/x:", "</x:");
        let xml = styles_part(&part, &workbook).expect("a new format");
        assert!(xml.contains("<x:cellXfs count=\"3\">"), "{xml}");
        assert!(xml.contains("<x:numFmts count=\"1\"><x:numFmt "), "{xml}");
    }

    #[test]
    fn a_part_without_new_styles_is_left_as_it_is() {
        assert!(styles_part(PART, &read()).is_none());
    }
}
