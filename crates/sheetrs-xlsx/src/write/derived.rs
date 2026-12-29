//! The changes of the styles part of a package: the number format codes as `LibreOffice` writes
//! them, the cell formats of the merged ranges, and one format for each style of the model past
//! the last one of the package, in their order, so that the number of a style is that of its format.

use std::borrow::Cow;
use std::collections::{BTreeMap, HashMap};

use sheetrs_core::{CellPos, CellStyle, Workbook};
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
    let written = escaped(code);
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

/// The code that `LibreOffice` writes for the format `code`, which it shows as `code` does: a code
/// that is not built in has its literals merged (see [`sheetrs_io::merge_format_literals`]).
pub(crate) fn written_code(code: &str) -> Cow<'_, str> {
    if built_in_id(code).is_some() {
        Cow::Borrowed(code)
    } else {
        sheetrs_io::merge_format_literals(code)
    }
}

/// The styles part `xml` with the number format codes as [`written_code`] gives them, or `None`
/// when they all are.
fn with_written_codes(xml: &str, prefix: &str) -> Option<String> {
    let found = elements(xml, &format!("{prefix}numFmt"));
    let mut out = xml.to_owned();
    // From the last one, so that the places of those before stay.
    for element in found.into_iter().rev() {
        let Some((held, range)) = attribute(&xml[element.clone()], "formatCode") else {
            continue;
        };
        let Ok(code) = quick_xml::escape::unescape(held) else {
            continue;
        };
        if let Cow::Owned(written) = written_code(&code) {
            let place = element.start + range.start..element.start + range.end;
            out.replace_range(place, &escaped(&written));
        }
    }
    (out != xml).then_some(out)
}

/// `code` as the value of an attribute between double quotes.
fn escaped(code: &str) -> String {
    code.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('"', "&quot;")
}

/// The cells past which a merged range keeps the formats it has: a range of whole columns or rows
/// would be written cell by cell.
const MAX_MERGED_CELLS: u64 = 1 << 20;

/// The cell formats that the cells of merged ranges take, by sheet.
pub(super) type Merged = Vec<BTreeMap<CellPos, u32>>;

/// The styles part `xml` with the codes of its number formats as `LibreOffice` writes them, a cell
/// format for each style of `workbook` past its last one and those of the merged ranges, or `None`
/// when it stays as it is; and the formats that the cells of the merged ranges take. The format of
/// a derived style is that of its base with the number format of the style (see
/// [`Workbook::derived_style`]).
pub(super) fn styles_part(xml: &str, workbook: &Workbook) -> (Option<String>, Merged) {
    let prefix = prefix_of(xml);
    let written = with_written_codes(xml, prefix);
    let current = written.as_deref().unwrap_or(xml);
    let mut styled = added_formats(current, prefix, workbook).or(written);
    let mut merged_xml = styled.as_deref().unwrap_or(xml).to_owned();
    let merged = merged_formats(&mut merged_xml, prefix, workbook).unwrap_or_default();
    if merged_xml != xml {
        styled = Some(merged_xml);
    }
    (styled, merged)
}

/// The place of `element` in the list `list` of `held`, which it is added to when it is not there.
fn place_in(held: &mut Vec<String>, element: String) -> usize {
    held.iter()
        .position(|known| *known == element)
        .unwrap_or_else(|| {
            held.push(element);
            held.len() - 1
        })
}

/// The element `name` of `xml`, or an empty one.
fn child(xml: &str, prefix: &str, name: &str) -> String {
    elements(xml, &format!("{prefix}{name}"))
        .into_iter()
        .next()
        .map_or_else(String::new, |found| xml[found].to_owned())
}

/// The border that a merged range takes: the left and top of `first`, the border of its first
/// cell, the right of `right`, that of its last cell of the first row, and the bottom of `bottom`,
/// that of its first cell of the last row.
fn outline(prefix: &str, first: &str, right: &str, bottom: &str) -> String {
    if first == right && first == bottom {
        return first.to_owned();
    }
    let tag = first.find('>').map_or(first, |end| &first[..end]);
    let tag = tag.trim_end_matches('/');
    let parts = [
        child(first, prefix, "left"),
        child(first, prefix, "start"),
        child(right, prefix, "right"),
        child(right, prefix, "end"),
        child(first, prefix, "top"),
        child(bottom, prefix, "bottom"),
        child(first, prefix, "diagonal"),
        child(first, prefix, "vertical"),
        child(first, prefix, "horizontal"),
    ]
    .concat();
    format!("{tag}>{parts}</{prefix}border>")
}

/// Gives each merged range of `workbook` the format that `LibreOffice` saves for it: that of its
/// first cell, outlined by the borders of its corners (see [`outline`]). The formats and borders
/// that are not there are added to `xml`.
fn merged_formats(xml: &mut String, prefix: &str, workbook: &Workbook) -> Option<Merged> {
    if workbook
        .sheets()
        .all(|sheet| sheet.merged_areas().is_empty())
    {
        return None;
    }
    let owned = |list: Vec<&str>| list.into_iter().map(str::to_owned).collect::<Vec<_>>();
    let mut xfs = owned(formats(xml, prefix, "cellXfs")?);
    let (_, open_end, close) = content_of(xml, &format!("{prefix}borders"))?;
    let list = &xml[open_end..close];
    let mut borders: Vec<String> = elements(list, &format!("{prefix}border"))
        .into_iter()
        .map(|found| list[found].to_owned())
        .collect();
    let (held_xfs, held_borders) = (xfs.len(), borders.len());
    let border_of = |xfs: &[String], number: usize| {
        attribute(&xfs[number], "borderId")
            .and_then(|(id, _)| id.parse::<usize>().ok())
            .unwrap_or(0)
    };
    let mut known = HashMap::new();
    let merged = workbook
        .sheets()
        .map(|sheet| {
            let mut taken = BTreeMap::new();
            for (first, last) in sheet.merged_areas() {
                let style = |row, col| {
                    sheet
                        .style_at(CellPos { row, col })
                        .and_then(|style| usize::try_from(style).ok())
                        .filter(|style| *style < held_xfs)
                        .unwrap_or(0)
                };
                let corners = (
                    style(first.row, first.col),
                    style(first.row, last.col),
                    style(last.row, first.col),
                );
                let number = *known.entry(corners).or_insert_with(|| {
                    let ids = [corners.0, corners.1, corners.2].map(|at| border_of(&xfs, at));
                    let [Some(own), Some(right), Some(bottom)] = ids.map(|id| borders.get(id))
                    else {
                        return corners.0;
                    };
                    let border = outline(prefix, own, right, bottom);
                    let id = if border == *own {
                        ids[0]
                    } else {
                        place_in(&mut borders, border)
                    };
                    let mut format = xfs[corners.0].clone();
                    if id != ids[0] {
                        set_attribute(&mut format, "borderId", &id.to_string());
                        set_attribute(&mut format, "applyBorder", "1");
                    }
                    place_in(&mut xfs, format)
                });
                let cells =
                    u64::from(last.row - first.row + 1) * u64::from(last.col - first.col + 1);
                if cells > MAX_MERGED_CELLS {
                    continue;
                }
                for row in first.row..=last.row {
                    for col in first.col..=last.col {
                        // A value without a style of its own is written without one, which
                        // reads as the format 0 whatever its row and column name.
                        if number != 0 || style(row, col) != 0 {
                            taken.insert(CellPos { row, col }, u32::try_from(number).unwrap_or(0));
                        }
                    }
                }
            }
            taken
        })
        .collect();
    append(xml, prefix, "cellXfs", "xf", &xfs[held_xfs..])?;
    append(xml, prefix, "borders", "border", &borders[held_borders..])?;
    Some(merged)
}

/// Adds `added` at the end of the list `list` of `xml`, whose items are `item`.
fn append(xml: &mut String, prefix: &str, list: &str, item: &str, added: &[String]) -> Option<()> {
    if !added.is_empty() {
        let (list, item) = (format!("{prefix}{list}"), format!("{prefix}{item}"));
        let (_, _, close) = content_of(xml, &list)?;
        xml.insert_str(close, &added.concat());
        recount(xml, &list, &item);
    }
    Some(())
}

/// The styles part `xml` with a cell format for each style of `workbook` past its last one, or
/// `None` when there is none.
fn added_formats(xml: &str, prefix: &str, workbook: &Workbook) -> Option<String> {
    let styles = workbook.cell_styles();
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
        let code = written_code(&code);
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

    #[test]
    fn the_cells_of_a_merged_range_take_the_format_of_the_first_outlined_by_its_corners() {
        let xml = concat!(
            r#"<styleSheet><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;$&quot;0"/></numFmts>"#,
            r#"<borders count="3"><border/><border><left style="thin"/><top/></border>"#,
            r#"<border><right style="dashed"/></border></borders>"#,
            r#"<cellXfs count="3"><xf borderId="0"/><xf numFmtId="164" borderId="1"/><xf borderId="2"/></cellXfs></styleSheet>"#,
        );
        let mut workbook = Workbook::new();
        workbook.sheet_builder("S1").finish();
        workbook.set_cell_styles(vec![CellStyle::default(); 3]);
        let pos = |row, col| CellPos { row, col };
        workbook.set_cell_style(0, pos(0, 0), 1);
        workbook.set_cell_style(0, pos(0, 1), 2);
        let added = workbook.add_merged_areas(0, [(pos(0, 0), pos(1, 1))].into_iter());
        assert!(added.is_ok(), "{added:?}");
        let (written, merged) = super::styles_part(xml, &workbook);
        let written = written.unwrap_or_default();
        assert!(written.contains(r#"formatCode="\$0""#), "{written}");
        assert!(
            written
                .contains(r#"<border><left style="thin"/><right style="dashed"/><top/></border>"#),
            "{written}"
        );
        assert!(written.contains(r#"<borders count="4">"#), "{written}");
        assert!(written.contains(r#"<cellXfs count="4">"#), "{written}");
        let taken = merged
            .first()
            .map(|sheet| sheet.values().copied().collect::<Vec<_>>());
        assert_eq!(taken, Some(vec![3; 4]));
    }

    fn styles_part_only(xml: &str, workbook: &Workbook) -> Option<String> {
        super::styles_part(xml, workbook).0
    }

    #[test]
    fn a_merged_range_is_outlined_by_the_borders_of_its_corners() {
        let first = r#"<border><left style="thin"/><right style="medium"/><top/><bottom style="double"/><diagonal/></border>"#;
        let right = r#"<border><left/><right style="dashed"/><top/><bottom/><diagonal/></border>"#;
        assert_eq!(
            outline("", first, right, "<border/>"),
            r#"<border><left style="thin"/><right style="dashed"/><top/><diagonal/></border>"#
        );
    }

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
        let xml = styles_part_only(PART, &workbook).expect("a new format");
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
        let xml = styles_part_only(PART, &workbook).expect("a new format");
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
        let xml = styles_part_only(&part, &workbook).expect("a new format");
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
        let xml = styles_part_only(PART, &workbook).expect("a new format");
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
        let xml = styles_part_only(&part, &workbook).expect("a new format");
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
        let xml = styles_part_only(&part, &workbook).expect("a new format");
        assert!(xml.contains("<x:cellXfs count=\"3\">"), "{xml}");
        assert!(xml.contains("<x:numFmts count=\"1\"><x:numFmt "), "{xml}");
    }

    #[test]
    fn a_part_without_new_styles_is_left_as_it_is() {
        assert!(styles_part_only(PART, &read()).is_none());
    }
}
