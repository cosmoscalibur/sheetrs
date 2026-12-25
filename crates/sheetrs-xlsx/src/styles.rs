//! The styles part that the writer makes from the cell styles of the workbook.

use sheetrs_core::{CellProtection, CellStyle, ConditionalStyle, Rgb};
use sheetrs_io::built_in_number_format;
use std::fmt::Write as _;

/// The first `numFmtId` of a format that the package defines.
const FIRST_CUSTOM_ID: u32 = 164;
/// How many built-in formats the format ids 0 to 49 name.
const BUILT_IN_COUNT: u32 = 50;

/// The `numFmtId` of the format whose code is `code` when it is a built-in one.
fn built_in_id(code: &str) -> Option<u32> {
    (0..BUILT_IN_COUNT).find(|id| built_in_number_format(*id) == Some(code))
}

fn escape(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

/// The place of `color` among `colors`, which it joins when it is not there.
fn place_of(colors: &mut Vec<Rgb>, color: Rgb) -> usize {
    colors
        .iter()
        .position(|known| *known == color)
        .unwrap_or_else(|| {
            colors.push(color);
            colors.len() - 1
        })
}

/// The styles part of a package whose cell styles are `styles`, in their order, with their number
/// formats, protections and colors; the style 0 is `General` whether `styles` says so or not.
pub(crate) fn part(styles: &[CellStyle], differential: &[&ConditionalStyle]) -> String {
    let mut defined: Vec<&str> = Vec::new();
    let mut xfs = String::new();
    let general = [CellStyle::default()];
    let list = if styles.is_empty() {
        &general[..]
    } else {
        styles
    };
    let mut fonts: Vec<Rgb> = Vec::new();
    let mut fills: Vec<Rgb> = Vec::new();
    for style in list {
        let code = &style.number_format;
        let id = built_in_id(code).unwrap_or_else(|| {
            let index = defined.iter().position(|known| known == &&**code);
            let index = index.unwrap_or_else(|| {
                defined.push(code);
                defined.len() - 1
            });
            FIRST_CUSTOM_ID + u32::try_from(index).unwrap_or(0)
        });
        // The font 0 and the fills 0 and 1 are those of a style without colors.
        let font = style
            .font_color
            .map_or(0, |color| 1 + place_of(&mut fonts, color));
        let fill = style
            .background
            .map_or(0, |color| 2 + place_of(&mut fills, color));
        let _ = write!(
            xfs,
            r#"<xf numFmtId="{id}" fontId="{font}" fillId="{fill}" borderId="0" xfId="0" applyNumberFormat="1""#
        );
        if font > 0 {
            xfs.push_str(r#" applyFont="1""#);
        }
        if fill > 0 {
            xfs.push_str(r#" applyFill="1""#);
        }
        let protection = style.protection;
        if protection == CellProtection::default() {
            xfs.push_str("/>");
        } else {
            let _ = write!(
                xfs,
                r#" applyProtection="1"><protection locked="{}" hidden="{}"/></xf>"#,
                u8::from(protection.locked),
                u8::from(protection.formula_hidden)
            );
        }
    }
    let mut font_list = String::from(r#"<font><sz val="11"/><name val="Calibri"/></font>"#);
    for color in &fonts {
        let _ = write!(
            font_list,
            r#"<font><sz val="11"/><color rgb="FF{:06X}"/><name val="Calibri"/></font>"#,
            color.0
        );
    }
    let mut fill_list = String::from(
        r#"<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>"#,
    );
    for color in &fills {
        let _ = write!(
            fill_list,
            r#"<fill><patternFill patternType="solid"><fgColor rgb="FF{:06X}"/><bgColor indexed="64"/></patternFill></fill>"#,
            color.0
        );
    }
    let mut numbers = String::new();
    if !defined.is_empty() {
        let _ = write!(numbers, r#"<numFmts count="{}">"#, defined.len());
        for (index, code) in defined.iter().enumerate() {
            let _ = write!(
                numbers,
                r#"<numFmt numFmtId="{}" formatCode="{}"/>"#,
                FIRST_CUSTOM_ID + u32::try_from(index).unwrap_or(0),
                escape(code)
            );
        }
        numbers.push_str("</numFmts>");
    }
    let dxfs = differential_styles(differential);
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{numbers}<fonts count="{}">{font_list}</fonts><fills count="{}">{fill_list}</fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{}">{xfs}</cellXfs>{dxfs}</styleSheet>"#,
        fonts.len() + 1,
        fills.len() + 2,
        list.len()
    )
}

/// The `dxfs` element of the styles that conditional formats give, or nothing without styles.
/// The formats that they define are numbered from [`FIRST_CUSTOM_ID`] on their own, as each
/// `dxf` holds the code with its number.
fn differential_styles(styles: &[&ConditionalStyle]) -> String {
    if styles.is_empty() {
        return String::new();
    }
    let mut out = format!(r#"<dxfs count="{}">"#, styles.len());
    for (index, style) in (FIRST_CUSTOM_ID..).zip(styles) {
        out.push_str("<dxf>");
        if let Some(color) = style.font_color {
            let _ = write!(out, r#"<font><color rgb="FF{:06X}"/></font>"#, color.0);
        }
        if let Some(code) = &style.number_format {
            let id = built_in_id(code).unwrap_or(index);
            let _ = write!(
                out,
                r#"<numFmt numFmtId="{id}" formatCode="{}"/>"#,
                escape(code)
            );
        }
        if let Some(color) = style.background {
            let _ = write!(
                out,
                r#"<fill><patternFill><bgColor rgb="FF{:06X}"/></patternFill></fill>"#,
                color.0
            );
        }
        out.push_str("</dxf>");
    }
    out.push_str("</dxfs>");
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    fn part_of_the_formats() -> String {
        let formats: Vec<CellStyle> = ["General", "0.00", "yyyy\"x\"", "yyyy\"x\"", "0.0"]
            .into_iter()
            .map(CellStyle::with_format)
            .collect();
        part(&formats, &[])
    }

    #[test]
    fn formats_that_repeat_are_numbered_once() {
        let text = part_of_the_formats();
        assert!(text.contains(r#"<numFmts count="2">"#), "{text}");
    }

    #[test]
    fn a_custom_format_is_numbered_from_164() {
        let text = part_of_the_formats();
        assert!(
            text.contains(r#"numFmtId="164" formatCode="yyyy&quot;x&quot;""#),
            "{text}"
        );
    }

    #[test]
    fn each_style_has_an_xf() {
        let text = part_of_the_formats();
        assert!(text.contains(r#"<cellXfs count="5">"#), "{text}");
    }

    #[test]
    fn a_builtin_format_keeps_its_own_id() {
        let text = part_of_the_formats();
        assert!(text.contains(r#"<xf numFmtId="2" "#), "{text}");
    }
}
