//! The styles part that the writer makes from the number formats of the workbook.

use sheetrs_core::CellStyle;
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

/// The styles part of a package whose cell styles are `styles`, in their order, with their number
/// formats; the style 0 is `General` whether `styles` says so or not.
pub(crate) fn part(styles: &[CellStyle]) -> String {
    let mut defined: Vec<&str> = Vec::new();
    let mut xfs = String::new();
    let general = [CellStyle::default()];
    let list = if styles.is_empty() {
        &general[..]
    } else {
        styles
    };
    for code in list.iter().map(|style| &style.number_format) {
        let id = built_in_id(code).unwrap_or_else(|| {
            let index = defined.iter().position(|known| known == &&**code);
            let index = index.unwrap_or_else(|| {
                defined.push(code);
                defined.len() - 1
            });
            FIRST_CUSTOM_ID + u32::try_from(index).unwrap_or(0)
        });
        let _ = write!(
            xfs,
            r#"<xf numFmtId="{id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>"#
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
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{numbers}<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{}">{xfs}</cellXfs></styleSheet>"#,
        list.len()
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    fn part_of_the_formats() -> String {
        let formats: Vec<CellStyle> = ["General", "0.00", "yyyy\"x\"", "yyyy\"x\"", "0.0"]
            .into_iter()
            .map(CellStyle::with_format)
            .collect();
        part(&formats)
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
