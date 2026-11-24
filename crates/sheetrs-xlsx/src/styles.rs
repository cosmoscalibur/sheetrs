//! The styles part that the writer makes from the number formats of the workbook.

use std::fmt::Write as _;
use std::sync::Arc;

use sheetrs_io::built_in_number_format;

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

/// The styles part of a package whose cell styles have the number formats `formats`, in the order
/// of the styles; the style 0 is `General` whether `formats` says so or not.
pub(crate) fn part(formats: &[Arc<str>]) -> String {
    let mut defined: Vec<&str> = Vec::new();
    let mut xfs = String::new();
    let general: Arc<str> = Arc::from("General");
    let list = if formats.is_empty() {
        std::slice::from_ref(&general)
    } else {
        formats
    };
    for code in list {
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

    #[test]
    fn formats_become_ids() {
        let formats: Vec<Arc<str>> = ["General", "0.00", "yyyy\"x\"", "yyyy\"x\"", "0.0"]
            .into_iter()
            .map(Arc::from)
            .collect();
        let text = part(&formats);
        assert!(text.contains(r#"<numFmts count="2">"#), "{text}");
        assert!(text.contains(r#"numFmtId="164" formatCode="yyyy&quot;x&quot;""#));
        assert!(text.contains(r#"<cellXfs count="5">"#));
        assert!(text.contains(r#"<xf numFmtId="2" "#));
    }
}
