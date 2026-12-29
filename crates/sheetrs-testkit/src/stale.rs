//! Packages whose formulas cache a number or a text that no formula gives, so that a result that is
//! still the cache after an operation was not calculated again.

use std::collections::BTreeMap;
use std::error::Error as StdError;
use std::fmt::Write as _;
use std::io::{Cursor, Write as _};

use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

use sheetrs_core::{CellPos, Value, Workbook};

use crate::case::CellValue;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// The number that a formula cached as a number holds in a package.
pub const CACHED_NUMBER: f64 = 7777.0;
/// The text that a formula cached as a text holds in a package.
pub const CACHED_TEXT: &str = "cached";

/// A cell of a sheet of a package.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Content<'a> {
    /// A constant number.
    Number(f64),
    /// A formula in the grammar of XLSX that caches [`CACHED_NUMBER`].
    Formula(&'a str),
    /// A formula in the grammar of XLSX that caches [`CACHED_TEXT`].
    TextFormula(&'a str),
    /// The attributes and the children of the `c` element, as they are written.
    Element {
        /// The attributes after `r`, each with its leading space.
        attributes: &'a str,
        /// What the element holds.
        children: &'a str,
    },
}

/// The sheets of a package, each with its cells by A1 address.
pub type Sheets<'a> = [(&'a str, &'a [(&'a str, Content<'a>)])];

/// What a package holds.
#[derive(Debug, Clone, Copy)]
pub struct Book<'a> {
    /// The program that the package says saved it, as the program that saved it names itself.
    pub generator: Option<&'a str>,
    /// The sheets, in order.
    pub sheets: &'a Sheets<'a>,
    /// The defined names, as (name, expression).
    pub names: &'a [(&'a str, &'a str)],
}

fn escape(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

/// The column and row of an A1 address, from zero.
fn split(address: &str) -> Option<(usize, usize)> {
    let letters = address.chars().take_while(char::is_ascii_uppercase).count();
    let (column, row) = address.split_at(letters);
    let column = column.bytes().fold(0_usize, |sum, letter| {
        sum * 26 + usize::from(letter - b'A') + 1
    });
    Some((
        column.checked_sub(1)?,
        row.parse::<usize>().ok()?.checked_sub(1)?,
    ))
}

fn sheet_xml(cells: &[(&str, Content<'_>)]) -> Result<String, Box<dyn StdError>> {
    let mut rows: BTreeMap<usize, BTreeMap<usize, String>> = BTreeMap::new();
    for (address, content) in cells {
        let (column, row) = split(address).ok_or("an address that is not A1")?;
        let xml = match content {
            Content::Number(number) => format!(r#"<c r="{address}"><v>{number}</v></c>"#),
            Content::Formula(text) => format!(
                r#"<c r="{address}"><f>{}</f><v>{CACHED_NUMBER}</v></c>"#,
                escape(text)
            ),
            Content::TextFormula(text) => format!(
                r#"<c r="{address}" t="str"><f>{}</f><v>{CACHED_TEXT}</v></c>"#,
                escape(text)
            ),
            Content::Element {
                attributes,
                children,
            } => format!(r#"<c r="{address}"{attributes}>{children}</c>"#),
        };
        rows.entry(row).or_default().insert(column, xml);
    }
    let mut data = String::new();
    for (row, cells) in rows {
        let _ = write!(data, r#"<row r="{}">"#, row + 1);
        for xml in cells.values() {
            data.push_str(xml);
        }
        data.push_str("</row>");
    }
    Ok(format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData>{data}</sheetData></worksheet>"#
    ))
}

/// The bytes of the package of `book`.
///
/// # Errors
///
/// When an address is not A1 or the package cannot be written.
pub fn package(book: &Book<'_>) -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut overrides = String::new();
    let mut listed = String::new();
    let mut relations = String::new();
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for (index, (name, cells)) in book.sheets.iter().enumerate() {
        let number = index + 1;
        let _ = write!(
            overrides,
            r#"<Override PartName="/xl/worksheets/sheet{number}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
        );
        let _ = write!(
            listed,
            r#"<sheet name="{}" sheetId="{number}" r:id="rId{number}"/>"#,
            escape(name)
        );
        let _ = write!(
            relations,
            r#"<Relationship Id="rId{number}" Type="{RELATIONSHIPS}/worksheet" Target="worksheets/sheet{number}.xml"/>"#
        );
        writer.start_file(format!("xl/worksheets/sheet{number}.xml"), options)?;
        writer.write_all(sheet_xml(cells)?.as_bytes())?;
    }
    let mut names = String::new();
    if !book.names.is_empty() {
        names.push_str("<definedNames>");
        for (name, expression) in book.names {
            let _ = write!(
                names,
                r#"<definedName name="{name}">{}</definedName>"#,
                escape(expression)
            );
        }
        names.push_str("</definedNames>");
    }
    let application = book.generator.map_or_else(String::new, |generator| {
        format!(
            r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>{}</Application></Properties>"#,
            escape(generator)
        )
    });
    let mut parts = vec![
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>{overrides}</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELATIONSHIPS}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="{RELATIONSHIPS}/extended-properties" Target="docProps/app.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><sheets>{listed}</sheets>{names}</workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relations}</Relationships>"#
            ),
        ),
    ];
    if book.generator.is_some() {
        parts.push(("docProps/app.xml", application));
    }
    for (name, text) in parts {
        writer.start_file(name, options)?;
        writer.write_all(text.as_bytes())?;
    }
    Ok(writer.finish()?.into_inner())
}

/// What the cell at `pos` of the sheet `sheet` of the model shows, as a text that two cells share
/// only when they hold the same kind of value and, for a number, the same bits.
#[must_use]
pub fn model_cell(workbook: &Workbook, sheet: &str, pos: CellPos) -> String {
    let Some(cell) = workbook
        .sheet(sheet)
        .and_then(|view| view.get(pos))
        .map(|view| view.to_cell())
    else {
        return "empty".to_owned();
    };
    match cell.value {
        Value::Number(number) => format!("n:{:016x}", number.to_bits()),
        Value::EmptyResult => format!("n:{:016x}", 0.0_f64.to_bits()),
        Value::Text(text) => format!("s:{text}"),
        Value::Error(kind) => format!("e:{}", kind.as_text()),
        Value::Bool(flag) => format!("n:{:016x}", f64::from(u8::from(flag)).to_bits()),
        Value::Empty => "empty".to_owned(),
    }
}

/// What a cell that the oracle observed shows, as [`model_cell`] writes it.
#[must_use]
pub fn oracle_cell(cell: &CellValue) -> String {
    match cell {
        CellValue::Empty => "empty".to_owned(),
        CellValue::Number { v, .. } => format!("n:{:016x}", v.to_bits()),
        CellValue::String { v, .. } => format!("s:{v}"),
        CellValue::Error { text, .. } => format!("e:{text}"),
        CellValue::NonFinite { v, .. } => format!("nonfinite:{v}"),
    }
}

/// The name of the column with the index `index`, from zero.
#[must_use]
pub fn column_letters(index: u32) -> String {
    let mut name = String::new();
    let mut rest = index + 1;
    while rest > 0 {
        let digit = u8::try_from((rest - 1) % 26).unwrap_or(0);
        name.insert(0, char::from(b'A' + digit));
        rest = (rest - 1) / 26;
    }
    name
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn column_letters_count_in_base_26() {
        assert_eq!(column_letters(0), "A");
        assert_eq!(column_letters(25), "Z");
        assert_eq!(column_letters(26), "AA");
        assert_eq!(column_letters(702), "AAA");
    }

    #[test]
    fn addresses_split_into_column_and_row() {
        assert_eq!(split("A1"), Some((0, 0)));
        assert_eq!(split("AB12"), Some((27, 11)));
        assert_eq!(split("1"), None);
    }

    #[test]
    fn cells_ordered_by_row_then_column() -> Result<(), Box<dyn StdError>> {
        let xml = sheet_xml(&[
            ("B2", Content::Number(1.0)),
            ("A2", Content::Formula("A1+1")),
            ("A1", Content::TextFormula("\"x\"&B2")),
        ])?;
        let a1 = xml.find(r#"r="A1""#).ok_or("no A1")?;
        let a2 = xml.find(r#"r="A2""#).ok_or("no A2")?;
        let b2 = xml.find(r#"r="B2""#).ok_or("no B2")?;
        assert!(a1 < a2);
        assert!(a2 < b2);
        Ok(())
    }

    #[test]
    fn the_text_of_a_formula_is_escaped() -> Result<(), Box<dyn StdError>> {
        let xml = sheet_xml(&[("A1", Content::TextFormula("\"x\"&B2"))])?;
        assert!(xml.contains("&quot;x&quot;&amp;B2"));
        Ok(())
    }
}
