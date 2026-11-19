//! Observations of how `LibreOffice` loads, saves and calculates formulas.
//!
//! Formulas written in the grammar of XLSX are placed in a workbook, which the oracle opens and
//! saves as XLSX and as ODS; the observation of each is the text it was saved as in both, and
//! what it calculated.

use std::collections::BTreeMap;
use std::error::Error as StdError;
use std::fmt::Write as _;
use std::fs;
use std::io::{Cursor, Read as _, Write as _};

use zip::write::{SimpleFileOptions, ZipWriter};
use zip::{CompressionMethod, ZipArchive};

use crate::case::{Case, CellValue, Format, Op, Read, SheetSpec};
use crate::oracle;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/// The column of the first sheet that holds the formulas; the cells `A1:B3` hold numbers.
const FORMULA_COLUMN: &str = "D";

/// The sheets of the workbook besides `S1` and `Hoja 2`, whose names show when a sheet name is
/// quoted.
pub const EXTRA_SHEETS: &[&str] = &[
    "Sheet1", "Hoja1", "A_B", "a.b", "1abc", "é", "TRUE", "R1C1", "R1", "RC", "Sheet-1",
    "my sheet", "a'b", "_x", "x_", "XFE1", "A1048577", "x+y", "12", "R", "C", "a1b", "FALSE",
];

/// The names the workbook defines, as (name, expression).
pub const NAMES: &[(&str, &str)] = &[("N1", "S1!$B$3"), ("rng", "'Hoja 2'!$A$1:$B$1")];

/// What the oracle did with one formula.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Observation {
    /// The formula as it was given, in the grammar of XLSX and without `=`.
    pub input: String,
    /// The formula as the oracle saved it in XLSX; `None` when it saved none.
    pub xlsx: Option<String>,
    /// The formula as the oracle saved it in ODS, with its `of:=` prefix.
    pub ods: Option<String>,
    /// What the oracle calculated: `n:` and a number, `s:` and text, `e:` and the code and text of
    /// an error, or `empty`.
    pub value: String,
}

fn escape(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn unescape(text: &str) -> String {
    text.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&amp;", "&")
}

/// The package of the workbook that holds `formulas`, in the grammar of XLSX, one in each row of the
/// fourth column of the first sheet, with the names `defined`, as (name, expression).
///
/// # Errors
///
/// When the package cannot be written.
pub fn package(
    formulas: &[String],
    defined: &[(&str, &str)],
) -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut rows = String::new();
    for (index, formula) in formulas.iter().enumerate() {
        let row = index + 1;
        let _ = write!(rows, r#"<row r="{row}">"#);
        if row <= 3 {
            let _ = write!(
                rows,
                r#"<c r="A{row}"><v>{row}</v></c><c r="B{}"><v>{}</v></c>"#,
                row,
                row + 3
            );
        }
        let _ = write!(
            rows,
            r#"<c r="{FORMULA_COLUMN}{row}"><f>{}</f></c></row>"#,
            escape(formula)
        );
    }
    let mut names = String::new();
    for (name, expression) in defined {
        let _ = write!(
            names,
            r#"<definedName name="{name}">{}</definedName>"#,
            escape(expression)
        );
    }
    let total = 2 + EXTRA_SHEETS.len();
    let overrides: String = (1..=total).fold(String::new(), |mut text, number| {
        let _ = write!(text, r#"<Override PartName="/xl/worksheets/sheet{number}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#);
        text
    });
    let extra: String =
        EXTRA_SHEETS
            .iter()
            .enumerate()
            .fold(String::new(), |mut text, (index, name)| {
                let number = index + 3;
                let _ = write!(
                    text,
                    r#"<sheet name="{}" sheetId="{number}" r:id="rId{number}"/>"#,
                    escape(name).replace('"', "&quot;")
                );
                text
            });
    let relationship = |number: usize| {
        format!(
            r#"<Relationship Id="rId{number}" Type="{RELATIONSHIPS}/worksheet" Target="worksheets/sheet{number}.xml"/>"#
        )
    };
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>{overrides}</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELATIONSHIPS}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="Hoja 2" sheetId="2" r:id="rId2"/>{extra}</sheets><definedNames>{names}</definedNames></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>"#,
                (1..=total).map(relationship).collect::<String>()
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#),
        ),
        (
            "xl/worksheets/sheet2.xml",
            format!(
                r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><v>7</v></c><c r="B1"><v>8</v></c></row></sheetData></worksheet>"#
            ),
        ),
    ];
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for number in 3..=total {
        writer.start_file(format!("xl/worksheets/sheet{number}.xml"), options)?;
        writer.write_all(
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData/></worksheet>"#).as_bytes(),
        )?;
    }
    for (name, text) in parts {
        writer.start_file(name, options)?;
        writer.write_all(text.as_bytes())?;
    }
    Ok(writer.finish()?.into_inner())
}

fn part(bytes: &[u8], name: &str) -> Result<String, Box<dyn StdError>> {
    let mut archive = ZipArchive::new(Cursor::new(bytes))?;
    let mut text = String::new();
    archive.by_name(name)?.read_to_string(&mut text)?;
    Ok(text)
}

/// The formulas of the cells of column `FORMULA_COLUMN` in a saved XLSX sheet, by row.
fn xlsx_formulas(sheet: &str) -> BTreeMap<usize, String> {
    let mut found = BTreeMap::new();
    for cell in sheet.split("<c r=\"").skip(1) {
        let Some((address, rest)) = cell.split_once('"') else {
            continue;
        };
        let Some(row) = address
            .strip_prefix(FORMULA_COLUMN)
            .and_then(|row| row.parse().ok())
        else {
            continue;
        };
        let cell = rest.split("</c>").next().unwrap_or_default();
        if let Some(formula) = cell.split("<f").nth(1).and_then(|f| f.split_once('>')) {
            let text = formula.1.split("</f>").next().unwrap_or_default();
            found.insert(row, unescape(text));
        }
    }
    found
}

/// The formulas of the cells of column D in a saved ODS table, by row.
fn ods_formulas(content: &str) -> BTreeMap<usize, String> {
    let mut found = BTreeMap::new();
    let mut row = 0_usize;
    let table = content.split("<table:table ").nth(1).unwrap_or_default();
    for element in table.split("<table:table-row").skip(1) {
        let (attributes, body) = element.split_once('>').unwrap_or((element, ""));
        let repeat: usize = attributes
            .split("number-rows-repeated=\"")
            .nth(1)
            .and_then(|rest| rest.split('"').next())
            .and_then(|count| count.parse().ok())
            .unwrap_or(1);
        let body = if attributes.ends_with('/') { "" } else { body };
        let body = body.split("</table:table-row>").next().unwrap_or_default();
        // The cells of the row, which `table:number-columns-repeated` can compress.
        let mut column = 0_usize;
        for cell in body.split("<table:table-cell").skip(1) {
            let attributes = cell.split('>').next().unwrap_or_default();
            let formula = attributes
                .split("table:formula=\"")
                .nth(1)
                .and_then(|rest| rest.split('"').next());
            if let (3, Some(formula)) = (column, formula) {
                found.insert(row + 1, unescape(formula));
            }
            column += attributes
                .split("number-columns-repeated=\"")
                .nth(1)
                .and_then(|rest| rest.split('"').next())
                .and_then(|count| count.parse().ok())
                .unwrap_or(1);
        }
        row += repeat;
    }
    found
}

fn describe(cell: &CellValue) -> String {
    match cell {
        CellValue::Empty => "empty".to_owned(),
        CellValue::Number { v, .. } => format!("n:{v}"),
        CellValue::NonFinite { v, .. } => format!("n:{v}"),
        CellValue::String { v, .. } => format!("s:{}", v.replace('\n', "\\n")),
        CellValue::Error { code, text, .. } => format!("e:{code}:{text}"),
    }
}

/// Observes `inputs` with the oracle, writing its files in `dir`.
///
/// # Errors
///
/// When the oracle cannot run or its files cannot be read.
pub fn observe(dir: &str, inputs: &[String]) -> Result<Vec<Observation>, Box<dyn StdError>> {
    let (source, xlsx, ods) = (
        format!("{dir}/formulas_in.xlsx"),
        format!("{dir}/formulas_out.xlsx"),
        format!("{dir}/formulas_out.ods"),
    );
    fs::write(&source, package(inputs, NAMES)?)?;
    let case = Case {
        name: "formulas".to_owned(),
        sheets: vec![SheetSpec {
            name: "Dummy".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: vec![
            Op::Open {
                path: source,
                filter: None,
            },
            Op::SaveAs {
                format: Format::Xlsx,
                path: xlsx.clone(),
                filter_options: None,
            },
            Op::SaveAs {
                format: Format::Ods,
                path: ods.clone(),
                filter_options: None,
            },
        ],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: format!("{FORMULA_COLUMN}1:{FORMULA_COLUMN}{}", inputs.len().max(1)),
        }],
    };
    let observed = oracle::run(&[case])?.into_observed()?;
    let values = &observed.first().ok_or("no observation")?.reads[0].cells;
    let saved_xlsx = xlsx_formulas(&part(&fs::read(&xlsx)?, "xl/worksheets/sheet1.xml")?);
    let saved_ods = ods_formulas(&part(&fs::read(&ods)?, "content.xml")?);
    Ok(inputs
        .iter()
        .enumerate()
        .map(|(index, input)| Observation {
            input: input.clone(),
            xlsx: saved_xlsx.get(&(index + 1)).cloned(),
            ods: saved_ods.get(&(index + 1)).cloned(),
            value: values
                .get(index)
                .and_then(|row| row.first())
                .map_or_else(|| "empty".to_owned(), describe),
        })
        .collect())
}

/// The observations as the lines of a table: the input, the XLSX text, the ODS text and the value,
/// separated by tabs, with `-` for a text that was not saved.
#[must_use]
pub fn table(observations: &[Observation]) -> String {
    let mut text = String::new();
    for observation in observations {
        let _ = writeln!(
            text,
            "{}\t{}\t{}\t{}",
            observation.input,
            observation.xlsx.as_deref().unwrap_or("-"),
            observation.ods.as_deref().unwrap_or("-"),
            observation.value
        );
    }
    text
}
