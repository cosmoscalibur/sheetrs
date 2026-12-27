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

use sheetrs_core::{Cell, CellPos, DateSystem, NamedExpression, SheetBuilder, Value, Workbook};

use crate::case::{Case, CellValue, Format, Op, Read, SheetSpec};
use crate::oracle;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/// The column of the first sheet that holds the formulas; the cells `A1:B3` hold numbers, and the
/// data beyond them are in `DATA`.
const FORMULA_COLUMN: &str = "D";

/// The sheets of the workbook besides `S1` and `Hoja 2`, whose names show when a sheet name is
/// quoted.
pub const EXTRA_SHEETS: &[&str] = &[
    "Sheet1", "Hoja1", "A_B", "a.b", "1abc", "é", "TRUE", "R1C1", "R1", "RC", "Sheet-1",
    "my sheet", "a'b", "_x", "x_", "XFE1", "A1048577", "x+y", "12", "R", "C", "a1b", "FALSE", "DB",
];

/// The cells of the last sheet, `DB`, by row as (column, cell): the table `A1:D8` and, from `F`,
/// the criteria that the functions of a database read, each with its header on the first row.
pub const DB_ROWS: &[&[(&str, &str)]] = &[
    &[
        ("A", "s:Name"),
        ("B", "s:Qty"),
        ("C", "s:Price"),
        ("D", "s:Grp"),
        ("F", "s:Qty"),
        ("G", "s:Name"),
        ("H", "s:Grp"),
        ("I", "s:Name"),
        ("J", "s:Qty"),
        ("K", "s:Qty"),
        ("L", "s:Qty"),
        ("M", "s:Name"),
        ("N", "s:Zzz"),
        ("O", "s:Price"),
        ("P", "s:Qty"),
    ],
    &[
        ("A", "s:apple"),
        ("B", "n:10"),
        ("C", "n:1.5"),
        ("D", "s:A"),
        ("F", "s:>15"),
        ("G", "s:apple"),
        ("H", "s:A"),
        ("I", "s:apple"),
        ("J", "n:10"),
        ("K", "s:>15"),
        ("L", "s:<35"),
        ("M", "s:=a*"),
        ("N", "s:x"),
        ("O", "s:>3"),
        ("P", "n:20"),
    ],
    &[
        ("A", "s:pear"),
        ("B", "n:20"),
        ("C", "n:2.5"),
        ("D", "s:B"),
        ("I", "s:pear"),
        ("J", "n:60"),
        ("P", "n:30"),
    ],
    &[
        ("A", "s:apple"),
        ("B", "n:30"),
        ("C", "n:3.5"),
        ("D", "s:A"),
    ],
    &[("A", "s:fig"), ("B", "n:40"), ("C", "n:4.5"), ("D", "s:B")],
    &[("A", "s:kiwi"), ("B", "n:50"), ("C", "n:5.5"), ("D", "s:A")],
    &[("A", "s:pear"), ("B", "n:60"), ("C", "n:6.5"), ("D", "s:C")],
    &[("A", "s:apple"), ("B", "s:x"), ("D", "s:A")],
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

/// The data of the first sheet beyond `A1:B3`, by row from the first: columns `F` and `G` hold a
/// text, a text that is a number and a boolean, and an error, a number and a negative number; the
/// table `H1:K4` holds numbers in `H` and `K` and texts in `I` and `J` that a lookup finds, and
/// `L1:M9` a column of two texts and then numbers, with a number beside each.
pub const DATA: &[&[(&str, &str)]] = &[
    &[
        ("F", "s:a"),
        ("G", "e:#DIV/0!"),
        ("H", "n:10"),
        ("I", "s:w"),
        ("J", "s:apple"),
        ("K", "n:1"),
        ("L", "s:a"),
        ("M", "n:10"),
    ],
    &[
        ("F", "s:12"),
        ("G", "n:2.5"),
        ("H", "n:20"),
        ("I", "s:x"),
        ("J", "s:Banana"),
        ("K", "n:2"),
        ("L", "s:b"),
        ("M", "n:20"),
    ],
    &[
        ("F", "b:1"),
        ("G", "n:-7"),
        ("H", "n:30"),
        ("I", "s:y"),
        ("J", "s:cherry"),
        ("K", "n:3"),
        ("L", "n:1"),
        ("M", "n:30"),
    ],
    &[
        ("H", "n:40"),
        ("I", "s:z"),
        ("J", "s:apple"),
        ("K", "n:4"),
        ("L", "n:2"),
        ("M", "n:40"),
    ],
    &[("L", "n:3"), ("M", "n:50")],
    &[("L", "n:4"), ("M", "n:60")],
    &[("L", "n:5"), ("M", "n:70")],
    &[("L", "n:6"), ("M", "n:80")],
    &[("L", "n:7"), ("M", "n:90")],
];

/// Writes the cells of the sheet `DB` in `sheet`.
fn fill_database(sheet: &mut SheetBuilder<'_>) -> Result<(), Box<dyn StdError>> {
    for (row, cells) in DB_ROWS.iter().enumerate() {
        for (letter, cell) in *cells {
            let (kind, content) = cell.split_once(':').unwrap_or_default();
            let value = if kind == "s" {
                Value::Text(content.into())
            } else {
                Value::Number(content.parse()?)
            };
            sheet.set(
                CellPos {
                    row: u32::try_from(row)?,
                    col: u32::from(letter.as_bytes()[0] - b'A'),
                },
                &Cell {
                    value,
                    formula: None,
                    stale: false,
                },
            )?;
        }
    }
    Ok(())
}

/// The rows of the sheet `DB` as XML.
fn db_xml() -> String {
    let mut rows = String::new();
    for (index, cells) in DB_ROWS.iter().enumerate() {
        let row = index + 1;
        let _ = write!(rows, r#"<row r="{row}">"#);
        for (column, cell) in *cells {
            let (kind, content) = cell.split_once(':').unwrap_or_default();
            let _ = match kind {
                "s" => write!(
                    rows,
                    r#"<c r="{column}{row}" t="inlineStr"><is><t>{}</t></is></c>"#,
                    escape(content)
                ),
                _ => write!(rows, r#"<c r="{column}{row}"><v>{content}</v></c>"#),
            };
        }
        rows.push_str("</row>");
    }
    format!("<sheetData>{rows}</sheetData>")
}

/// The cells of `DATA` in a row, written as XML.
fn extra_cells(row: usize) -> String {
    let mut cells = String::new();
    for (column, cell) in DATA.get(row - 1).copied().unwrap_or_default() {
        let (kind, content) = cell.split_once(':').unwrap_or_default();
        let _ = match kind {
            "s" => write!(
                cells,
                r#"<c r="{column}{row}" t="inlineStr"><is><t>{content}</t></is></c>"#
            ),
            "e" => write!(cells, r#"<c r="{column}{row}" t="e"><v>{content}</v></c>"#),
            "b" => write!(cells, r#"<c r="{column}{row}" t="b"><v>{content}</v></c>"#),
            _ => write!(cells, r#"<c r="{column}{row}"><v>{content}</v></c>"#),
        };
    }
    cells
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

/// The rows of the first sheet: the formulas in column `D` and the data of the first three rows.
fn rows_xml(formulas: &[String]) -> String {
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
            r#"<c r="{FORMULA_COLUMN}{row}"><f>{}</f></c>"#,
            escape(formula)
        );
        rows.push_str(&extra_cells(row));
        rows.push_str("</row>");
    }
    rows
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
    package_in(formulas, defined, false)
}

/// [`package`] in the date system of 1904 when `date1904` is set.
///
/// # Errors
///
/// When the package cannot be written.
pub fn package_in(
    formulas: &[String],
    defined: &[(&str, &str)],
    date1904: bool,
) -> Result<Vec<u8>, Box<dyn StdError>> {
    let rows = rows_xml(formulas);
    let mut names = String::new();
    for (name, expression) in defined {
        let _ = write!(
            names,
            r#"<definedName name="{name}">{}</definedName>"#,
            escape(expression)
        );
    }
    let properties = if date1904 {
        r#"<workbookPr date1904="1"/>"#
    } else {
        ""
    };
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
                r#"<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}">{properties}<sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="Hoja 2" sheetId="2" r:id="rId2"/>{extra}</sheets><definedNames>{names}</definedNames></workbook>"#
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
        let data = if number == total {
            db_xml()
        } else {
            "<sheetData/>".to_owned()
        };
        writer.write_all(format!(r#"<worksheet xmlns="{MAIN}">{data}</worksheet>"#).as_bytes())?;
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
    observe_in(dir, inputs, false)
}

/// [`observe`] on a workbook in the date system of 1904 when `date1904` is set.
///
/// # Errors
///
/// When the oracle cannot run or its files cannot be read.
pub fn observe_in(
    dir: &str,
    inputs: &[String],
    date1904: bool,
) -> Result<Vec<Observation>, Box<dyn StdError>> {
    let (source, xlsx, ods) = (
        format!("{dir}/formulas_in.xlsx"),
        format!("{dir}/formulas_out.xlsx"),
        format!("{dir}/formulas_out.ods"),
    );
    fs::write(&source, package_in(inputs, NAMES, date1904)?)?;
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

/// What the oracle calculates for `inputs` when it loads the workbook that it saved as ODS from
/// them, in the same form as [`Observation::value`]. [`observe`] must have run in `dir` first.
///
/// # Errors
///
/// When the oracle cannot run.
pub fn observe_from_ods(dir: &str, count: usize) -> Result<Vec<String>, Box<dyn StdError>> {
    let case = Case {
        name: "formulas_ods".to_owned(),
        sheets: vec![SheetSpec {
            name: "Dummy".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: vec![Op::Open {
            path: format!("{dir}/formulas_out.ods"),
            filter: None,
        }],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: format!("{FORMULA_COLUMN}1:{FORMULA_COLUMN}{}", count.max(1)),
        }],
    };
    let observed = oracle::run(&[case])?.into_observed()?;
    let values = &observed.first().ok_or("no observation")?.reads[0].cells;
    Ok((0..count)
        .map(|index| {
            values
                .get(index)
                .and_then(|row| row.first())
                .map_or_else(|| "empty".to_owned(), describe)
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

/// What the oracle did with one defined name.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NameObservation {
    /// The expression as it was given, in the grammar of XLSX.
    pub input: String,
    /// The expression as the oracle saved it in XLSX.
    pub xlsx: Option<String>,
    /// The text the oracle saved in ODS: `range:` and the address of a range, or `expression:`
    /// and the expression of a name that is not a range.
    pub ods: Option<String>,
}

fn attribute(attributes: &str, name: &str) -> Option<String> {
    attributes
        .split(&format!("{name}=\""))
        .nth(1)
        .and_then(|rest| rest.split('"').next())
        .map(unescape)
}

/// Observes how the oracle saves `expressions` as the definitions of names, writing its files in
/// `dir`. The name that has the expression at index `i` is `Nm_i`.
///
/// # Errors
///
/// When the oracle cannot run or its files cannot be read.
pub fn observe_names(
    dir: &str,
    expressions: &[String],
) -> Result<Vec<NameObservation>, Box<dyn StdError>> {
    let defined: Vec<(String, &str)> = expressions
        .iter()
        .enumerate()
        .map(|(index, expression)| (format!("Nm_{index}"), expression.as_str()))
        .collect();
    let pairs: Vec<(&str, &str)> = defined
        .iter()
        .map(|(name, expression)| (name.as_str(), *expression))
        .collect();
    let (source, xlsx, ods) = (
        format!("{dir}/names_in.xlsx"),
        format!("{dir}/names_out.xlsx"),
        format!("{dir}/names_out.ods"),
    );
    fs::write(&source, package(&[], &pairs)?)?;
    let case = Case {
        name: "names".to_owned(),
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
            range: "A1:A1".to_owned(),
        }],
    };
    oracle::run(&[case])?.into_observed()?;
    let workbook = part(&fs::read(&xlsx)?, "xl/workbook.xml")?;
    let mut saved_xlsx = BTreeMap::new();
    for element in workbook.split("<definedName ").skip(1) {
        let (attributes, rest) = element.split_once('>').unwrap_or((element, ""));
        if let Some(name) = attribute(attributes, "name") {
            let text = rest.split("</definedName>").next().unwrap_or_default();
            saved_xlsx.insert(name, unescape(text));
        }
    }
    let content = part(&fs::read(&ods)?, "content.xml")?;
    let mut saved_ods = BTreeMap::new();
    for element in content.split("<table:named-").skip(1) {
        let attributes = element.split("/>").next().unwrap_or_default();
        let Some(name) = attribute(attributes, "table:name") else {
            continue;
        };
        let text = match (
            attribute(attributes, "table:cell-range-address"),
            attribute(attributes, "table:expression"),
        ) {
            (Some(range), _) => format!("range:{range}"),
            (None, Some(expression)) => format!("expression:{expression}"),
            _ => continue,
        };
        saved_ods.insert(name, text);
    }
    Ok(expressions
        .iter()
        .enumerate()
        .map(|(index, input)| {
            let name = format!("Nm_{index}");
            NameObservation {
                input: input.clone(),
                xlsx: saved_xlsx.get(&name).cloned(),
                ods: saved_ods.get(&name).cloned(),
            }
        })
        .collect())
}

/// The observations of names as the lines of a table: the input, the XLSX text and the ODS text,
/// separated by tabs, with `-` for a text that was not saved.
#[must_use]
pub fn name_table(observations: &[NameObservation]) -> String {
    let mut text = String::new();
    for observation in observations {
        let _ = writeln!(
            text,
            "{}\t{}\t{}",
            observation.input,
            observation.xlsx.as_deref().unwrap_or("-"),
            observation.ods.as_deref().unwrap_or("-")
        );
    }
    text
}

/// The value that a line of a table of the oracle stands for.
pub fn observed_value(observed: &str) -> Value {
    match observed.split_once(':') {
        Some(("n", text)) => text.parse().map_or(Value::Empty, Value::Number),
        Some(("s", text)) => Value::Text(text.replace("\\n", "\n").into()),
        Some(("e", rest)) => Value::Error(sheetrs_core::ErrorKind::from_text(
            rest.split_once(':').map_or(rest, |(_, text)| text),
        )),
        _ => Value::Empty,
    }
}

/// The default width of the columns of the sheet of the oracle, which the reader of XLSX gives a
/// part without `<sheetFormatPr>` in a package without a styles part: 964 twips.
pub const ORACLE_COLUMN_WIDTH: sheetrs_core::Size = sheetrs_core::Size::Points(48.2);

/// The workbook the oracle calculates in, as a model: the data of its sheets, its names and
/// `formulas` (input and observation) in column `D`, one in each row. The formulas hold the value
/// the oracle observed for them when `calculated` is set; otherwise they are flagged stale and
/// hold a text that no formula gives.
///
/// # Errors
///
/// When a cell does not fit the model.
pub fn fixture(
    formulas: &[(&str, &str)],
    system: DateSystem,
    calculated: bool,
) -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.set_date_system(system);
    // The workbook of the oracle is an XLSX, which `LibreOffice` reads without regard to case.
    workbook.set_settings(sheetrs_core::Settings::xlsx_absent());
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set_default_column_width(Some(ORACLE_COLUMN_WIDTH));
    for row in 0..3_u32 {
        for (column, base) in [(0_u32, 1.0), (1, 4.0)] {
            sheet.set(
                CellPos { row, col: column },
                &Cell {
                    value: Value::Number(base + f64::from(row)),
                    formula: None,
                    stale: false,
                },
            )?;
        }
    }
    // The data of the workbook of the oracle beyond `A1:B3`.
    for (row, cells) in DATA.iter().enumerate() {
        for (letter, cell) in *cells {
            let (kind, content) = cell.split_once(':').unwrap_or_default();
            let value = match kind {
                "s" => Value::Text(content.into()),
                "e" => Value::Error(sheetrs_core::ErrorKind::from_text(content)),
                "b" => Value::Bool(content == "1"),
                _ => Value::Number(content.parse()?),
            };
            let column = u32::from(letter.as_bytes()[0] - b'A');
            sheet.set(
                CellPos {
                    row: u32::try_from(row)?,
                    col: column,
                },
                &Cell {
                    value,
                    formula: None,
                    stale: false,
                },
            )?;
        }
    }
    // The formulas of the table are in column `D`, one in each row, with the value the oracle
    // calculated for them.
    for (row, (input, observed)) in formulas.iter().enumerate() {
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: 3,
            },
            &Cell {
                value: if calculated {
                    observed_value(observed)
                } else {
                    Value::Text("not calculated".into())
                },
                // The text as the reader of XLSX keeps it.
                formula: Some(sheetrs_core::Formula::Text(
                    sheetrs_formula::loaded_ooxml(input).into_owned(),
                )),
                stale: !calculated,
            },
        )?;
    }
    sheet.finish();
    let mut second = workbook.sheet_builder("Hoja 2");
    for (column, number) in [(0, 7.0), (1, 8.0)] {
        second.set(
            CellPos {
                row: 0,
                col: column,
            },
            &Cell {
                value: Value::Number(number),
                formula: None,
                stale: false,
            },
        )?;
    }
    second.finish();
    for name in EXTRA_SHEETS {
        let mut extra = workbook.sheet_builder(*name);
        if *name == "DB" {
            fill_database(&mut extra)?;
        }
        extra.finish();
    }
    workbook.define_name(NamedExpression {
        name: "N1".to_owned(),
        scope: None,
        expression: "S1!$B$3".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    Ok(workbook)
}
