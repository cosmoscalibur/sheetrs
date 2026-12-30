//! The width of a column without a width of its own or of an element `<col>` with and without `width`, and what
//! `CELL("width")` says of it, as `LibreOffice` gives
//! them for XLSX sheets with each `<sheetFormatPr>` and styles part, for ODS files and for a new document. The
//! oracle's answers are `default_width_observations.tsv` of `sheetrs-testkit`, which `observe_default_width.py`
//! writes over packages built as these are.

use sheetrs_testkit::ops::apply;
use std::io::{Cursor, Write};

use sheetrs_calc::Clock;
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};
use sheetrs_ops::Operation;

const OBSERVATIONS: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/default_width_observations.tsv"
));

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

type TestResult<T = ()> = Result<T, Box<dyn std::error::Error>>;

/// The `<sheetFormatPr>` of the XLSX case `name` without its font, or `None` for a sheet without one.
fn sheet_format(name: &str) -> TestResult<Option<String>> {
    Ok(match name {
        "none" => None,
        "row_height" => Some(r#"<sheetFormatPr defaultRowHeight="15"/>"#.to_owned()),
        "base_10_default_15" => Some(
            r#"<sheetFormatPr baseColWidth="10" defaultColWidth="15" defaultRowHeight="15"/>"#
                .to_owned(),
        ),
        _ => {
            if let Some(base) = name.strip_prefix("base_") {
                Some(format!(
                    r#"<sheetFormatPr baseColWidth="{base}" defaultRowHeight="15"/>"#
                ))
            } else if let Some(width) = name.strip_prefix("default_") {
                Some(format!(
                    r#"<sheetFormatPr defaultColWidth="{width}" defaultRowHeight="15"/>"#
                ))
            } else {
                return Err(format!("an XLSX case that is not known: {name}").into());
            }
        }
    })
}

/// Writes the parts of a package.
fn zip(parts: &[(&str, String)]) -> TestResult<Vec<u8>> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, text) in parts {
        writer.start_file(*name, zip::write::SimpleFileOptions::default())?;
        writer.write_all(text.as_bytes())?;
    }
    Ok(writer.finish()?.into_inner())
}

/// The XLSX package of a case: `CELL("width",D1)` in `A1` of a sheet with `sheet_format` and `cols`, and a styles
/// part whose font is the name and size of `font`, with the style `Normal` when it says so, when there is one.
fn xlsx(
    sheet_format: Option<&str>,
    cols: &str,
    font: Option<(&str, &str, bool)>,
) -> TestResult<Vec<u8>> {
    let mut types = String::new();
    let mut relations = String::new();
    let mut parts = Vec::new();
    if let Some((name, size, normal)) = font {
        let styles = if normal {
            r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>"#
        } else {
            ""
        };
        types.push_str(r#"<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>"#);
        relations =
            format!(r#"<Relationship Id="rId2" Type="{RELS}/styles" Target="styles.xml"/>"#);
        parts.push((
            "xl/styles.xml",
            format!(
                r#"<styleSheet xmlns="{MAIN}"><fonts count="1"><font><sz val="{size}"/><name val="{name}"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>{styles}</styleSheet>"#
            ),
        ));
    }
    parts.extend([
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>{types}</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/>{relations}</Relationships>"#
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(
                r#"<worksheet xmlns="{MAIN}">{}{cols}<sheetData><row r="1"><c r="A1"><f>CELL("width",D1)</f></c></row></sheetData></worksheet>"#,
                sheet_format.unwrap_or_default()
            ),
        ),
    ]);
    zip(&parts)
}

/// The ODS package of a case: `CELL("width";[.D1])` in `A1`, with `default_style` among the styles and the columns
/// in a style of `column_width` when there is one.
fn ods(default_style: &str, column_width: Option<&str>) -> TestResult<Vec<u8>> {
    let namespaces = r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.3""#;
    let (automatic, column) = match column_width {
        Some(width) => (
            format!(
                r#"<office:automatic-styles><style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="{width}"/></style:style></office:automatic-styles>"#
            ),
            r#"<table:table-column table:style-name="co1" table:number-columns-repeated="4"/>"#,
        ),
        None => (
            String::new(),
            r#"<table:table-column table:number-columns-repeated="4"/>"#,
        ),
    };
    zip(&[
        (
            "mimetype",
            "application/vnd.oasis.opendocument.spreadsheet".to_owned(),
        ),
        (
            "content.xml",
            format!(
                r#"<office:document-content {namespaces}>{automatic}<office:body><office:spreadsheet><table:table table:name="S1">{column}<table:table-row><table:table-cell table:formula="of:=CELL(&quot;width&quot;;[.D1])"/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
            ),
        ),
        (
            "styles.xml",
            format!(
                "<office:document-styles {namespaces}><office:styles>{default_style}</office:styles></office:document-styles>"
            ),
        ),
    ])
}

/// The workbook of the case `name`, as the model reads it.
fn read_case(name: &str) -> TestResult<Workbook> {
    Ok(match name {
        "ods_plain" => sheetrs_ods::read(Cursor::new(ods("", None)?))?,
        "ods_default_style_3cm" => sheetrs_ods::read(Cursor::new(ods(
            r#"<style:default-style style:family="table-column"><style:table-column-properties style:column-width="3cm"/></style:default-style>"#,
            None,
        )?))?,
        "ods_column_style_3cm" => sheetrs_ods::read(Cursor::new(ods("", Some("3cm"))?))?,
        "new" => {
            let mut workbook = Workbook::new();
            let mut builder = workbook.sheet_builder("S1");
            builder.set(
                CellPos { row: 0, col: 0 },
                &Cell {
                    value: Value::Number(0.0),
                    formula: Some(Formula::Text(r#"CELL("width",D1)"#.to_owned())),
                    stale: true,
                },
            )?;
            builder.finish();
            workbook
        }
        _ => {
            // The `<cols>` of column D of a case whose name ends in one of these.
            let cols = [
                ("_col_bare", r#"<cols><col min="4" max="4"/></cols>"#),
                (
                    "_col_10",
                    r#"<cols><col min="4" max="4" width="10" customWidth="1"/></cols>"#,
                ),
            ];
            let (name, cols) = cols
                .iter()
                .find_map(|(suffix, cols)| name.strip_suffix(suffix).map(|name| (name, *cols)))
                .unwrap_or((name, ""));
            let fonts = [
                ("_calibri11", ("Calibri", "11", false)),
                ("_arial10", ("Arial", "10", false)),
                ("_liberation12_normal", ("Liberation Sans", "12", true)),
                ("_liberation12", ("Liberation Sans", "12", false)),
            ];
            let (format, font) = fonts
                .iter()
                .find_map(|(suffix, font)| {
                    name.strip_suffix(suffix)
                        .map(|format| (format, Some(*font)))
                })
                .unwrap_or((name, None));
            sheetrs_xlsx::read(Cursor::new(xlsx(
                sheet_format(format)?.as_deref(),
                cols,
                font,
            )?))?
        }
    })
}

#[test]
fn columns_without_a_width_have_the_default_width_of_their_sheet() -> TestResult {
    let mut differences = Vec::new();
    for line in OBSERVATIONS.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [name, width, _, calculated] = fields[..] else {
            return Err(format!("a line of four fields: {line}").into());
        };
        let mut workbook = read_case(name)?;
        let digit = workbook.digit_twips();
        let view = workbook.sheet("S1").ok_or("the sheet")?;
        let twips = (view.column_width_at(3).in_points_with(digit) * 20.0).round();
        let hundredths = (twips * 2540.0 / 1440.0).round();
        if (hundredths - width.parse::<f64>()?).abs() >= 0.5 {
            differences.push(format!("{name}: width {hundredths}, the oracle {width}"));
        }
        apply(
            &mut workbook,
            &Operation::CalculateAll {
                now: Clock::Fixed(45_000.5),
            },
        )?;
        let view = workbook.sheet("S1").ok_or("the sheet")?;
        let value = view
            .get(CellPos { row: 0, col: 0 })
            .ok_or("the cell")?
            .to_cell()
            .value;
        if value != Value::Number(calculated.parse()?) {
            differences.push(format!("{name}: CELL {value:?}, the oracle {calculated}"));
        }
    }
    assert!(differences.is_empty(), "{}", differences.join("\n"));
    Ok(())
}

/// The width in hundredths of a millimeter of the column at `col` of the first sheet.
fn width_of(workbook: &Workbook, col: u32) -> TestResult<f64> {
    let view = workbook.sheets().next().ok_or("a sheet")?;
    let twips = (view
        .column_width_at(col)
        .in_points_with(workbook.digit_twips())
        * 20.0)
        .round();
    Ok((twips * 2540.0 / 1440.0).round())
}

const WRITTEN_CASES: [&str; 3] = [
    "default_15",
    "base_10_liberation12_normal",
    "none_calibri11",
];

fn read_through_ods(name: &str) -> Result<(Workbook, Workbook), Box<dyn std::error::Error>> {
    let workbook = read_case(name)?;
    let mut ods = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut ods)?;
    Ok((workbook, sheetrs_ods::read(Cursor::new(ods.into_inner()))?))
}

#[test]
fn the_default_width_is_written_by_the_ods_writer() -> TestResult {
    for name in WRITTEN_CASES {
        let (workbook, from_ods) = read_through_ods(name)?;
        for col in [3, 100, 16_383] {
            assert_eq!(
                width_of(&from_ods, col)?,
                width_of(&workbook, col)?,
                "{name} in ODS, column {col}"
            );
        }
    }
    Ok(())
}

#[test]
fn the_default_width_is_written_by_the_xlsx_writer() -> TestResult {
    for name in WRITTEN_CASES {
        let (workbook, from_ods) = read_through_ods(name)?;
        let mut xlsx = Cursor::new(Vec::new());
        sheetrs_xlsx::write(&from_ods, &mut xlsx)?;
        let from_xlsx = sheetrs_xlsx::read(Cursor::new(xlsx.into_inner()))?;
        for col in [3, 100, 16_383] {
            assert_eq!(
                width_of(&from_xlsx, col)?,
                width_of(&workbook, col)?,
                "{name} in ODS, then XLSX, column {col}"
            );
        }
    }
    Ok(())
}
