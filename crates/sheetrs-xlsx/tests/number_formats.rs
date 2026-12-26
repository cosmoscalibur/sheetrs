//! The number format of each cell, read from the styles of a package as the oracle shows it.

use std::error::Error as StdError;
use std::fmt::Write as _;
use std::fs;
use std::io::{Cursor, Write as _};
use std::path::Path;
use std::process::Command;

use sheetrs_core::CellPos;
use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DIR: &str = env!("CARGO_TARGET_TMPDIR");
const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");
const ORACLE_DIR: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/oracle");

/// A package whose cell `A<n>` has the style `n - 1`, which are the built-in formats 0 to 49 and
/// then one style for each of `codes`.
fn package(codes: &[String]) -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut formats = String::new();
    let mut styles = String::new();
    for id in 0..50 {
        let _ = write!(
            styles,
            r#"<xf numFmtId="{id}" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>"#
        );
    }
    for (index, code) in codes.iter().enumerate() {
        let id = 164 + index;
        let escaped = code
            .replace('&', "&amp;")
            .replace('"', "&quot;")
            .replace('<', "&lt;");
        let _ = write!(
            formats,
            r#"<numFmt numFmtId="{id}" formatCode="{escaped}"/>"#
        );
        let _ = write!(
            styles,
            r#"<xf numFmtId="{id}" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>"#
        );
    }
    let total = 50 + codes.len();
    let mut rows = String::new();
    for row in 0..total {
        let _ = write!(
            rows,
            r#"<row r="{n}"><c r="A{n}" s="{row}"><v>1234.5</v></c></row>"#,
            n = row + 1
        );
    }
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)),
        ("xl/workbook.xml", format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#)),
        ("xl/_rels/workbook.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{RELS}/styles" Target="styles.xml"/></Relationships>"#)),
        ("xl/styles.xml", format!(r#"<styleSheet xmlns="{MAIN}"><numFmts count="{}">{formats}</numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{total}">{styles}</cellXfs></styleSheet>"#, codes.len())),
        ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#)),
    ];
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    for (name, content) in &parts {
        writer.start_file(*name, options)?;
        writer.write_all(content.as_bytes())?;
    }
    Ok(writer.finish()?.into_inner())
}

fn codes() -> Result<Vec<String>, Box<dyn StdError>> {
    let text = fs::read_to_string(format!("{DATA}/number_format_observations.jsonl"))?;
    let mut found = Vec::new();
    for line in text.lines() {
        let value: serde_json::Value = serde_json::from_str(line)?;
        if value["kind"] == "c"
            && let Some(code) = value["src"].as_str()
        {
            found.push(code.to_owned());
        }
    }
    Ok(found)
}

#[test]
fn styles_give_the_number_formats_the_office_shows() -> Result<(), Box<dyn StdError>> {
    let codes = codes()?;
    let workbook = sheetrs_xlsx::read(Cursor::new(package(&codes)?))?;
    let text = fs::read_to_string(format!("{DATA}/number_format_observations.jsonl"))?;
    let mut checked = 0;
    for (row, line) in text.lines().enumerate() {
        let value: serde_json::Value = serde_json::from_str(line)?;
        let found = workbook.number_format_of(
            0,
            CellPos {
                row: u32::try_from(row)?,
                col: 0,
            },
        );
        assert_eq!(
            found,
            value["fmt"].as_str().ok_or("fmt")?,
            "{}",
            value["src"]
        );
        checked += 1;
    }
    assert!(checked >= 140, "{checked}");
    Ok(())
}

/// The formats of the observations, written as the number styles of an ODS and read back, are of
/// the same kind (date, time, percentage, currency, number, text...).
#[test]
fn number_formats_survive_a_conversion_to_ods() -> Result<(), Box<dyn StdError>> {
    let codes = codes()?;
    let workbook = sheetrs_xlsx::read(Cursor::new(package(&codes)?))?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    let again = sheetrs_ods::read(Cursor::new(written.into_inner()))?;
    let mut differences = Vec::new();
    for (row, code) in (0u32..).zip(std::iter::repeat_n(None, 50).chain(codes.iter().map(Some))) {
        let pos = CellPos { row, col: 0 };
        let (before, after) = (
            workbook.number_format_of(0, pos),
            again.number_format_of(0, pos),
        );
        if sheetrs_io::number_format_kind(before) != sheetrs_io::number_format_kind(after) {
            differences.push(format!("{code:?}: {before:?} became {after:?}"));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

/// The digit codes of the sweep (`#`, `0`, `?`, `,` and `.` in every order up to five of them),
/// written as number styles of an ODS and read back, are of the kind that the oracle gives them.
#[test]
fn digit_codes_of_the_sweep_have_the_kind_of_the_oracle_in_ods() -> Result<(), Box<dyn StdError>> {
    let text = fs::read_to_string(format!("{DATA}/number_format_sweep.tsv"))?;
    let rows: Vec<(String, u16)> = text
        .lines()
        .filter_map(|line| {
            let mut fields = line.split('\t');
            let code = fields.next()?;
            let kind = fields.nth(1)?.parse::<u16>().ok()?;
            Some((code.to_owned(), kind & !1))
        })
        .collect();
    assert!(rows.len() > 3_900, "{}", rows.len());
    let codes: Vec<String> = rows.iter().map(|(code, _)| code.clone()).collect();
    let workbook = sheetrs_xlsx::read(Cursor::new(package(&codes)?))?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut written)?;
    let again = sheetrs_ods::read(Cursor::new(written.into_inner()))?;
    let mut differences = Vec::new();
    for (index, (code, kind)) in (50u32..).zip(&rows) {
        let found = again.number_format_of(0, CellPos { row: index, col: 0 });
        let ours = sheetrs_io::number_format_kind(found).code();
        if ours != *kind {
            differences.push(format!("{code:?}: {found:?} is kind {ours}, oracle {kind}"));
        }
    }
    assert!(
        differences.is_empty(),
        "{} differences:\n{}",
        differences.len(),
        differences.join("\n")
    );
    Ok(())
}

/// The differences between what the oracle shows for the formats of a written package and what the
/// reader gives: of the format shown, and of the kind of the format.
fn differences_with_the_oracle(
    name: &str,
) -> Result<(Vec<String>, Vec<String>), Box<dyn StdError>> {
    assert_eq!(
        std::env::var("SHEETRS_ORACLE_RUNNER").as_deref(),
        Ok("local")
    );
    let mut codes = codes()?;
    // Formats that no observation has yet, with the usual ones of the files of Excel.
    codes.extend(
        [
            "0.000",
            "#,##0.0",
            "0.0%",
            "yyyy-mm-dd;@",
            "[$-409]d-mmm-yy;@",
            "d/m/yy",
            "h:mm:ss.0",
            "[Red]-0.00",
            "0.00_);(0.00)",
            "@\" text\"",
            "\"Q\"0",
            "#,##0 \"kg\"",
            "[$USD] 0.00",
            "# ?/?;-# ?/?",
            "0.00E+000",
        ]
        .map(String::from),
    );
    let bytes = package(&codes)?;
    let path = Path::new(DIR).join(format!("{name}.xlsx"));
    fs::write(&path, &bytes)?;
    let output = path.with_extension("tsv");
    let result = Command::new("python3")
        .arg(format!("{ORACLE_DIR}/dump_formats.py"))
        .arg(&path)
        .arg(&output)
        .arg((50 + codes.len()).to_string())
        .output()?;
    assert!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    let workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    let mut shown_differences = Vec::new();
    let mut kind_differences = Vec::new();
    for (row, line) in fs::read_to_string(&output)?.lines().enumerate() {
        let fields: Vec<&str> = line.split('\t').collect();
        let shown = fields.get(2).copied().unwrap_or_default();
        let kind: u16 = fields
            .get(3)
            .and_then(|text| text.parse().ok())
            .unwrap_or(0);
        let found = workbook.number_format_of(
            0,
            CellPos {
                row: u32::try_from(row)?,
                col: 0,
            },
        );
        let source = if row < 50 {
            format!("built-in {row}")
        } else {
            codes[row - 50].clone()
        };
        if found != shown {
            shown_differences.push(format!("{source:?}: reader {found:?}, oracle {shown:?}"));
        }
        let ours = sheetrs_io::number_format_kind(found).code();
        if ours != (kind & !1) {
            kind_differences.push(format!(
                "{source:?}: kind reader {ours}, oracle {}",
                kind & !1
            ));
        }
    }
    Ok((shown_differences, kind_differences))
}

fn assert_none(differences: &[String]) {
    assert!(
        differences.is_empty(),
        "{} differences:\n{}",
        differences.len(),
        differences.join("\n")
    );
}

/// What the oracle shows for the formats of a written package is what the reader gives.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn formats_read_as_the_oracle() -> Result<(), Box<dyn StdError>> {
    assert_none(&differences_with_the_oracle("number_formats")?.0);
    Ok(())
}

/// The kind that the oracle gives to the formats of a written package is the one of the reader.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn format_kinds_read_as_the_oracle() -> Result<(), Box<dyn StdError>> {
    assert_none(&differences_with_the_oracle("number_format_kinds")?.1);
    Ok(())
}

#[test]
fn the_words_of_a_code_of_the_office_are_those_of_the_locale_of_the_document()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = sheetrs_core::Workbook::new();
    let style = workbook.style_for_format("NNNND");
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set_cell_style(CellPos { row: 0, col: 0 }, style);
    sheet.finish();
    let mut settings = workbook.settings().clone();
    settings.locale = Some(sheetrs_core::Locale::from_tag("es-CO")?);
    workbook.set_settings(settings);
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let read = sheetrs_xlsx::read(Cursor::new(written.into_inner()))?;
    assert_eq!(
        read.number_format_of(0, CellPos { row: 0, col: 0 }),
        r#"DDDD" "D"#
    );
    Ok(())
}
