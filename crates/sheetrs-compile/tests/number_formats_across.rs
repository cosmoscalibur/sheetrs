//! The number format of each cell, through the readers and writers of both formats, as the oracle
//! shows it: the workbook that the office writes in ODS and in XLSX with a format for each cell
//! is read, written again in both formats, and loaded by the office, which gives the same code
//! and kind for each cell every time.

use std::error::Error as StdError;
use std::fs;
use std::io::Cursor;
use std::path::{Path, PathBuf};
use std::process::Command;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");
const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");
/// The first letter of a month has no element in ODS.
const FIRST_LETTER_OF_A_MONTH: &[&str] = &["MMMMM"];
/// The short am/pm has no element in ODS.
const SHORT_AM_PM: &[&str] = &["A/P"];
/// The year of an era has no element in ODS.
const YEAR_OF_AN_ERA: &[&str] = &["E", "EE", "GE.M.D"];
/// The office keeps the language of the digits in XLSX only.
const LANGUAGE_OF_THE_DIGITS: &[&str] = &["[DBNum1]0"];
/// The colors of the palette have no name in the reader.
const PALETTE_COLOR_WITHOUT_A_NAME: &[&str] = &["[COLOR3]0"];
/// The long date of the system is the pattern of the language, not the elements.
const LONG_DATE_OF_THE_SYSTEM: &[&str] = &["[$-F800]DDDD, MMMM DD, YYYY"];

/// The formats that the office writes in a document but ODS cannot say, or says another way.
fn formats_that_odf_cannot_say() -> Vec<&'static str> {
    [
        FIRST_LETTER_OF_A_MONTH,
        SHORT_AM_PM,
        YEAR_OF_AN_ERA,
        LANGUAGE_OF_THE_DIGITS,
        PALETTE_COLOR_WITHOUT_A_NAME,
        LONG_DATE_OF_THE_SYSTEM,
    ]
    .concat()
}

const ORACLE_DIR: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/oracle");

/// What the office shows for a row of a workbook: the code and the kind of the format of its first
/// cell, and the text that its cells show.
type Shown = (String, u16, Vec<String>);

/// What the office shows for each of the first `rows` rows of a workbook.
fn dump(path: &Path, rows: usize) -> Result<Vec<Shown>, Box<dyn StdError>> {
    let output = path.with_extension("tsv");
    let result = Command::new("python3")
        .arg(format!("{ORACLE_DIR}/dump_formats.py"))
        .arg(path)
        .arg(&output)
        .arg(rows.to_string())
        .output()?;
    assert!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    let mut found = Vec::new();
    for line in fs::read_to_string(&output)?.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        found.push((
            fields.get(2).copied().unwrap_or_default().to_owned(),
            fields
                .get(3)
                .and_then(|text| text.parse::<u16>().ok())
                .unwrap_or(0)
                & !1,
            fields
                .iter()
                .skip(4)
                .map(|text| (*text).to_owned())
                .collect(),
        ));
    }
    Ok(found)
}

/// The formats of the observations and of the usual files, then the digit codes of the sweep:
/// the codes to convert, and how many of them there are.
fn codes() -> Result<(Vec<String>, usize), Box<dyn StdError>> {
    let mut found: Vec<String> = Vec::new();
    for line in fs::read_to_string(format!("{DATA}/number_format_observations.jsonl"))?.lines() {
        let value: serde_json::Value = serde_json::from_str(line)?;
        if let Some(code) = value["fmt"].as_str()
            && !code.contains('\n')
            && !found.iter().any(|known| known == code)
        {
            found.push(code.to_owned());
        }
    }
    found.extend(
        [
            "0.000",
            "#,##0.0",
            "0.0%",
            "[$-409]D-MMM-YY",
            "H:MM:SS.0",
            "[RED]-0.00",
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
    let realistic = found.len();
    for (index, line) in fs::read_to_string(format!("{DATA}/number_format_sweep.tsv"))?
        .lines()
        .enumerate()
    {
        if index % 8 == 0
            && let Some(code) = line.split('\t').nth(1)
            && !found.iter().any(|known| known == code)
        {
            found.push(code.to_owned());
        }
    }
    Ok((found, realistic))
}

/// The workbook with a defined name added, so that a writer cannot hand back the package it was
/// read from.
fn touched(mut workbook: sheetrs_core::Workbook) -> sheetrs_core::Workbook {
    workbook.define_name_replacing(sheetrs_core::NamedExpression {
        name: "Probe".to_owned(),
        scope: None,
        expression: "$Sheet1.$A$1".to_owned(),
        hidden: false,
    });
    workbook
}

fn shown(
    workbook: &sheetrs_core::Workbook,
    rows: usize,
) -> Result<Vec<(String, u16)>, Box<dyn StdError>> {
    let mut found = Vec::new();
    for row in 0..rows {
        let code = workbook.number_format_of(
            0,
            sheetrs_core::CellPos {
                row: u32::try_from(row)?,
                col: 0,
            },
        );
        found.push((code.to_owned(), sheetrs_io::number_format_kind(code).code()));
    }
    Ok(found)
}

/// The rows where `found` has another code or kind than `expected`.
fn compare_codes(
    what: &str,
    codes: &[String],
    expected: &[Shown],
    found: &[(String, u16)],
    differences: &mut Vec<String>,
) {
    if expected.len() != found.len() {
        differences.push(format!(
            "{what}: {} rows of the oracle, {} of ours",
            expected.len(),
            found.len()
        ));
        return;
    }
    for (row, (want, got)) in expected.iter().zip(found).enumerate() {
        if (&want.0, want.1) != (&got.0, got.1) {
            differences.push(format!(
                "{what}: {:?}: oracle ({:?}, {}), ours {got:?}",
                codes.get(row),
                want.0,
                want.1
            ));
        }
    }
}

/// The rows where the office shows another kind or other texts for the written workbook than for
/// the one it was read from.
fn compare_shown(
    what: &str,
    codes: &[String],
    expected: &[Shown],
    found: &[Shown],
    differences: &mut Vec<String>,
) {
    if expected.len() < codes.len() || found.len() < codes.len() {
        differences.push(format!(
            "{what}: {} rows of the oracle and {} written for {} codes",
            expected.len(),
            found.len(),
            codes.len()
        ));
        return;
    }
    let mut parts = what.split(" written as ");
    let same_format = parts.next() == parts.next();
    for (row, (want, got)) in expected.iter().zip(found).take(codes.len()).enumerate() {
        if (same_format && want.1 != got.1) || want.2 != got.2 {
            differences.push(format!(
                "{what}: {:?}: oracle (kind {}, {:?}), written (kind {}, {:?}); codes {:?} and {:?}",
                codes.get(row),
                want.1,
                want.2,
                got.1,
                got.2,
                want.0,
                got.0
            ));
        }
    }
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn formats_survive_both_formats() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        std::env::var("SHEETRS_ORACLE_RUNNER").as_deref(),
        Ok("local")
    );
    let (codes, realistic) = codes()?;
    let directory = PathBuf::from(DIR).join("formats_across");
    fs::create_dir_all(&directory)?;
    let list = directory.join("codes.txt");
    fs::write(&list, codes.join("\n") + "\n")?;
    let result = Command::new("python3")
        .arg(format!("{ORACLE_DIR}/write_formats.py"))
        .arg(&list)
        .arg(&directory)
        .output()?;
    assert!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    let rows = codes.len();
    let ods = directory.join("formats.ods");
    let xlsx = directory.join("formats.xlsx");
    let expected_ods = dump(&ods, rows)?;
    let expected_xlsx = dump(&xlsx, rows)?;
    let mut differences = Vec::new();
    let from_ods = sheetrs_ods::read(Cursor::new(fs::read(&ods)?))?;
    let from_xlsx = sheetrs_xlsx::read(Cursor::new(fs::read(&xlsx)?))?;
    compare_codes(
        "read ods",
        &codes,
        &expected_ods,
        &shown(&from_ods, rows)?,
        &mut differences,
    );
    compare_codes(
        "read xlsx",
        &codes,
        &expected_xlsx,
        &shown(&from_xlsx, rows)?,
        &mut differences,
    );
    // Each workbook is written in both formats, which the office loads again; the formats of the
    // sweep are for the reading only.
    let converted = &codes[..realistic];
    let (from_ods, from_xlsx) = (touched(from_ods), touched(from_xlsx));
    for (name, workbook, expected) in [
        ("ods", &from_ods, &expected_ods),
        ("xlsx", &from_xlsx, &expected_xlsx),
    ] {
        let mut as_ods = Cursor::new(Vec::new());
        sheetrs_ods::write(workbook, &mut as_ods)?;
        let path = directory.join(format!("from_{name}.ods"));
        fs::write(&path, as_ods.into_inner())?;
        compare_shown(
            &format!("{name} written as ods"),
            converted,
            expected,
            &dump(&path, rows)?,
            &mut differences,
        );
        let mut as_xlsx = Cursor::new(Vec::new());
        sheetrs_xlsx::write(workbook, &mut as_xlsx)?;
        let path = directory.join(format!("from_{name}.xlsx"));
        fs::write(&path, as_xlsx.into_inner())?;
        compare_shown(
            &format!("{name} written as xlsx"),
            converted,
            expected,
            &dump(&path, rows)?,
            &mut differences,
        );
    }
    // A format of the list that shows no difference leaves it.
    let listed = formats_that_odf_cannot_say();
    for code in &listed {
        let marker = format!("Some({code:?})");
        if !differences.iter().any(|line| line.contains(&marker)) {
            differences.push(format!("{code:?} is listed and shows no difference"));
        }
    }
    differences.retain(|line| {
        !listed
            .iter()
            .any(|code| line.contains(&format!("Some({code:?})")))
    });
    assert!(
        differences.is_empty(),
        "{} differences:\n{}",
        differences.len(),
        differences.join("\n")
    );
    Ok(())
}

const CELLS: [&str; 14] = [
    "A1", "B1", "C1", "D1", "A3", "B2", "C9", "A5", "B5", "C5", "D5", "A100", "C100", "E7",
];

/// What the office shows for `CELLS` of a workbook: the code, the kind and the text.
fn dump_cells(path: &Path) -> Result<Vec<Shown>, Box<dyn StdError>> {
    let output = path.with_extension("cells.tsv");
    let result = Command::new("python3")
        .arg(format!("{ORACLE_DIR}/dump_cells.py"))
        .arg(path)
        .arg(&output)
        .args(CELLS)
        .output()?;
    assert!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    let mut found = Vec::new();
    for line in fs::read_to_string(&output)?.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        found.push((
            fields.get(1).copied().unwrap_or_default().to_owned(),
            fields
                .get(2)
                .and_then(|text| text.parse::<u16>().ok())
                .unwrap_or(0)
                & !1,
            vec![fields.get(3).copied().unwrap_or_default().to_owned()],
        ));
    }
    Ok(found)
}

fn cell_formats(
    workbook: &sheetrs_core::Workbook,
) -> Result<Vec<(String, u16)>, Box<dyn StdError>> {
    let mut found = Vec::new();
    for address in CELLS {
        let reference = sheetrs_core::CellRef::from_a1(address)?;
        let code = workbook.number_format_of(
            0,
            sheetrs_core::CellPos {
                row: reference.row.index,
                col: reference.col.index,
            },
        );
        found.push((code.to_owned(), sheetrs_io::number_format_kind(code).code()));
    }
    Ok(found)
}

/// The formats of rows and columns, which the cells without a format of their own take, survive
/// reading and writing in both formats.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn line_formats_survive_both_formats() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        std::env::var("SHEETRS_ORACLE_RUNNER").as_deref(),
        Ok("local")
    );
    let directory = PathBuf::from(DIR).join("line_formats");
    fs::create_dir_all(&directory)?;
    let result = Command::new("python3")
        .arg(format!("{ORACLE_DIR}/write_line_formats.py"))
        .arg(&directory)
        .output()?;
    assert!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    let labels: Vec<String> = CELLS.iter().map(|cell| (*cell).to_owned()).collect();
    let mut differences = Vec::new();
    for name in ["ods", "xlsx"] {
        let path = directory.join(format!("lines.{name}"));
        let expected = dump_cells(&path)?;
        let bytes = Cursor::new(fs::read(&path)?);
        let workbook = if name == "ods" {
            sheetrs_ods::read(bytes)?
        } else {
            sheetrs_xlsx::read(bytes)?
        };
        compare_codes(
            &format!("read {name}"),
            &labels,
            &expected,
            &cell_formats(&workbook)?,
            &mut differences,
        );
        let workbook = touched(workbook);
        let mut as_ods = Cursor::new(Vec::new());
        sheetrs_ods::write(&workbook, &mut as_ods)?;
        let written = directory.join(format!("from_{name}.ods"));
        fs::write(&written, as_ods.into_inner())?;
        compare_shown(
            &format!("{name} written as ods"),
            &labels,
            &expected,
            &dump_cells(&written)?,
            &mut differences,
        );
        let mut as_xlsx = Cursor::new(Vec::new());
        sheetrs_xlsx::write(&workbook, &mut as_xlsx)?;
        let written = directory.join(format!("from_{name}.xlsx"));
        fs::write(&written, as_xlsx.into_inner())?;
        compare_shown(
            &format!("{name} written as xlsx"),
            &labels,
            &expected,
            &dump_cells(&written)?,
            &mut differences,
        );
    }
    assert!(
        differences.is_empty(),
        "{} differences:\n{}",
        differences.len(),
        differences.join("\n")
    );
    Ok(())
}
