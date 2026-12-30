//! `sheetrs lint`, run as the process it is.
#![cfg(not(target_family = "wasm"))]

use std::path::Path;
use std::process::{Command, Output};

use serde_json::Value as Json;
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};

mod scratch;

use scratch::Directory;

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn directory(name: &str) -> Result<Directory, Box<dyn std::error::Error>> {
    Ok(Directory::new(&format!("lint-{name}"))?)
}

/// A workbook with a volatile formula, a number typed in a formula and a formula that the model cannot read.
fn workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("Model");
    for (row, text) in [(0, "NOW()+1.5"), (1, "SUM(A20:A22)+")] {
        builder.set(
            CellPos { row, col: 1 },
            &Cell {
                value: Value::Number(0.0),
                formula: Some(Formula::Text(text.to_owned())),
                stale: false,
            },
        )?;
    }
    builder.finish();
    Ok(workbook)
}

/// Runs `sheetrs` in `directory`.
fn sheetrs(directory: &Path, arguments: &[&str]) -> Result<Output, Box<dyn std::error::Error>> {
    Ok(Command::new(env!("CARGO_BIN_EXE_sheetrs"))
        .current_dir(directory)
        .args(arguments)
        .output()?)
}

fn stdout(output: &Output) -> String {
    String::from_utf8_lossy(&output.stdout).into_owned()
}

fn stderr(output: &Output) -> String {
    String::from_utf8_lossy(&output.stderr).into_owned()
}

/// A directory that holds the workbook of [`workbook`] as `book.xlsx`.
fn directory_with_the_book(name: &str) -> Result<Directory, Box<dyn std::error::Error>> {
    let dir = directory(name)?;
    sheetrs_xlsx::write(&workbook()?, std::fs::File::create(dir.join("book.xlsx"))?)?;
    Ok(dir)
}

#[test]
fn a_lint_with_findings_exits_with_one() -> TestResult {
    let dir = directory_with_the_book("exit_findings")?;
    let text = sheetrs(&dir, &["lint", "book.xlsx"])?;
    assert_eq!(text.status.code(), Some(1), "{}", stderr(&text));
    Ok(())
}

#[test]
fn the_text_report_lists_a_finding_under_its_sheet() -> TestResult {
    let dir = directory_with_the_book("format_text")?;
    let text = sheetrs(&dir, &["lint", "book.xlsx"])?;
    let shown = stdout(&text);
    assert!(shown.contains("sheet Model\n"), "{shown}");
    Ok(())
}

#[test]
fn the_text_report_lists_a_finding_under_its_rule() -> TestResult {
    let dir = directory_with_the_book("format_text_rule")?;
    let text = sheetrs(&dir, &["lint", "book.xlsx"])?;
    let shown = stdout(&text);
    assert!(shown.contains(
        "  sheetrs/unreadable-formula\n    risk        B2  The formula =SUM(A20:A22)+ cannot be read.\n"
    ), "{shown}");
    Ok(())
}

/// The finding of the volatile function in the JSON report of the book of `name`.
fn volatile_finding(name: &str) -> Result<Json, Box<dyn std::error::Error>> {
    let dir = directory_with_the_book(name)?;
    let json = sheetrs(&dir, &["lint", "book.xlsx", "--format", "json"])?;
    let findings: Json = serde_json::from_str(&stdout(&json))?;
    Ok(findings
        .as_array()
        .ok_or("a list")?
        .iter()
        .find(|finding| finding["rule"] == "perfectxl/volatile-function")
        .ok_or("the volatile function")?
        .clone())
}

#[test]
fn the_json_report_gives_the_severity_of_a_finding() -> TestResult {
    assert_eq!(
        volatile_finding("format_json_severity")?["severity"],
        "observation"
    );
    Ok(())
}

#[test]
fn the_json_report_gives_the_scope_of_a_finding() -> TestResult {
    assert_eq!(volatile_finding("format_json_scope")?["scope"], "range");
    Ok(())
}

#[test]
fn the_json_report_gives_the_place_of_a_finding() -> TestResult {
    let volatile = volatile_finding("format_json_place")?;
    assert_eq!(volatile["sheet"], "Model");
    assert_eq!(volatile["range"], "B1");
    Ok(())
}

#[test]
fn the_sarif_report_is_of_the_version_2_1_0() -> TestResult {
    let dir = directory_with_the_book("format_sarif_version")?;
    let sarif = sheetrs(&dir, &["lint", "book.xlsx", "--format", "sarif"])?;
    let log: Json = serde_json::from_str(&stdout(&sarif))?;
    assert_eq!(log["version"], "2.1.0");
    Ok(())
}

#[test]
fn the_sarif_report_names_the_file() -> TestResult {
    let dir = directory_with_the_book("format_sarif")?;
    let sarif = sheetrs(&dir, &["lint", "book.xlsx", "--format", "sarif"])?;
    let log: Json = serde_json::from_str(&stdout(&sarif))?;
    assert_eq!(
        log["runs"][0]["artifacts"][0]["location"]["uri"],
        "book.xlsx"
    );
    Ok(())
}

#[test]
fn a_selection_without_findings_exits_with_zero() -> TestResult {
    let dir = directory_with_the_book("format_quiet")?;
    let quiet = sheetrs(
        &dir,
        &[
            "lint",
            "book.xlsx",
            "--select",
            "sheetrs/many-sheets,sheetrs/empty-sheet",
        ],
    )?;
    assert_eq!(quiet.status.code(), Some(0), "{}", stderr(&quiet));
    assert_eq!(
        stdout(&quiet),
        "0 findings: 0 risk, 0 weakness, 0 observation\n"
    );
    Ok(())
}

#[test]
fn the_selection_and_the_severity_narrow_the_findings() -> TestResult {
    let dir = directory_with_the_book("format_narrow")?;
    let risks = sheetrs(
        &dir,
        &[
            "lint",
            "book.xlsx",
            "--select",
            "perfectxl",
            "--severity",
            "risk",
            "--format",
            "json",
        ],
    )?;
    let findings: Json = serde_json::from_str(&stdout(&risks))?;
    assert!(findings.as_array().ok_or("a list")?.iter().all(|finding| {
        finding["severity"] == "risk"
            && finding["rule"]
                .as_str()
                .is_some_and(|rule| rule.starts_with("perfectxl/"))
    }));
    Ok(())
}

/// The directory of the book `book.xlsx` with the config `sheetrs-lint.toml` that selects only the volatile function.
fn directory_with_the_config(name: &str) -> Result<Directory, Box<dyn std::error::Error>> {
    let dir = directory_with_the_book(name)?;
    std::fs::write(
        dir.join("sheetrs-lint.toml"),
        "select = [\"perfectxl/volatile-function\"]\n",
    )?;
    Ok(dir)
}

/// The rules of the findings that a json report lists.
fn rules(output: &Output) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let findings: Json = serde_json::from_str(&stdout(output))?;
    Ok(findings
        .as_array()
        .ok_or("a list")?
        .iter()
        .filter_map(|finding| finding["rule"].as_str().map(str::to_owned))
        .collect())
}

/// The config of the current directory sets the settings.
#[test]
fn the_settings_come_from_the_config_of_the_current_directory() -> TestResult {
    let dir = directory_with_the_config("settings_current")?;
    let found = sheetrs(&dir, &["lint", "book.xlsx", "--format", "json"])?;
    assert_eq!(
        rules(&found)?,
        ["perfectxl/volatile-function"],
        "{}",
        stderr(&found)
    );
    Ok(())
}

#[test]
fn the_settings_come_from_the_file_that_config_names() -> TestResult {
    let dir = directory_with_the_config("settings_config")?;
    std::fs::write(
        dir.join("other.toml"),
        "select = [\"sheetrs\"]\nignore = [\"sheetrs/unreadable-formula\"]\n",
    )?;
    let other = sheetrs(&dir, &["lint", "book.xlsx", "--config", "other.toml"])?;
    assert_eq!(other.status.code(), Some(0), "{}", stdout(&other));
    Ok(())
}

#[test]
fn the_flags_win_over_the_config() -> TestResult {
    let dir = directory_with_the_config("settings_flags")?;
    std::fs::write(
        dir.join("other.toml"),
        "select = [\"sheetrs\"]\nignore = [\"sheetrs/unreadable-formula\"]\n",
    )?;
    let flags = sheetrs(
        &dir,
        &[
            "lint",
            "book.xlsx",
            "--config",
            "other.toml",
            "--select",
            "sheetrs/unreadable-formula,perfectxl/hardcoded-number-in-formula",
            "--ignore",
            "perfectxl/hardcoded-number-in-formula",
            "--format",
            "json",
        ],
    )?;
    assert_eq!(
        rules(&flags)?,
        ["sheetrs/unreadable-formula"],
        "{}",
        stdout(&flags)
    );
    Ok(())
}

/// A lint with `arguments` in a directory with the book `book.xlsx` and the config `bad.toml` exits with the code of
/// an error of use and writes `message` on the standard error.
fn is_an_error_of_use(name: &str, arguments: &[&str], message: &str) -> TestResult {
    let dir = directory_with_the_book(name)?;
    std::fs::write(
        dir.join("bad.toml"),
        "select = []\n[parameters]\nmax_sheet = 3\n",
    )?;
    let output = sheetrs(&dir, arguments)?;
    assert_eq!(output.status.code(), Some(2), "{arguments:?}");
    assert!(
        stderr(&output).contains(message),
        "{arguments:?}: {}",
        stderr(&output)
    );
    Ok(())
}

#[test]
fn a_config_with_an_unknown_parameter_is_an_error_of_use() -> TestResult {
    is_an_error_of_use(
        "error_parameter",
        &["lint", "book.xlsx", "--config", "bad.toml"],
        "bad.toml: line 3: max_sheet is not a parameter",
    )
}

#[test]
fn a_selection_that_names_no_rule_is_an_error_of_use() -> TestResult {
    is_an_error_of_use(
        "error_select",
        &["lint", "book.xlsx", "--select", "perfectxl/nothing"],
        "perfectxl/nothing in select names no rule",
    )
}

#[test]
fn an_unknown_format_is_an_error_of_use() -> TestResult {
    is_an_error_of_use(
        "error_format",
        &["lint", "book.xlsx", "--format", "xml"],
        "invalid value 'xml' for '--format <FORMAT>': it is one of text, json or sarif",
    )
}

#[test]
fn an_unknown_severity_is_an_error_of_use() -> TestResult {
    is_an_error_of_use(
        "error_severity",
        &["lint", "book.xlsx", "--severity", "high"],
        "invalid value 'high' for '--severity <SEVERITY>': it is one of risk, weakness or observation",
    )
}

#[test]
fn a_now_that_is_no_moment_is_an_error_of_use() -> TestResult {
    is_an_error_of_use(
        "error_now",
        &["lint", "book.xlsx", "--now", "not-a-moment"],
        "\"not-a-moment\" is not a moment: use local, utc, an offset such as +05:30, a timestamp such as 2026-11-27T14:30:00 or a serial date",
    )
}

#[test]
fn a_missing_book_is_an_error_of_use() -> TestResult {
    // The code of a file that is not there is 2 on Unix and on Windows, with a message of each system.
    let not_found = std::io::Error::from_raw_os_error(2).to_string();
    is_an_error_of_use("error_missing", &["lint", "missing.xlsx"], &not_found)
}

#[test]
fn a_lint_without_a_book_is_an_error_of_use() -> TestResult {
    is_an_error_of_use(
        "error_no_book",
        &["lint"],
        "required arguments were not provided",
    )
}

#[test]
fn a_lint_of_two_books_is_an_error_of_use() -> TestResult {
    is_an_error_of_use(
        "error_two_books",
        &["lint", "book.xlsx", "other.xlsx"],
        "unexpected argument 'other.xlsx'",
    )
}

#[test]
fn a_missing_config_is_an_error_of_use() -> TestResult {
    is_an_error_of_use(
        "error_config",
        &["lint", "book.xlsx", "--config", "absent.toml"],
        "absent.toml",
    )
}

/// Writes `workbook` as an XLSX whose core properties say it was created at `created`.
fn book_created(path: &Path, created: &str) -> TestResult {
    use std::io::Write;
    use zip::write::{SimpleFileOptions, ZipWriter};
    let mut plain = Vec::new();
    sheetrs_xlsx::write(&workbook()?, std::io::Cursor::new(&mut plain))?;
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(plain))?;
    let mut writer = ZipWriter::new(std::fs::File::create(path)?);
    for index in 0..archive.len() {
        if archive.by_index_raw(index)?.name()? == "_rels/.rels" {
            continue;
        }
        writer.raw_copy_file(archive.by_index_raw(index)?)?;
    }
    writer.start_file("_rels/.rels", SimpleFileOptions::default())?;
    write!(
        writer,
        r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>"#
    )?;
    writer.start_file("docProps/core.xml", SimpleFileOptions::default())?;
    write!(
        writer,
        r#"<?xml version="1.0" encoding="UTF-8"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/"><dcterms:created>{created}</dcterms:created></cp:coreProperties>"#
    )?;
    writer.finish()?;
    Ok(())
}

/// Whether a lint at the moment `now` of the book created in 2020 reports it as an old spreadsheet.
fn is_old_at(name: &str, now: &str) -> Result<bool, Box<dyn std::error::Error>> {
    let dir = directory(name)?;
    book_created(&dir.join("book.xlsx"), "2020-01-01T00:00:00Z")?;
    let output = sheetrs(
        &dir,
        &[
            "lint",
            "book.xlsx",
            "--now",
            now,
            "--select",
            "perfectxl/old-spreadsheet",
            "--format",
            "json",
        ],
    )?;
    let findings: Json = serde_json::from_str(&stdout(&output))?;
    Ok(!findings.as_array().ok_or("a list")?.is_empty())
}

#[test]
fn a_workbook_is_old_when_now_is_beyond_the_age_limit() -> TestResult {
    assert!(is_old_at("old-date", "2025-01-02")?, "a date");
    assert!(
        is_old_at("old-timestamp", "2030-06-15T12:00:00")?,
        "a timestamp"
    );
    Ok(())
}

#[test]
fn a_workbook_is_not_old_when_now_is_within_the_age_limit() -> TestResult {
    assert!(!is_old_at("young-date", "2024-12-30")?, "a date");
    assert!(
        !is_old_at("young-timestamp", "2021-06-15T12:00:00")?,
        "a timestamp"
    );
    Ok(())
}
