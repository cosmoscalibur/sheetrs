//! The settings of the calculation that an XLSX holds are read as the oracle reads them, and are
//! written and read back; `settings_load_observations.tsv` has what the oracle read from each case.

use std::error::Error as StdError;
use std::fs;
use std::io::Cursor;

use sheetrs_core::{DateSystem, SearchMode, Workbook};
use sheetrs_xlsx::{read, write};

const CASES: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/settings_load_cases.tsv"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/settings_load_observations.tsv"
);

/// The date of serial number 0 as `year-month-day`.
fn null_date(system: DateSystem) -> String {
    let days = match system {
        DateSystem::Date1900 => -25_569,
        DateSystem::Date1904 => -24_107,
        DateSystem::Custom { zero } => zero,
    };
    let shifted = days + 719_468;
    let era = shifted.div_euclid(146_097);
    let day_of_era = shifted.rem_euclid(146_097);
    let year_of_era =
        (day_of_era - day_of_era / 1460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let month_part = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * month_part + 2) / 5 + 1;
    let month = if month_part < 10 {
        month_part + 3
    } else {
        month_part - 9
    };
    let year = year_of_era + era * 400 + i64::from(month <= 2);
    format!("{year:04}-{month:02}-{day:02}")
}

/// The settings in the form of the observations: the properties of the document of the oracle.
fn rendered(workbook: &Workbook, labels: bool) -> String {
    let settings = workbook.settings();
    let flag = |value: bool| if value { "true" } else { "false" };
    format!(
        "{},{},{},{},{},{},{},{:?},{},{}",
        flag(!settings.case_sensitive),
        flag(settings.whole_cell),
        flag(settings.search == SearchMode::Wildcards),
        flag(settings.search == SearchMode::Regex),
        flag(settings.precision_as_shown),
        flag(settings.iteration.enabled),
        settings.iteration.steps,
        settings.iteration.minimum_change,
        flag(labels),
        null_date(workbook.date_system()),
    )
}

fn observations() -> Result<Vec<(String, String)>, Box<dyn StdError>> {
    let cases = fs::read_to_string(CASES)?;
    let table = fs::read_to_string(TABLE)?;
    let mut found = Vec::new();
    for (case, seen) in cases.lines().zip(table.lines()) {
        let mut fields = case.split('\t');
        if fields.next() != Some("xlsx") {
            continue;
        }
        let fragment = fields.nth(1).unwrap_or_default().to_owned();
        let expected = seen.rsplit('\t').next().ok_or("observation")?.to_owned();
        found.push((fragment, expected));
    }
    Ok(found)
}

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// A package of one sheet whose workbook part holds `fragment` after its sheets.
fn workbook_with(fragment: &str) -> Result<Workbook, Box<dyn StdError>> {
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELATIONSHIPS}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#),
        ),
        (
            "xl/workbook.xml",
            format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>{fragment}</workbook>"#),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELATIONSHIPS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#),
        ),
    ];
    let mut writer = zip::write::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in parts {
        writer.start_file(name, zip::write::SimpleFileOptions::default())?;
        std::io::Write::write_all(&mut writer, content.as_bytes())?;
    }
    Ok(read(Cursor::new(writer.finish()?.into_inner()))?)
}

#[test]
fn settings_read() -> Result<(), Box<dyn StdError>> {
    let mut differences = Vec::new();
    for (fragment, expected) in observations()? {
        let workbook = workbook_with(&fragment)?;
        let got = rendered(&workbook, false);
        if got != expected {
            differences.push(format!("{fragment}: oracle {expected}, read {got}"));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

#[test]
fn settings_written() -> Result<(), Box<dyn StdError>> {
    for (fragment, expected) in observations()? {
        let workbook = workbook_with(&fragment)?;
        let mut bytes = Cursor::new(Vec::new());
        write(&workbook, &mut bytes)?;
        let again = read(Cursor::new(bytes.into_inner()))?;
        assert_eq!(rendered(&again, false), expected, "{fragment}");
    }
    Ok(())
}
