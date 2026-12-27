//! The settings of the calculation that an ODS holds are read as the oracle reads them, and are
//! written and read back; `settings_load_observations.tsv` has what the oracle read from each case.

use std::error::Error as StdError;
use std::fs;
use std::io::Cursor;

use sheetrs_core::{DateSystem, SearchMode, Workbook};
use sheetrs_ods::{read, write};

const NAMESPACES: &str = r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0""#;

/// A package of one sheet whose spreadsheet starts with `settings`.
fn package(settings: &str) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let content = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content {NAMESPACES} office:version="1.3"><office:body><office:spreadsheet>{settings}<table:table table:name="S1"/></office:spreadsheet></office:body></office:document-content>"#
    );
    let mut writer = zip::write::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    writer.start_file("mimetype", options)?;
    std::io::Write::write_all(
        &mut writer,
        b"application/vnd.oasis.opendocument.spreadsheet",
    )?;
    writer.start_file("content.xml", options)?;
    std::io::Write::write_all(&mut writer, content.as_bytes())?;
    Ok(Cursor::new(writer.finish()?.into_inner()))
}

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

/// The minimum change as the oracle prints it: Rust spells an undefined number differently.
fn change_text(value: f64) -> String {
    if value.is_nan() {
        "nan".to_owned()
    } else {
        format!("{value:?}")
    }
}

/// The settings in the form of the observations: the properties of the document of the oracle.
fn rendered(workbook: &Workbook, labels: bool) -> String {
    let settings = workbook.settings();
    let flag = |value: bool| if value { "true" } else { "false" };
    format!(
        "{},{},{},{},{},{},{},{},{},{}",
        flag(!settings.case_sensitive),
        flag(settings.whole_cell),
        flag(settings.search == SearchMode::Wildcards),
        flag(settings.search == SearchMode::Regex),
        flag(settings.precision_as_shown),
        flag(settings.iteration.enabled),
        settings.iteration.steps,
        change_text(settings.iteration.minimum_change),
        flag(labels),
        null_date(workbook.date_system()),
    )
}

fn labels(workbook: &Workbook) -> bool {
    workbook.settings().label_lookup == sheetrs_core::LabelLookup::Automatic
}

fn observations() -> Result<Vec<(String, String)>, Box<dyn StdError>> {
    let cases = fs::read_to_string(CASES)?;
    let table = fs::read_to_string(TABLE)?;
    let mut found = Vec::new();
    for (case, seen) in cases.lines().zip(table.lines()) {
        let mut fields = case.split('\t');
        if fields.next() != Some("ods") {
            continue;
        }
        let fragment = fields.nth(1).unwrap_or_default().to_owned();
        let expected = seen.rsplit('\t').next().ok_or("observation")?.to_owned();
        found.push((fragment, expected));
    }
    Ok(found)
}

#[test]
fn the_settings_of_the_document_are_read_as_the_oracle_reads_them() -> Result<(), Box<dyn StdError>>
{
    let mut differences = Vec::new();
    for (fragment, expected) in observations()? {
        let workbook = read(package(&fragment)?)?;
        let got = rendered(&workbook, labels(&workbook));
        if got != expected {
            differences.push(format!("{fragment}: oracle {expected}, read {got}"));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

#[test]
fn the_settings_of_the_document_survive_writing_and_reading_again() -> Result<(), Box<dyn StdError>>
{
    for (fragment, expected) in observations()? {
        let workbook = read(package(&fragment)?)?;
        let mut bytes = Cursor::new(Vec::new());
        write(&workbook, &mut bytes)?;
        let again = read(Cursor::new(bytes.into_inner()))?;
        assert_eq!(rendered(&again, labels(&again)), expected, "{fragment}");
        assert_eq!(again.settings(), workbook.settings(), "{fragment}");
    }
    Ok(())
}

#[test]
fn locale_of_document_is_written_and_read() -> Result<(), Box<dyn StdError>> {
    let again = written_with_locale_and_read()?;
    assert_eq!(
        again.settings().locale,
        Some(sheetrs_core::Locale::from_tag("es-CO")?)
    );
    Ok(())
}

#[test]
fn the_locale_of_a_written_document_is_not_the_one_of_the_calculation()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(written_with_locale_and_read()?.locale().tag(), "en-US");
    Ok(())
}

/// A workbook that is not carried from a package gets the styles that hold its locale; this is the
/// workbook that is read back from them.
fn written_with_locale_and_read() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    assert_eq!(workbook.settings().locale, None);
    let mut settings = workbook.settings().clone();
    settings.locale = Some(sheetrs_core::Locale::from_tag("es-CO")?);
    workbook.set_settings(settings);
    let mut bytes = Cursor::new(Vec::new());
    write(&workbook, &mut bytes)?;
    Ok(read(Cursor::new(bytes.into_inner()))?)
}

/// The package of a document whose default style of cells has the locale `es-CO`, read.
fn read_with_a_default_style_of_es_co() -> Result<Workbook, Box<dyn StdError>> {
    // The default style of cells as the oracle writes it when its system locale is `es-CO`.
    let styles = r#"<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:styles><style:default-style style:family="table-cell"><style:paragraph-properties style:tab-stop-distance="1.25cm"/><style:text-properties style:font-name="Liberation Sans" fo:language="es" fo:country="CO"/></style:default-style></office:styles></office:document-styles>"#;
    let mut writer = zip::write::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    let base = package("")?.into_inner();
    let mut archive = zip::ZipArchive::new(Cursor::new(base))?;
    for index in 0..archive.len() {
        let mut file = archive.by_index(index)?;
        let name = file.name()?.into_owned();
        let mut data = Vec::new();
        std::io::Read::read_to_end(&mut file, &mut data)?;
        writer.start_file(name, options)?;
        std::io::Write::write_all(&mut writer, &data)?;
    }
    writer.start_file("styles.xml", options)?;
    std::io::Write::write_all(&mut writer, styles.as_bytes())?;
    Ok(read(Cursor::new(writer.finish()?.into_inner()))?)
}

#[test]
fn locale_of_default_style_is_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read_with_a_default_style_of_es_co()?;
    assert_eq!(
        workbook.settings().locale,
        Some(sheetrs_core::Locale::from_tag("es-CO")?)
    );
    Ok(())
}

// The office takes no locale from the file, so the calculation reads `en_US`.
#[test]
fn the_locale_of_the_default_style_is_not_the_one_of_the_calculation()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        read_with_a_default_style_of_es_co()?.locale().tag(),
        "en-US"
    );
    Ok(())
}

#[test]
fn opaque_attribute_with_markup_written_back() -> Result<(), Box<dyn StdError>> {
    let mut workbook = read(package("")?)?;
    let mut settings = workbook.settings().clone();
    settings.set_opaque("calculation-settings@null-year", "19\"3&0<");
    workbook.set_settings(settings);
    let mut bytes = Cursor::new(Vec::new());
    write(&workbook, &mut bytes)?;
    let bytes = bytes.into_inner();
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes.clone()))?;
    let mut content = String::new();
    std::io::Read::read_to_string(&mut archive.by_name("content.xml")?, &mut content)?;
    assert!(
        content.contains(r#"table:null-year="19&quot;3&amp;0&lt;""#),
        "{content}"
    );
    let again = read(Cursor::new(bytes))?;
    assert_eq!(
        again
            .settings()
            .opaque_value("calculation-settings@null-year"),
        Some("19\"3&0<")
    );
    Ok(())
}

fn with_styles(styles: &str) -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let mut writer = zip::write::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    let base = package("")?.into_inner();
    let mut archive = zip::ZipArchive::new(Cursor::new(base))?;
    for index in 0..archive.len() {
        let mut file = archive.by_index(index)?;
        let name = file.name()?.into_owned();
        let mut data = Vec::new();
        std::io::Read::read_to_end(&mut file, &mut data)?;
        writer.start_file(name, options)?;
        std::io::Write::write_all(&mut writer, &data)?;
    }
    writer.start_file("styles.xml", options)?;
    std::io::Write::write_all(&mut writer, styles.as_bytes())?;
    Ok(read(Cursor::new(writer.finish()?.into_inner()))?)
}

/// The styles of a document whose default style of cells has the face and the size attributes given.
fn default_font_styles(face: &str, size: &str) -> String {
    format!(
        r#"<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"><office:font-face-decls><style:font-face style:name="F1" svg:font-family="&apos;{face}&apos;"/></office:font-face-decls><office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="F1"{size}/></style:default-style></office:styles></office:document-styles>"#
    )
}

#[test]
fn the_default_font_gives_the_digit_width() -> Result<(), Box<dyn StdError>> {
    let read_digit = |face: &str, size: &str| -> Result<f64, Box<dyn StdError>> {
        Ok(with_styles(&default_font_styles(face, size))?.digit_twips())
    };
    assert_eq!(read_digit("Arial", r#" fo:font-size="12pt""#)?, 133.0);
    assert_eq!(read_digit("DejaVu Sans", r#" fo:font-size="10pt""#)?, 127.0);
    Ok(())
}

#[test]
fn a_default_style_without_a_size_is_10_points() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        with_styles(&default_font_styles("Calibri", ""))?.digit_twips(),
        101.0
    );
    Ok(())
}

#[test]
fn a_unit_that_is_not_a_length_of_print_leaves_the_digit_of_arial_10()
-> Result<(), Box<dyn StdError>> {
    let odd = with_styles(&default_font_styles("Arial", r#" fo:font-size="150%""#))?;
    assert_eq!(odd.digit_twips(), 111.0);
    Ok(())
}

#[test]
fn a_unit_that_is_not_a_length_of_print_gives_an_issue_for_the_default_font()
-> Result<(), Box<dyn StdError>> {
    let odd = with_styles(&default_font_styles("Arial", r#" fo:font-size="150%""#))?;
    assert!(odd.default_font_issue().is_some());
    Ok(())
}

#[test]
fn a_size_that_was_not_measured_is_not_extrapolated() -> Result<(), Box<dyn StdError>> {
    let large = with_styles(&default_font_styles("Arial", r#" fo:font-size="1000pt""#))?;
    assert_eq!(large.digit_twips(), 111.0);
    Ok(())
}

#[test]
fn a_size_that_was_not_measured_gives_an_issue_for_the_default_font()
-> Result<(), Box<dyn StdError>> {
    let large = with_styles(&default_font_styles("Arial", r#" fo:font-size="1000pt""#))?;
    assert!(large.default_font_issue().is_some());
    Ok(())
}

#[test]
fn the_family_can_be_the_attribute_of_the_style_with_no_face() -> Result<(), Box<dyn StdError>> {
    let attribute = with_styles(
        &default_font_styles("Arial", r#" fo:font-size="12pt""#)
            .replace(r#"style:font-name="F1""#, r#"fo:font-family="Arial""#),
    )?;
    assert_eq!(attribute.digit_twips(), 133.0);
    Ok(())
}

#[test]
fn a_document_without_styles_has_the_digit_of_arial_10() -> Result<(), Box<dyn StdError>> {
    assert_eq!(read(package("")?)?.digit_twips(), 111.0);
    Ok(())
}

#[test]
fn a_document_without_styles_gives_no_issue_for_the_default_font() -> Result<(), Box<dyn StdError>>
{
    assert_eq!(read(package("")?)?.default_font_issue(), None);
    Ok(())
}

#[test]
fn active_sheet_is_written_and_read() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    for name in ["A", "B&<C>", "D"] {
        workbook.sheet_builder(name).finish();
    }
    workbook.set_active_sheet(1)?;
    let mut bytes = Cursor::new(Vec::new());
    write(&workbook, &mut bytes)?;
    let read_back = read(Cursor::new(bytes.into_inner()))?;
    assert_eq!(read_back.active_sheet(), 1);
    Ok(())
}

#[test]
fn the_active_sheet_replaces_the_one_of_the_settings_of_a_package_that_was_read()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    for name in ["A", "B&<C>", "D"] {
        workbook.sheet_builder(name).finish();
    }
    workbook.set_active_sheet(1)?;
    let mut bytes = Cursor::new(Vec::new());
    write(&workbook, &mut bytes)?;
    let mut read_back = read(Cursor::new(bytes.into_inner()))?;
    // The package that was read carries its settings, whose view now shows another sheet.
    read_back.set_active_sheet(2)?;
    let mut bytes = Cursor::new(Vec::new());
    write(&read_back, &mut bytes)?;
    assert_eq!(read(Cursor::new(bytes.into_inner()))?.active_sheet(), 2);
    Ok(())
}

/// The bytes of the entry `name` of the package `bytes`.
fn entry(bytes: &[u8], name: &str) -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))?;
    let mut out = Vec::new();
    std::io::Read::read_to_end(&mut archive.by_name(name)?, &mut out)?;
    Ok(out)
}

const SETTINGS_WITHOUT_A_VIEW: &str = r#"<?xml version="1.0" encoding="UTF-8"?><office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" xmlns:ooo="http://openoffice.org/2004/office" office:version="1.4"><office:settings><config:config-item-set config:name="ooo:configuration-settings"><config:config-item config:name="AutoCalculate" config:type="boolean">true</config:config-item></config:config-item-set></office:settings></office:document-settings>"#;

/// A package of two sheets whose settings hold no view.
fn workbook_with_settings_without_a_view() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    workbook_with_settings(SETTINGS_WITHOUT_A_VIEW)
}

/// A package of two sheets with the `settings.xml` `settings`.
fn workbook_with_settings(settings: &str) -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let content = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content {NAMESPACES} office:version="1.3"><office:body><office:spreadsheet><table:table table:name="A"/><table:table table:name="B"/></office:spreadsheet></office:body></office:document-content>"#
    );
    let mut writer = zip::write::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for (name, text) in [
        ("mimetype", "application/vnd.oasis.opendocument.spreadsheet"),
        ("content.xml", content.as_str()),
        ("settings.xml", settings),
    ] {
        writer.start_file(name, options)?;
        std::io::Write::write_all(&mut writer, text.as_bytes())?;
    }
    Ok(read(Cursor::new(writer.finish()?.into_inner()))?)
}

#[test]
fn settings_without_a_view_are_written_as_they_were_when_the_active_sheet_is_the_same()
-> Result<(), Box<dyn StdError>> {
    let workbook = workbook_with_settings_without_a_view()?;
    assert_eq!(workbook.active_sheet(), 0);
    let mut unchanged = Cursor::new(Vec::new());
    write(&workbook, &mut unchanged)?;
    assert_eq!(
        entry(unchanged.get_ref(), "settings.xml")?,
        SETTINGS_WITHOUT_A_VIEW.as_bytes()
    );
    Ok(())
}

#[test]
fn the_active_sheet_is_written_in_settings_that_name_their_items_with_another_prefix()
-> Result<(), Box<dyn StdError>> {
    let settings = SETTINGS_WITHOUT_A_VIEW
        .replace("config:", "c:")
        .replace("xmlns:config=", "xmlns:c=")
        // The namespace holds the word too.
        .replace("xmlns:c:1.0", "xmlns:config:1.0");
    let mut workbook = workbook_with_settings(&settings)?;
    workbook.set_active_sheet(1)?;
    let mut bytes = Cursor::new(Vec::new());
    write(&workbook, &mut bytes)?;
    assert_eq!(read(Cursor::new(bytes.into_inner()))?.active_sheet(), 1);
    Ok(())
}

fn written_with_the_second_sheet_active() -> Result<Vec<u8>, Box<dyn StdError>> {
    let mut workbook = workbook_with_settings_without_a_view()?;
    workbook.set_active_sheet(1)?;
    let mut changed = Cursor::new(Vec::new());
    write(&workbook, &mut changed)?;
    Ok(changed.into_inner())
}

#[test]
fn settings_without_a_view_give_the_active_sheet_when_it_changes() -> Result<(), Box<dyn StdError>>
{
    let changed = written_with_the_second_sheet_active()?;
    assert_eq!(read(Cursor::new(changed))?.active_sheet(), 1);
    Ok(())
}

#[test]
fn settings_without_a_view_keep_their_items_when_the_active_sheet_changes()
-> Result<(), Box<dyn StdError>> {
    let changed = written_with_the_second_sheet_active()?;
    let text = String::from_utf8(entry(&changed, "settings.xml")?)?;
    assert!(text.contains("AutoCalculate"), "{text}");
    Ok(())
}
