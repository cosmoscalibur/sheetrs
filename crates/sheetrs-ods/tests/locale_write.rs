//! The locale of a workbook read from an ODS package is written into the `styles.xml` of the
//! package, which keeps the rest of the part.

use std::error::Error as StdError;
use std::io::{Cursor, Read, Write};

use sheetrs_core::Locale;
use sheetrs_ods::{read, write};

type TestResult = Result<(), Box<dyn StdError>>;

/// A package of one empty sheet, with the manifest, and `styles.xml` when `styles` is given.
fn package(styles: Option<&str>) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    package_with_manifest(styles, None)
}

/// As `package`, with the text of the manifest given instead of the usual one.
fn package_with_manifest(
    styles: Option<&str>,
    manifest: Option<&str>,
) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let content = r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" office:version="1.3"><office:body><office:spreadsheet><table:table table:name="S1"/></office:spreadsheet></office:body></office:document-content>"#;
    let entry = if styles.is_some() {
        r#"<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>"#
    } else {
        ""
    };
    let usual = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>{entry}</manifest:manifest>"#
    );
    let mut writer = zip::write::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    writer.start_file("mimetype", options)?;
    writer.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    writer.start_file("content.xml", options)?;
    writer.write_all(content.as_bytes())?;
    if let Some(styles) = styles {
        writer.start_file("styles.xml", options)?;
        writer.write_all(styles.as_bytes())?;
    }
    writer.start_file("META-INF/manifest.xml", options)?;
    writer.write_all(manifest.unwrap_or(&usual).as_bytes())?;
    Ok(writer.finish()?)
}

/// The tag of the locale of the settings of a workbook.
fn locale_tag(workbook: &sheetrs_core::Workbook) -> String {
    workbook
        .settings()
        .locale
        .as_ref()
        .map(sheetrs_core::Locale::tag)
        .unwrap_or_default()
}

fn styles(default_style: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:font-face-decls><style:font-face style:name="Liberation Sans" svg:font-family="Liberation Sans"/></office:font-face-decls><office:styles>{default_style}<style:style style:name="Heading" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style></office:styles></office:document-styles>"#
    )
}

const SPANISH: &str = r#"<style:default-style style:family="table-cell"><style:paragraph-properties style:tab-stop-distance="1.25cm"/><style:text-properties style:font-name="Liberation Sans" fo:language="es" fo:country="CO" style:language-asian="zh"/></style:default-style>"#;

/// The workbook of a package whose `styles.xml` is `styles`, written again with `locale`; the text
/// of the `styles.xml` that comes out and the workbook read from the result.
fn rewritten(
    styles: Option<&str>,
    locale: &str,
) -> Result<(Option<String>, sheetrs_core::Workbook), Box<dyn StdError>> {
    let (part, _, workbook) = rewritten_in(package(styles)?, locale)?;
    Ok((part, workbook))
}

/// As `rewritten` for a whole package, with the text of the manifest that comes out.
fn rewritten_in(
    package: Cursor<Vec<u8>>,
    locale: &str,
) -> Result<(Option<String>, String, sheetrs_core::Workbook), Box<dyn StdError>> {
    let mut workbook = read(package)?;
    let mut settings = workbook.settings().clone();
    settings.locale = Some(Locale::from_tag(locale)?);
    workbook.set_settings(settings);
    let mut bytes = Cursor::new(Vec::new());
    write(&workbook, &mut bytes)?;
    let bytes = bytes.into_inner();
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes.clone()))?;
    let part = match archive.by_name("styles.xml") {
        Ok(mut part) => {
            let mut text = String::new();
            part.read_to_string(&mut text)?;
            Some(text)
        }
        Err(_) => None,
    };
    let mut manifest = String::new();
    archive
        .by_name("META-INF/manifest.xml")?
        .read_to_string(&mut manifest)?;
    Ok((part, manifest, read(Cursor::new(bytes))?))
}

fn part_with_the_locale_changed() -> Result<String, Box<dyn StdError>> {
    let (part, _) = rewritten(Some(&styles(SPANISH)), "en-US")?;
    Ok(part.ok_or("the package lost its styles.xml")?)
}

#[test]
fn a_changed_locale_writes_its_language_and_country() -> TestResult {
    let part = part_with_the_locale_changed()?;
    assert!(part.contains(r#"fo:language="en""#) && part.contains(r#"fo:country="US""#));
    Ok(())
}

#[test]
fn a_changed_locale_removes_the_language_it_replaces() -> TestResult {
    let part = part_with_the_locale_changed()?;
    assert!(!part.contains(r#"fo:language="es""#));
    Ok(())
}

/// The fonts, the tab stops, the other language attributes and the other styles stay.
#[test]
fn a_changed_locale_keeps_the_rest_of_the_part() -> TestResult {
    let part = part_with_the_locale_changed()?;
    for kept in [
        r#"svg:font-family="Liberation Sans""#,
        r#"style:tab-stop-distance="1.25cm""#,
        r#"style:language-asian="zh""#,
        r#"style:name="Heading""#,
        r#"style:font-name="Liberation Sans""#,
    ] {
        assert!(part.contains(kept), "{kept} is not in {part}");
    }
    Ok(())
}

#[test]
fn a_changed_locale_is_read_back() -> TestResult {
    let (_, again) = rewritten(Some(&styles(SPANISH)), "en-US")?;
    assert_eq!(locale_tag(&again), "en-US");
    Ok(())
}

#[test]
fn the_same_locale_leaves_the_part_as_it_was() -> TestResult {
    let original = styles(SPANISH);
    let (part, again) = rewritten(Some(&original), "es-CO")?;
    assert_eq!(part.as_deref(), Some(original.as_str()));
    assert_eq!(locale_tag(&again), "es-CO");
    Ok(())
}

const DEFAULT_STYLES_WITHOUT_LANGUAGE: [&str; 4] = [
    r#"<style:default-style style:family="table-cell"/>"#,
    r#"<style:default-style style:family="table-cell"><style:paragraph-properties style:tab-stop-distance="1cm"/></style:default-style>"#,
    r#"<style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans"/></style:default-style>"#,
    "",
];

#[test]
fn a_default_style_without_language_gets_it() -> TestResult {
    for default_style in DEFAULT_STYLES_WITHOUT_LANGUAGE {
        let (part, _) = rewritten(Some(&styles(default_style)), "es-MX")?;
        let part = part.ok_or("the package lost its styles.xml")?;
        assert!(
            part.contains(r#"fo:language="es""#),
            "{default_style}: {part}"
        );
    }
    Ok(())
}

#[test]
fn a_default_style_without_language_gives_the_locale_back() -> TestResult {
    for default_style in DEFAULT_STYLES_WITHOUT_LANGUAGE {
        let (_, again) = rewritten(Some(&styles(default_style)), "es-MX")?;
        assert_eq!(locale_tag(&again), "es-MX", "{default_style}");
    }
    Ok(())
}

#[test]
fn a_default_style_without_language_keeps_the_other_styles() -> TestResult {
    for default_style in DEFAULT_STYLES_WITHOUT_LANGUAGE {
        let (part, _) = rewritten(Some(&styles(default_style)), "es-MX")?;
        let part = part.ok_or("the package lost its styles.xml")?;
        assert!(part.contains(r#"style:name="Heading""#), "{default_style}");
    }
    Ok(())
}

#[test]
fn a_package_without_styles_gets_the_part() -> TestResult {
    let (part, _, _) = rewritten_in(package(None)?, "es-CO")?;
    assert!(part.is_some_and(|text| text.contains(r#"fo:country="CO""#)));
    Ok(())
}

#[test]
fn a_package_without_styles_gets_the_manifest_entry() -> TestResult {
    let (_, manifest, _) = rewritten_in(package(None)?, "es-CO")?;
    assert!(
        manifest.contains(r#"manifest:full-path="styles.xml""#),
        "{manifest}"
    );
    Ok(())
}

#[test]
fn a_package_without_styles_gives_the_locale_back() -> TestResult {
    let (_, _, again) = rewritten_in(package(None)?, "es-CO")?;
    assert_eq!(locale_tag(&again), "es-CO");
    Ok(())
}

#[test]
fn an_empty_element_of_styles_gets_the_default_style() -> TestResult {
    let document = r#"<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.3"><office:styles/></office:document-styles>"#;
    let (part, again) = rewritten(Some(document), "de-DE")?;
    assert!(part.is_some_and(|text| text.contains(r#"fo:language="de""#)));
    assert_eq!(locale_tag(&again), "de-DE");
    Ok(())
}

#[test]
fn a_part_without_styles_cannot_hold_a_locale() -> TestResult {
    let document = r#"<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.3"/>"#;
    let mut workbook = read(package(Some(document))?)?;
    let mut settings = workbook.settings().clone();
    settings.locale = Some(Locale::from_tag("de-DE")?);
    workbook.set_settings(settings);
    let error = write(&workbook, Cursor::new(Vec::new()));
    assert!(matches!(error, Err(sheetrs_ods::Error::Unsupported(_))));
    Ok(())
}

#[test]
fn the_attributes_of_the_text_properties_are_copied_as_they_are() -> TestResult {
    let default_style = r#"<style:default-style style:family="table-cell"><style:text-properties style:font-name="A &amp; B" style:note="line&#10;two" fo:language="es" fo:country="CO"/></style:default-style>"#;
    let (part, _) = rewritten(Some(&styles(default_style)), "en-US")?;
    let part = part.ok_or("the package lost its styles.xml")?;
    assert!(part.contains(r#"style:font-name="A &amp; B""#), "{part}");
    assert!(part.contains("style:note=\"line&#10;two\""), "{part}");
    Ok(())
}

const PREFIXED_MANIFEST: &str = r#"<?xml version="1.0" encoding="UTF-8"?><m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" m:version="1.3"><m:file-entry m:full-path="/" m:media-type="application/vnd.oasis.opendocument.spreadsheet"/><m:file-entry m:full-path="content.xml" m:media-type="text/xml"/></m:manifest>"#;

#[test]
fn a_prefixed_manifest_gets_the_styles_part() -> TestResult {
    let (part, manifest, again) = rewritten_in(
        package_with_manifest(None, Some(PREFIXED_MANIFEST))?,
        "es-CO",
    )?;
    let _ = (manifest, again);
    assert!(part.is_some());
    Ok(())
}

#[test]
fn the_manifest_is_extended_with_its_own_prefix() -> TestResult {
    let (part, manifest, again) = rewritten_in(
        package_with_manifest(None, Some(PREFIXED_MANIFEST))?,
        "es-CO",
    )?;
    let _ = (part, again);
    assert!(
        manifest.contains(r#"<m:file-entry m:full-path="styles.xml" m:media-type="text/xml"/>"#),
        "{manifest}"
    );
    Ok(())
}

#[test]
fn a_prefixed_manifest_gives_the_locale_back() -> TestResult {
    let (part, manifest, again) = rewritten_in(
        package_with_manifest(None, Some(PREFIXED_MANIFEST))?,
        "es-CO",
    )?;
    let _ = (part, manifest);
    assert_eq!(locale_tag(&again), "es-CO");
    Ok(())
}

const EMPTY_MANIFEST: &str = r#"<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"/>"#;

#[test]
fn an_empty_manifest_element_gets_the_styles_part() -> TestResult {
    let (part, manifest, again) =
        rewritten_in(package_with_manifest(None, Some(EMPTY_MANIFEST))?, "es-CO")?;
    let _ = (manifest, again);
    assert!(part.is_some());
    Ok(())
}

#[test]
fn an_empty_manifest_element_gets_the_entry_of_the_styles() -> TestResult {
    let (part, manifest, again) =
        rewritten_in(package_with_manifest(None, Some(EMPTY_MANIFEST))?, "es-CO")?;
    let _ = (part, again);
    assert!(
        manifest.contains(r#"manifest:full-path="styles.xml""#),
        "{manifest}"
    );
    Ok(())
}

#[test]
fn an_empty_manifest_element_gives_the_locale_back() -> TestResult {
    let (part, manifest, again) =
        rewritten_in(package_with_manifest(None, Some(EMPTY_MANIFEST))?, "es-CO")?;
    let _ = (part, manifest);
    assert_eq!(locale_tag(&again), "es-CO");
    Ok(())
}
