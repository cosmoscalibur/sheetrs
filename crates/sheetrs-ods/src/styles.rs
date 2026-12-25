//! The locale of a document, which an ODS keeps in the default style of its cells.

use std::io::BufRead;

use quick_xml::events::{BytesEnd, BytesStart, Event};
use quick_xml::{Reader, Writer, XmlVersion};
use sheetrs_core::Locale;

/// The locale of the default style of cells of `styles.xml`: the language and country of its text
/// properties. `None` when it names none or the locale has no table.
pub(crate) fn document_locale<R: BufRead>(source: R) -> Option<Locale> {
    let mut reader = Reader::from_reader(source);
    let mut buffer = Vec::new();
    let mut inside = false;
    loop {
        buffer.clear();
        match reader.read_event_into(&mut buffer).ok()? {
            Event::Start(tag) if tag.local_name().as_ref() == "default-style" => {
                inside = attribute(&tag, "family").as_deref() == Some("table-cell");
            }
            Event::End(tag) if tag.local_name().as_ref() == "default-style" => inside = false,
            Event::Empty(tag) | Event::Start(tag)
                if inside && tag.local_name().as_ref() == "text-properties" =>
            {
                let language = attribute(&tag, "language")?;
                let country = attribute(&tag, "country")?;
                return Locale::from_tag(&format!("{language}-{country}")).ok();
            }
            Event::Eof => return None,
            _ => {}
        }
    }
}

/// Whether the default style of cells of `styles.xml` wraps text (`fo:wrap-option="wrap"`).
pub(crate) fn default_wraps<R: BufRead>(source: R) -> bool {
    let mut reader = Reader::from_reader(source);
    let mut buffer = Vec::new();
    let mut inside = false;
    loop {
        buffer.clear();
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(tag)) if tag.local_name().as_ref() == "default-style" => {
                inside = attribute(&tag, "family").as_deref() == Some("table-cell");
            }
            Ok(Event::End(tag)) if tag.local_name().as_ref() == "default-style" => inside = false,
            Ok(Event::Empty(tag) | Event::Start(tag))
                if inside && tag.local_name().as_ref() == "table-cell-properties" =>
            {
                return attribute(&tag, "wrap-option").as_deref() == Some("wrap");
            }
            Ok(Event::Eof) | Err(_) => return false,
            _ => {}
        }
    }
}

/// The name and size in points of the font of the default style of cells of `styles.xml`. The
/// name is the family the `style:font-face` it names gives, the name itself, or the `fo:font-family`
/// of the style; a size that is absent is 10 points, as the office reads it. `Ok(None)` when the
/// style names no font; `Err` with the reason when `styles.xml` cannot be read or the size is in a
/// unit other than points, millimeters, centimeters or inches.
pub(crate) fn default_font<R: BufRead>(source: R) -> Result<Option<(String, f64)>, String> {
    let mut reader = Reader::from_reader(source);
    let mut buffer = Vec::new();
    let mut inside = false;
    let mut faces = std::collections::HashMap::new();
    loop {
        buffer.clear();
        match reader
            .read_event_into(&mut buffer)
            .map_err(|error| error.to_string())?
        {
            Event::Empty(tag) | Event::Start(tag) if tag.local_name().as_ref() == "font-face" => {
                if let (Some(name), Some(family)) =
                    (attribute(&tag, "name"), attribute(&tag, "font-family"))
                {
                    faces.insert(name, family.trim_matches(['\'', '"']).to_owned());
                }
            }
            Event::Start(tag) if tag.local_name().as_ref() == "default-style" => {
                inside = attribute(&tag, "family").as_deref() == Some("table-cell");
            }
            Event::End(tag) if tag.local_name().as_ref() == "default-style" => inside = false,
            Event::Empty(tag) | Event::Start(tag)
                if inside && tag.local_name().as_ref() == "text-properties" =>
            {
                // The family is the one the face names, or the attribute of the style itself.
                let Some(named) =
                    attribute(&tag, "font-name").or_else(|| attribute(&tag, "font-family"))
                else {
                    return Ok(None);
                };
                let family = faces.get(&named).cloned().unwrap_or(named);
                let size = match attribute(&tag, "font-size") {
                    None => 10.0,
                    Some(text) => points(&text).ok_or("the size of the font is not in points")?,
                };
                return Ok(Some((family, size)));
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// A length in points; `None` for a unit other than `pt`, `mm`, `cm` and `in`.
fn points(text: &str) -> Option<f64> {
    let text = text.trim();
    let (number, factor) = [
        ("pt", 1.0),
        ("mm", 72.0 / 25.4),
        ("cm", 72.0 / 2.54),
        ("in", 72.0),
    ]
    .iter()
    .find_map(|(unit, factor)| text.strip_suffix(unit).map(|number| (number, *factor)))?;
    number
        .trim()
        .parse::<f64>()
        .ok()
        .map(|value| value * factor)
}

fn attribute(tag: &BytesStart<'_>, local: &str) -> Option<String> {
    tag.attributes()
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == local)
        .and_then(|attribute| attribute.normalized_value(XmlVersion::Implicit1_0).ok())
        .map(std::borrow::Cow::into_owned)
}

/// A `styles.xml` of the version `version` of the format with the styles `named`, whose default
/// style of cells has the language of `locale` when there is one.
pub(crate) fn part(locale: Option<&Locale>, named: &str, version: &str) -> String {
    let default = locale.map_or_else(String::new, |locale| {
        let tag = locale.tag();
        let (language, country) = tag.split_once('-').unwrap_or((&tag, ""));
        format!(
            r#"<style:default-style style:family="table-cell"><style:text-properties fo:language="{language}" fo:country="{country}"/></style:default-style>"#
        )
    });
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="{version}"><office:styles>{default}{named}</office:styles></office:document-styles>"#
    )
}

const STYLE_NAMESPACES: &str = r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0""#;

/// The `styles.xml` of a package, `source`, with the language and country of `locale` in the text
/// properties of the default style of cells. The rest is copied event by event, so the fonts,
/// fills and borders that the part holds stay as they were: the attributes of the language are
/// replaced where they are, and added to the text properties, to the default style or to the
/// styles of the document when those are missing.
///
/// # Errors
///
/// A message when `source` is not XML, or has neither a default style of cells nor
/// `office:styles` to hold one.
pub(crate) fn with_locale(source: &[u8], locale: &Locale) -> Result<Vec<u8>, String> {
    let tag = locale.tag();
    let (language, country) = tag.split_once('-').unwrap_or((&tag, ""));
    let properties = format!(
        r#"<style:text-properties {STYLE_NAMESPACES} fo:language="{language}" fo:country="{country}"/>"#
    );
    let default_style = format!(
        r#"<style:default-style {STYLE_NAMESPACES} style:family="table-cell">{properties}</style:default-style>"#
    );
    let has_default = has_default_style(source);
    let failure = |error: &dyn ToString| error.to_string();
    let mut reader = Reader::from_reader(source);
    let mut writer = Writer::new(Vec::new());
    let mut buffer = Vec::new();
    let (mut inside, mut has_properties, mut found_styles) = (false, false, false);
    loop {
        buffer.clear();
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| failure(&error))?;
        let name = |start: &BytesStart<'_>| start.local_name().as_ref().to_owned();
        match &event {
            Event::Eof => break,
            Event::Start(start) if name(start) == "default-style" => {
                inside = is_cell_style(start);
                has_properties = false;
            }
            Event::Empty(start) if name(start) == "default-style" && is_cell_style(start) => {
                writer
                    .write_event(Event::Start(start.borrow()))
                    .map_err(|error| failure(&error))?;
                write_text(&mut writer, &properties)?;
                writer
                    .write_event(Event::End(BytesEnd::new(start.name().as_ref().to_owned())))
                    .map_err(|error| failure(&error))?;
                continue;
            }
            Event::End(end) if name_of(end) == "default-style" && inside => {
                if !has_properties {
                    write_text(&mut writer, &properties)?;
                }
                inside = false;
            }
            Event::Empty(start) | Event::Start(start)
                if inside && name(start) == "text-properties" =>
            {
                has_properties = true;
                let rewritten = replace_language(start, language, country)?;
                let wrapped = if matches!(event, Event::Empty(_)) {
                    Event::Empty(rewritten)
                } else {
                    Event::Start(rewritten)
                };
                writer
                    .write_event(wrapped)
                    .map_err(|error| failure(&error))?;
                continue;
            }
            Event::Start(start) if name(start) == "styles" && !has_default => {
                found_styles = true;
                writer
                    .write_event(event.borrow())
                    .map_err(|error| failure(&error))?;
                write_text(&mut writer, &default_style)?;
                continue;
            }
            Event::Empty(start) if name(start) == "styles" && !has_default => {
                found_styles = true;
                writer
                    .write_event(Event::Start(start.borrow()))
                    .map_err(|error| failure(&error))?;
                write_text(&mut writer, &default_style)?;
                writer
                    .write_event(Event::End(BytesEnd::new(start.name().as_ref().to_owned())))
                    .map_err(|error| failure(&error))?;
                continue;
            }
            _ => {}
        }
        writer
            .write_event(event.borrow())
            .map_err(|error| failure(&error))?;
    }
    if !has_default && !found_styles {
        return Err("styles.xml has no office:styles for the default style of cells".to_owned());
    }
    Ok(writer.into_inner())
}

fn name_of(end: &BytesEnd<'_>) -> String {
    end.local_name().as_ref().to_owned()
}

fn is_cell_style(tag: &BytesStart<'_>) -> bool {
    attribute(tag, "family").as_deref() == Some("table-cell")
}

fn write_text(writer: &mut Writer<Vec<u8>>, text: &str) -> Result<(), String> {
    std::io::Write::write_all(writer.get_mut(), text.as_bytes()).map_err(|error| error.to_string())
}

/// Whether `source` has a default style of cells anywhere.
fn has_default_style(source: &[u8]) -> bool {
    let mut reader = Reader::from_reader(source);
    let mut buffer = Vec::new();
    loop {
        buffer.clear();
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(tag) | Event::Empty(tag))
                if tag.local_name().as_ref() == "default-style" && is_cell_style(&tag) =>
            {
                return true;
            }
            Ok(Event::Eof) | Err(_) => return false,
            _ => {}
        }
    }
}

/// `tag` with the values of its `fo:language` and `fo:country` attributes replaced, and the
/// attributes added when it has none. The other attributes are copied as they are.
fn replace_language(
    tag: &BytesStart<'_>,
    language: &str,
    country: &str,
) -> Result<BytesStart<'static>, String> {
    let mut rewritten = BytesStart::new(tag.name().as_ref().to_owned());
    let (mut has_language, mut has_country) = (false, false);
    for found in tag.attributes() {
        let found = found.map_err(|error| error.to_string())?;
        let key = found.key.as_ref().to_owned();
        match found.key.as_ref() {
            "fo:language" => {
                has_language = true;
                rewritten.push_attribute((key.as_str(), language));
            }
            "fo:country" => {
                has_country = true;
                rewritten.push_attribute((key.as_str(), country));
            }
            _ => rewritten.push_attribute(quick_xml::events::attributes::Attribute {
                key: found.key,
                value: std::borrow::Cow::Owned(found.value.into_owned()),
            }),
        }
    }
    if !has_language {
        rewritten.push_attribute(("fo:language", language));
    }
    if !has_country {
        rewritten.push_attribute(("fo:country", country));
    }
    Ok(rewritten)
}
