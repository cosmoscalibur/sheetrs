//! The locale of a document, which an ODS keeps in the default style of its cells.

use std::io::BufRead;

use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, XmlVersion};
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

/// A `styles.xml` of the version `version` of the format whose default style of cells has the
/// language of `locale`.
pub(crate) fn part(locale: &Locale, version: &str) -> String {
    let tag = locale.tag();
    let (language, country) = tag.split_once('-').unwrap_or((&tag, ""));
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="{version}"><office:styles><style:default-style style:family="table-cell"><style:text-properties fo:language="{language}" fo:country="{country}"/></style:default-style></office:styles></office:document-styles>"#
    )
}
