//! The locale of a document, which an ODS keeps in the default style of its cells.

use std::io::BufRead;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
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

fn attribute(tag: &BytesStart<'_>, local: &str) -> Option<String> {
    tag.attributes()
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == local)
        .map(|attribute| attribute.value.into_owned())
}

/// A `styles.xml` whose default style of cells has the language of `locale`.
pub(crate) fn part(locale: &Locale) -> String {
    let tag = locale.tag();
    let (language, country) = tag.split_once('-').unwrap_or((&tag, ""));
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:styles><style:default-style style:family="table-cell"><style:text-properties fo:language="{language}" fo:country="{country}"/></style:default-style></office:styles></office:document-styles>"#
    )
}
