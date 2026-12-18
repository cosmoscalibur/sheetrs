//! The namespace of the elements of a part: `LibreOffice` reads the elements that are in the
//! namespace of spreadsheets, whatever their prefix, and no others.

use std::io::BufRead;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

use crate::Error;
use crate::xml::skip_element;

/// The namespaces of spreadsheets that `LibreOffice` reads: the one of Transitional Open XML and
/// the one of Strict (`observe_strict.py`).
pub(crate) const MAIN_NAMESPACES: [&str; 2] = [
    "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "http://purl.oclc.org/ooxml/spreadsheetml/main",
];

/// The namespaces that the elements of a part have been given, by the prefix they are bound to
/// (the empty one is the default), and whether each open element is in the namespace of
/// spreadsheets.
#[derive(Default)]
pub(crate) struct Namespaces {
    bindings: Vec<(usize, String, String)>,
    open: Vec<bool>,
}

impl Namespaces {
    /// Opens `element`, binding the prefixes it declares, and says whether it is in the namespace
    /// of spreadsheets: `LibreOffice` reads no other element.
    pub(crate) fn open(&mut self, element: &BytesStart<'_>, part: &str) -> Result<bool, Error> {
        let depth = self.open.len();
        let raw: &str = element.as_ref();
        if raw.contains("xmlns") {
            for attribute in element.attributes() {
                let attribute = attribute.map_err(|source| Error::xml(part, source.into()))?;
                let key = attribute.key.as_ref();
                let prefix = if key == "xmlns" {
                    Some("")
                } else {
                    key.strip_prefix("xmlns:")
                };
                if let Some(prefix) = prefix {
                    self.bindings.push((
                        depth,
                        prefix.to_owned(),
                        attribute.value.clone().into_owned(),
                    ));
                }
            }
        }
        let qualified = element.name();
        let name: &str = qualified.as_ref();
        let prefix = name.split_once(':').map_or("", |(prefix, _)| prefix);
        let inside = self
            .bindings
            .iter()
            .rev()
            .find(|(_, bound, _)| bound == prefix)
            .is_some_and(|(_, _, uri)| MAIN_NAMESPACES.contains(&uri.as_str()))
            // `LibreOffice` ignores everything inside an element that it does not read.
            && self.open.last().copied().unwrap_or(true);
        self.open.push(inside);
        Ok(inside)
    }

    /// Closes the innermost open element and says whether it was in the namespace of spreadsheets.
    pub(crate) fn close(&mut self) -> bool {
        let inside = self.open.pop().unwrap_or(false);
        let depth = self.open.len();
        while self.bindings.last().is_some_and(|(at, _, _)| *at >= depth) {
            self.bindings.pop();
        }
        inside
    }
}

impl Namespaces {
    /// How many elements are open.
    pub(crate) fn depth(&self) -> usize {
        self.open.len()
    }

    /// Tracks `event` and says whether the caller reads it: an element that is not in the
    /// namespace of spreadsheets is skipped with what it holds. A caller that reads the end of a
    /// start element it handles itself calls [`Namespaces::close`] for it.
    pub(crate) fn filter<R: BufRead>(
        &mut self,
        reader: &mut Reader<R>,
        event: &Event<'_>,
        part: &str,
    ) -> Result<bool, Error> {
        match event {
            Event::Start(element) => {
                if self.open(element, part)? {
                    Ok(true)
                } else {
                    skip_element(reader, element, part)?;
                    self.close();
                    Ok(false)
                }
            }
            Event::Empty(element) => {
                let inside = self.open(element, part)?;
                self.close();
                Ok(inside)
            }
            Event::End(_) => {
                self.close();
                Ok(true)
            }
            _ => Ok(true),
        }
    }
}

/// How many bytes of a part are looked at to find out how its root element names itself.
pub(crate) const ROOT_BYTES: usize = 16 * 1024;

/// Whether the root element in `start`, the first bytes of a part, is named with a prefix or binds
/// a prefix to the namespace of spreadsheets.
pub(crate) fn names_with_prefix(start: &[u8]) -> bool {
    let mut reader = Reader::from_reader(&start[..start.len().min(ROOT_BYTES)]);
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element) | Event::Empty(element)) => {
                if element.name().as_ref().contains(':') {
                    return true;
                }
                return element.attributes().flatten().any(|attribute| {
                    attribute.key.as_ref().starts_with("xmlns:")
                        && MAIN_NAMESPACES
                            .iter()
                            .any(|uri| attribute.value.as_ref() == *uri)
                });
            }
            Ok(Event::Eof) | Err(_) => return false,
            Ok(_) => {}
        }
    }
}

/// The prefixes and the default namespace that each open element sees, to find the namespace of
/// an element.
#[derive(Default)]
struct Scopes {
    /// For each open element, the prefixes it binds (`""` is the default namespace).
    bound: Vec<Vec<(String, String)>>,
}

impl Scopes {
    fn push(&mut self, element: &BytesStart<'_>) {
        let mut here = Vec::new();
        for attribute in element.attributes().with_checks(false).flatten() {
            let key = attribute.key.as_ref();
            let prefix = if key == "xmlns" {
                Some(String::new())
            } else {
                key.strip_prefix("xmlns:").map(str::to_owned)
            };
            if let Some(prefix) = prefix {
                here.push((prefix, attribute.value.as_ref().to_owned()));
            }
        }
        self.bound.push(here);
    }

    fn pop(&mut self) {
        self.bound.pop();
    }

    /// The namespace bound to `prefix` here.
    fn uri(&self, prefix: &str) -> Option<&str> {
        self.bound
            .iter()
            .rev()
            .flat_map(|scope| scope.iter().rev())
            .find(|(bound, _)| bound == prefix)
            .map(|(_, uri)| uri.as_str())
            .filter(|uri| !uri.is_empty())
    }
}

/// `bytes` with every element of the namespace of spreadsheets written without a prefix, in the
/// namespace that the element declares for itself, and every other element in the namespace it
/// had, so that the part reads the same and its elements are the ones that the readers and the
/// writers of the crate know by name.
///
/// # Errors
///
/// [`Error::Xml`] when `bytes` is not well-formed XML.
pub(crate) fn unprefixed(bytes: &[u8], part: &str) -> Result<Vec<u8>, Error> {
    use quick_xml::events::{BytesEnd, attributes::Attribute};
    use std::borrow::Cow;

    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().check_end_names = false;
    let mut writer = quick_xml::Writer::new(Vec::with_capacity(bytes.len()));
    let mut scopes = Scopes::default();
    // The default namespace that the output has at each open element, with the name it has there.
    let mut written_default: Vec<Option<String>> = vec![None];
    let mut names: Vec<String> = Vec::new();
    let mut buf = Vec::new();
    loop {
        buf.clear();
        let event = reader
            .read_event_into(&mut buf)
            .map_err(|source| Error::xml(part, source))?;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let empty = matches!(event, Event::Empty(_));
                scopes.push(element);
                let qualified = element.name().as_ref().to_owned();
                let (prefix, local) = qualified
                    .split_once(':')
                    .map_or(("", qualified.as_str()), |(prefix, local)| (prefix, local));
                // The namespace the element is in, and the one an unprefixed child of it is in.
                let uri = scopes.uri(prefix).map(str::to_owned);
                let inherited = scopes.uri("").map(str::to_owned);
                let in_main = uri
                    .as_deref()
                    .is_some_and(|uri| MAIN_NAMESPACES.contains(&uri));
                let name = if in_main {
                    local.to_owned()
                } else {
                    qualified.clone()
                };
                // An element without a prefix is in the default namespace of the output, which
                // is declared again wherever it is not the one the element had.
                let own_default = in_main || prefix.is_empty();
                let wanted = if in_main { uri.clone() } else { inherited };
                let before = written_default.last().cloned().flatten();
                let mut start = BytesStart::new(name.clone());
                if own_default && wanted != before {
                    start.push_attribute(("xmlns", wanted.as_deref().unwrap_or_default()));
                }
                for attribute in element.attributes().with_checks(false).flatten() {
                    // The default namespace of the element is the one written above.
                    if attribute.key.as_ref() == "xmlns" {
                        continue;
                    }
                    start.push_attribute(Attribute {
                        key: attribute.key,
                        value: Cow::Owned(attribute.value.into_owned()),
                    });
                }
                let now = if own_default { wanted } else { before };
                if empty {
                    scopes.pop();
                    writer
                        .write_event(Event::Empty(start))
                        .map_err(|source| Error::xml(part, source.into()))?;
                } else {
                    names.push(name);
                    written_default.push(now);
                    writer
                        .write_event(Event::Start(start))
                        .map_err(|source| Error::xml(part, source.into()))?;
                }
            }
            Event::End(_) => {
                scopes.pop();
                written_default.pop();
                let name = names.pop().unwrap_or_default();
                writer
                    .write_event(Event::End(BytesEnd::new(name)))
                    .map_err(|source| Error::xml(part, source.into()))?;
            }
            Event::Eof => return Ok(writer.into_inner()),
            other => writer
                .write_event(other)
                .map_err(|source| Error::xml(part, source.into()))?,
        }
    }
}

/// A part of the package as the readers see it: as it is in the package, or, when the part names
/// its elements with a prefix, rewritten without prefixes (see [`unprefixed`]).
pub(crate) enum Source<'a, R: std::io::Read + std::io::Seek> {
    /// The entry of the package.
    Entry(std::io::BufReader<zip::read::ZipFile<'a, R>>),
    /// The part after the rewrite.
    Rewritten(std::io::Cursor<Vec<u8>>),
}

impl<R: std::io::Read + std::io::Seek> std::io::Read for Source<'_, R> {
    fn read(&mut self, out: &mut [u8]) -> std::io::Result<usize> {
        match self {
            Self::Entry(entry) => entry.read(out),
            Self::Rewritten(bytes) => bytes.read(out),
        }
    }
}

impl<R: std::io::Read + std::io::Seek> BufRead for Source<'_, R> {
    fn fill_buf(&mut self) -> std::io::Result<&[u8]> {
        match self {
            Self::Entry(entry) => entry.fill_buf(),
            Self::Rewritten(bytes) => bytes.fill_buf(),
        }
    }

    fn consume(&mut self, amount: usize) {
        match self {
            Self::Entry(entry) => entry.consume(amount),
            Self::Rewritten(bytes) => bytes.consume(amount),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    fn rewritten(text: &str) -> String {
        String::from_utf8(unprefixed(text.as_bytes(), "p").expect("well formed")).expect("text")
    }

    #[test]
    fn the_root_of_prefixed_elements_declares_the_default_namespace_beside_the_prefix() {
        let text = rewritten(&format!(
            r#"<x:worksheet xmlns:x="{MAIN}"><x:sheetData><x:row r="1"><x:c r="A1"><x:v>5</x:v></x:c></x:row></x:sheetData></x:worksheet>"#
        ));
        assert!(text.starts_with(&format!(r#"<worksheet xmlns="{MAIN}" xmlns:x="{MAIN}">"#)));
    }

    #[test]
    fn prefixed_elements_lose_their_prefix() {
        let text = rewritten(&format!(
            r#"<x:worksheet xmlns:x="{MAIN}"><x:sheetData><x:row r="1"><x:c r="A1"><x:v>5</x:v></x:c></x:row></x:sheetData></x:worksheet>"#
        ));
        assert!(text.contains(
            "<sheetData><row r=\"1\"><c r=\"A1\"><v>5</v></c></row></sheetData></worksheet>"
        ));
    }

    #[test]
    fn foreign_children_keep_their_namespace() {
        let text = rewritten(&format!(
            r#"<worksheet xmlns="{MAIN}" xmlns:x="{MAIN}"><x:sheetData><x:row r="1"><c xmlns="urn:other" r="B1"><v>9</v></c><x:c r="C1"/></x:row></x:sheetData></worksheet>"#
        ));
        assert!(
            text.contains(r#"<c xmlns="urn:other" r="B1"><v>9</v></c>"#),
            "{text}"
        );
    }

    #[test]
    fn the_default_namespace_is_the_one_of_spreadsheets_again_once_a_foreign_cell_is_closed() {
        let text = rewritten(&format!(
            r#"<worksheet xmlns="{MAIN}" xmlns:x="{MAIN}"><x:sheetData><x:row r="1"><c xmlns="urn:other" r="B1"><v>9</v></c><x:c r="C1"/></x:row></x:sheetData></worksheet>"#
        ));
        assert!(text.contains(r#"<c r="C1"/>"#), "{text}");
    }
}
