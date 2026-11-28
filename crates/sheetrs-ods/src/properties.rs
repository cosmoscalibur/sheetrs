//! What `settings.xml` says of the calculation and the links, and what `meta.xml` says of the
//! creation of the document.

use std::io::BufRead;

use quick_xml::NsReader;
use quick_xml::events::Event;
use quick_xml::name::{QName, ResolveResult};
use sheetrs_core::{CalculationMode, DateSystem, LinkUpdate, Settings};

/// The namespace of the name of the set of `settings.xml` that holds the settings of the document.
const OFFICE_NAMESPACE: &str = "http://openoffice.org/2004/office";
/// The local name of that set.
const CONFIGURATION_SET: &str = "configuration-settings";

/// The value of the attribute of `element` whose local name is `name`.
fn attribute(element: &quick_xml::events::BytesStart<'_>, name: &str) -> Option<String> {
    element
        .attributes()
        .flatten()
        .find(|found| found.key.local_name().as_ref() == name)
        .and_then(|found| {
            found
                .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                .ok()
                .map(std::borrow::Cow::into_owned)
        })
}

/// The text of the element just opened, up to its end.
fn read_text<R: BufRead>(reader: &mut NsReader<R>) -> Option<String> {
    let mut buf = Vec::new();
    let mut text = String::new();
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf).ok()? {
            Event::Text(content) => text.push_str(&content.xml10_content()),
            Event::End(_) => return Some(text),
            Event::Eof => return None,
            _ => {}
        }
    }
}

/// Whether the `config:name` of an item set, `name`, is the qualified name of the configuration
/// settings: its prefix has to be bound to the namespace of the office where the set starts.
fn is_configuration_set<R: BufRead>(reader: &NsReader<R>, name: &str) -> bool {
    let Some((_, local)) = name.split_once(':') else {
        return false;
    };
    let (resolved, _) = reader.resolver().resolve_element(QName(name));
    matches!(resolved, ResolveResult::Bound(namespace) if namespace.0 == OFFICE_NAMESPACE)
        && local == CONFIGURATION_SET
}

/// Gives `settings` the `AutoCalculate` and the `LinkUpdateMode` of the configuration settings of
/// `source`, a `settings.xml`; what it does not say, or cannot be read, stays as it is.
pub(crate) fn read_settings<R: BufRead>(source: R, settings: &mut Settings) {
    let mut reader = NsReader::from_reader(source);
    let mut buf = Vec::new();
    // Whether each item set that is open, outermost first, is the configuration settings.
    let mut sets: Vec<bool> = Vec::new();
    loop {
        buf.clear();
        let Ok(event) = reader.read_event_into(&mut buf) else {
            return;
        };
        match event {
            Event::Start(element) if element.local_name().as_ref() == "config-item-set" => {
                let name = attribute(&element, "name").unwrap_or_default();
                sets.push(is_configuration_set(&reader, &name));
            }
            Event::End(element) if element.local_name().as_ref() == "config-item-set" => {
                sets.pop();
            }
            Event::Start(element)
                if element.local_name().as_ref() == "config-item" && sets.last() == Some(&true) =>
            {
                let name = attribute(&element, "name");
                let Some(value) = read_text(&mut reader) else {
                    return;
                };
                match name.as_deref() {
                    Some("AutoCalculate") => {
                        settings.calculation = if value.trim() == "false" {
                            CalculationMode::Manual
                        } else {
                            CalculationMode::Automatic
                        };
                    }
                    Some("LinkUpdateMode") => {
                        settings.link_update = match value.trim() {
                            "0" => LinkUpdate::Never,
                            "1" => LinkUpdate::OnRequest,
                            "2" => LinkUpdate::Always,
                            _ => LinkUpdate::Global,
                        };
                    }
                    _ => {}
                }
            }
            Event::Eof => return,
            _ => {}
        }
    }
}

/// When the document was created, as the `meta:creation-date` of `source`, a `meta.xml`, says it:
/// a serial number of the 1900 date system; `None` when it has none, or not a date.
pub(crate) fn read_creation_date<R: BufRead>(source: R) -> Option<f64> {
    let mut reader = NsReader::from_reader(source);
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf).ok()? {
            Event::Start(element) if element.local_name().as_ref() == "creation-date" => {
                return sheetrs_io::iso_date(
                    &read_text(&mut reader)?,
                    DateSystem::Date1900,
                    sheetrs_io::DateRules::XLSX,
                );
            }
            Event::Eof => return None,
            _ => {}
        }
    }
}
