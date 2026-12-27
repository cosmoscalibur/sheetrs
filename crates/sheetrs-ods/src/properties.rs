//! What `settings.xml` says of the calculation and the links, and what `meta.xml` says of the
//! creation of the document.

use std::io::BufRead;

use quick_xml::NsReader;
use quick_xml::events::Event;
use quick_xml::name::{QName, ResolveResult};
use sheetrs_core::{CalculationMode, DateSystem, LinkUpdate, Settings, Visibility, Workbook};

/// The namespace of the name of the set of `settings.xml` that holds the settings of the document.
const OFFICE_NAMESPACE: &str = "http://openoffice.org/2004/office";
/// The local name of that set.
const CONFIGURATION_SET: &str = "configuration-settings";
/// The namespace of the items of `settings.xml`.
const CONFIG_NAMESPACE: &str = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";
/// The local name of the set of `settings.xml` that holds the settings of the views.
const VIEW_SET: &str = "view-settings";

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
            Event::GeneralRef(reference) => match reference.resolve_char_ref().ok()? {
                Some(character) => text.push(character),
                None => text.push_str(quick_xml::escape::resolve_xml_entity(
                    &reference.xml10_content(),
                )?),
            },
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

/// The name of the sheet the first view of `source`, a `settings.xml`, shows: the `ActiveTable`
/// of the view settings; `None` when it names none or cannot be read.
pub(crate) fn read_active_table<R: BufRead>(source: R) -> Option<String> {
    let mut reader = NsReader::from_reader(source);
    let mut buf = Vec::new();
    // Whether each item set that is open, outermost first, is the view settings.
    let mut sets: Vec<bool> = Vec::new();
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf).ok()? {
            Event::Start(element) if element.local_name().as_ref() == "config-item-set" => {
                let name = attribute(&element, "name").unwrap_or_default();
                sets.push(name.rsplit(':').next() == Some(VIEW_SET));
            }
            Event::End(element) if element.local_name().as_ref() == "config-item-set" => {
                sets.pop();
            }
            Event::Start(element)
                if element.local_name().as_ref() == "config-item"
                    && sets.first() == Some(&true)
                    && attribute(&element, "name").as_deref() == Some("ActiveTable") =>
            {
                return read_text(&mut reader);
            }
            Event::Eof => return None,
            _ => {}
        }
    }
}

/// The sheet of `workbook` that `settings`, a `settings.xml` (empty when the package has none),
/// opens on: the shown table that its `ActiveTable` names, else the first shown table, else the
/// first.
pub(crate) fn settled_active_sheet(workbook: &Workbook, settings: &[u8]) -> usize {
    let shown = |index: &usize| {
        workbook
            .sheets()
            .nth(*index)
            .is_some_and(|view| view.visibility() == Visibility::Visible)
    };
    read_active_table(settings)
        .and_then(|name| workbook.find_sheet_position(&name))
        .filter(shown)
        .or_else(|| (0..workbook.sheets().len()).find(shown))
        .unwrap_or(0)
}

/// `name` as the text of an element.
fn escape_text(name: &str) -> String {
    name.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

/// The views of the view settings, one, which shows the sheet `name`, with `prefix` for the
/// namespace of the items.
fn views(prefix: &str, name: &str) -> String {
    format!(
        r#"<{prefix}:config-item-map-indexed {prefix}:name="Views"><{prefix}:config-item-map-entry><{prefix}:config-item {prefix}:name="ViewId" {prefix}:type="string">view1</{prefix}:config-item><{prefix}:config-item {prefix}:name="ActiveTable" {prefix}:type="string">{}</{prefix}:config-item></{prefix}:config-item-map-entry></{prefix}:config-item-map-indexed>"#,
        escape_text(name)
    )
}

/// The prefix that `text`, a `settings.xml`, binds to the namespace of the items.
fn config_prefix(text: &str) -> Option<&str> {
    let before = &text[..text.find(CONFIG_NAMESPACE)?];
    // The items are looked for with double quotes, as the office writes them.
    let before = before.strip_suffix("=\"")?;
    let prefix = &before[before.rfind("xmlns:")? + "xmlns:".len()..];
    (!prefix.contains(char::is_whitespace)).then_some(prefix)
}

/// A `settings.xml` whose one view shows the sheet `name`.
pub(crate) fn settings_part(name: &str, version: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="{CONFIG_NAMESPACE}" xmlns:ooo="{OFFICE_NAMESPACE}" office:version="{version}"><office:settings><config:config-item-set config:name="ooo:{VIEW_SET}">{}</config:config-item-set></office:settings></office:document-settings>"#,
        views("config", name)
    )
}

/// `settings`, a `settings.xml` of `LibreOffice`, with its views showing the sheet `name`: the text
/// of each `ActiveTable` item replaced by it, or, without one, the item added to the first view, or
/// a view that shows it added to the view settings, which are added when the part has none. `None` when the part binds no
/// prefix to the namespace of the items or has no `office:settings`.
pub(crate) fn with_active_sheet(settings: &[u8], name: &str) -> Option<Vec<u8>> {
    let text = std::str::from_utf8(settings).ok()?;
    let prefix = config_prefix(text)?;
    let marker = format!(r#"{prefix}:name="ActiveTable""#);
    let escaped = escape_text(name);
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    let mut found = false;
    while let Some(at) = rest.find(&marker) {
        let open = at + rest[at..].find('>')? + 1;
        out.push_str(&rest[..open]);
        rest = &rest[open..];
        found = true;
        // An empty item gets the text and an end tag.
        if out.ends_with("/>") {
            out.truncate(out.len() - 2);
            out.push('>');
            out.push_str(&escaped);
            out.push_str("</");
            out.push_str(prefix);
            out.push_str(":config-item>");
            continue;
        }
        out.push_str(&escaped);
        rest = &rest[rest.find('<')?..];
    }
    out.push_str(rest);
    if found {
        return Some(out.into_bytes());
    }
    // Views without an `ActiveTable`: the first one gets the item.
    let entry = format!("<{prefix}:config-item-map-entry>");
    if let Some(views) = text.find(&format!(r#"{prefix}:name="Views""#))
        && let Some(offset) = text[views..].find(&entry)
    {
        let at = views + offset + entry.len();
        let item = format!(
            r#"<{prefix}:config-item {prefix}:name="ActiveTable" {prefix}:type="string">{escaped}</{prefix}:config-item>"#
        );
        return Some(format!("{}{item}{}", &text[..at], &text[at..]).into_bytes());
    }
    let set = format!(r#"<{prefix}:config-item-set {prefix}:name="ooo:{VIEW_SET}">"#);
    let (at, insert) = if let Some(start) = text.find(&set) {
        (
            set_end(text, prefix, start + set.len())?,
            views(prefix, name),
        )
    } else {
        let settings = "<office:settings>";
        (
            text.find(settings)? + settings.len(),
            format!("{set}{}</{prefix}:config-item-set>", views(prefix, name)),
        )
    };
    Some(format!("{}{insert}{}", &text[..at], &text[at..]).into_bytes())
}

/// Where the end tag of the item set whose content starts at `from` in `text` begins.
fn set_end(text: &str, prefix: &str, from: usize) -> Option<usize> {
    let opening = format!("<{prefix}:config-item-set");
    let closing = format!("</{prefix}:config-item-set>");
    let mut depth = 0_usize;
    let mut at = from;
    loop {
        let close = at + text[at..].find(&closing)?;
        match text[at..close].find(&opening) {
            Some(open) => {
                depth += 1;
                at += open + opening.len();
            }
            None if depth == 0 => return Some(close),
            None => {
                depth -= 1;
                at = close + closing.len();
            }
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
