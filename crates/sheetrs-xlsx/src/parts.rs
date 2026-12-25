//! Parsers of the workbook part, its relationships and the shared strings.

use std::collections::{BTreeMap, HashMap};
use std::io::BufRead;
use std::sync::Arc;

use quick_xml::Reader;
use quick_xml::events::Event;
use sheetrs_core::{
    CachedValue, CellPos, CellRef, CellStyle, ConditionalStyle, DateSystem, ExternalCache, Frame,
    LinkUpdate, Settings, Visibility,
};

use crate::Error;
use crate::capture::{Tee, without_start_tag};
use crate::colors::{ColorSpec, FillSpec, Palette, parse_color, read_fill_element};
use crate::lexical;
use crate::namespaces::Namespaces;
use crate::xml::{
    attribute, checked_attributes, element_text, has_forbidden_character, raw_attributes,
    skip_element, unescape_xstring,
};

/// The core properties of the package, which say when the document was created.
pub(crate) const CORE_PROPERTIES_PART: &str = "docProps/core.xml";
pub(crate) const WORKBOOK_PART: &str = "xl/workbook.xml";
pub(crate) const RELATIONSHIPS_PART: &str = "xl/_rels/workbook.xml.rels";

/// A relationship of a part: what it is, and what it points at.
pub(crate) struct Relationship {
    pub kind: String,
    pub target: String,
    /// Whether the target is outside the package (`TargetMode="External"`).
    pub external: bool,
}

/// A `<sheet>` entry of the workbook part.
pub(crate) struct SheetEntry {
    pub name: String,
    pub visibility: Visibility,
    pub relationship_id: String,
    /// The attributes of the entry other than its name and state, as written.
    pub attributes: String,
}

/// A `<definedName>` element as written.
pub(crate) struct DefinedName {
    pub name: Option<String>,
    pub local_sheet: Option<String>,
    pub hidden: Option<String>,
    /// The text of the element, which is the expression.
    pub text: String,
    /// The attributes as written, to write the element back unchanged.
    pub attributes: String,
}

pub(crate) struct WorkbookPart {
    pub defined_names: Vec<DefinedName>,
    pub sheets: Vec<SheetEntry>,
    pub date_system: DateSystem,
    /// The settings of the calculation the part holds.
    pub settings: Settings,
    /// The relationship ids of the external links, in order.
    pub external_references: Vec<String>,
    /// The part around the list of sheets.
    pub frame: Frame,
    /// Whether the root element is in no namespace of spreadsheets, so that the part holds
    /// nothing that is read.
    pub root_foreign: bool,
    /// The index of the sheet the workbook opens on.
    pub active: usize,
}

/// The index of the sheet the workbook opens on, as `LibreOffice` reads the `activeTab`
/// attribute: the integer it starts with when that is a sheet, and the first sheet otherwise.
fn active_sheet(attribute: Option<&str>, sheets: usize) -> usize {
    attribute
        .map(sheetrs_io::integer_prefix)
        .and_then(|index| usize::try_from(index).ok())
        .filter(|index| *index < sheets)
        .unwrap_or(0)
}

pub(crate) fn parse_workbook<R: BufRead>(source: R) -> Result<WorkbookPart, Error> {
    let part = WORKBOOK_PART;
    let mut reader = Reader::from_reader(Tee::new(source, true));
    let mut buf = Vec::new();
    let mut head = Vec::new();
    let mut prefixed = false;
    let mut scratch = Vec::new();
    let mut workbook = WorkbookPart {
        defined_names: Vec::new(),
        sheets: Vec::new(),
        date_system: DateSystem::Date1900,
        settings: Settings::xlsx_absent(),
        external_references: Vec::new(),
        frame: Frame::default(),
        root_foreign: false,
        active: 0,
    };
    let mut complete = false;
    let mut active_tab: Option<String> = None;
    let mut namespaces = Namespaces::default();
    loop {
        buf.clear();
        let event = reader
            .read_event_into(&mut buf)
            .map_err(|source| Error::xml(part, source))?;
        // `LibreOffice` reads the elements of the namespace of spreadsheets and no others; a part
        // whose root is in another namespace has no sheets.
        let root_foreign =
            matches!(&event, Event::Start(_) | Event::Empty(_)) && namespaces.depth() == 0;
        if !namespaces.filter(&mut reader, &event, part)? {
            complete |= root_foreign;
            workbook.root_foreign |= root_foreign;
            continue;
        }
        // The office does not load a workbook part that is not well formed in any place.
        if let Event::Start(element) | Event::Empty(element) = &event {
            checked_attributes(element, part)?;
        }
        match event {
            Event::Empty(element) if element.local_name().as_ref() == "workbook" => {
                complete = true;
            }
            Event::Start(element) if element.local_name().as_ref() == "sheets" => {
                prefixed = element.name().as_ref().contains(':');
                head = without_start_tag(reader.get_mut().pause(), element.name().as_ref());
            }
            Event::Empty(element) if element.local_name().as_ref() == "sheets" => {
                head = without_start_tag(reader.get_mut().pause(), element.name().as_ref());
                reader.get_mut().resume();
            }
            Event::End(element) if element.local_name().as_ref() == "sheets" => {
                reader.get_mut().resume();
            }
            Event::Start(element) if element.local_name().as_ref() == "definedName" => {
                let text = element_text(&mut reader, &mut scratch, part)?;
                namespaces.close();
                if has_forbidden_character(&text) {
                    return Err(Error::malformed(part, "a forbidden character in a name"));
                }
                workbook
                    .defined_names
                    .push(defined_name(&element, text, part)?);
            }
            Event::Empty(element) if element.local_name().as_ref() == "definedName" => {
                workbook
                    .defined_names
                    .push(defined_name(&element, String::new(), part)?);
            }
            Event::Start(element) | Event::Empty(element) => {
                read_property(&element, &mut workbook, &mut active_tab, part)?;
            }
            Event::End(element) if element.local_name().as_ref() == "workbook" => complete = true,
            Event::Eof if complete => {
                // The sheet the workbook opens on is shown, whatever its state says.
                workbook.active = active_sheet(active_tab.as_deref(), workbook.sheets.len());
                workbook.frame = Frame {
                    head,
                    tail: reader.get_mut().take(),
                    prefixed,
                };
                return Ok(workbook);
            }
            Event::Eof => return Err(Error::malformed(part, "unexpected end of file")),
            _ => {}
        }
    }
}

/// Reads what the element `element` of the workbook part says about the properties, the
/// calculation, the view, a sheet or an external reference.
fn read_property(
    element: &quick_xml::events::BytesStart<'_>,
    workbook: &mut WorkbookPart,
    active_tab: &mut Option<String>,
    part: &str,
) -> Result<(), Error> {
    match element.local_name().as_ref() {
        "workbookPr" => {
            // The last properties element wins.
            let on = attribute(element, "date1904", part)?
                .is_some_and(|text| lexical::workbook_flag(&text));
            workbook.date_system = if on {
                DateSystem::Date1904
            } else {
                DateSystem::Date1900
            };
            // `LibreOffice` reads no `updateLinks`; the model keeps what the file says.
            workbook.settings.link_update =
                match attribute(element, "updateLinks", part)?.as_deref() {
                    Some("never") => LinkUpdate::Never,
                    Some("userSet") => LinkUpdate::OnRequest,
                    Some("always") => LinkUpdate::Always,
                    _ => LinkUpdate::Global,
                };
        }
        "calcPr" => crate::calc::read(element, &mut workbook.settings, part)?,
        "workbookView" if active_tab.is_none() => {
            *active_tab = Some(attribute(element, "activeTab", part)?.unwrap_or_default());
        }
        "sheet" => workbook.sheets.push(sheet_entry(element, part)?),
        "externalReference" => {
            if let Some(id) = attribute(element, "id", part)? {
                workbook.external_references.push(id);
            }
        }
        _ => {}
    }
    Ok(())
}

fn defined_name(
    element: &quick_xml::events::BytesStart<'_>,
    text: String,
    part: &str,
) -> Result<DefinedName, Error> {
    Ok(DefinedName {
        name: attribute(element, "name", part)?,
        local_sheet: attribute(element, "localSheetId", part)?,
        hidden: attribute(element, "hidden", part)?,
        text,
        attributes: raw_attributes(element, &[], part)?,
    })
}

fn sheet_entry(
    element: &quick_xml::events::BytesStart<'_>,
    part: &str,
) -> Result<SheetEntry, Error> {
    let required = |name: &str| {
        attribute(element, name, part)?
            .ok_or_else(|| Error::malformed(part, format!("a sheet has no {name} attribute")))
    };
    // Any other state, in any case, is read as visible.
    let visibility = match attribute(element, "state", part)?.as_deref() {
        Some("hidden") => Visibility::Hidden,
        Some("veryHidden") => Visibility::VeryHidden,
        _ => Visibility::Visible,
    };
    Ok(SheetEntry {
        name: required("name")?,
        visibility,
        relationship_id: required("id")?,
        attributes: raw_attributes(element, &["name", "state"], part)?,
    })
}

/// Maps each relationship id of the part `part` to its target. `LibreOffice` stops reading the
/// part at the first thing in it that is not well formed (a repeated attribute, an end tag that
/// closes another element, an entity that is not defined, a part cut short) and keeps the
/// relationships it read before; a relationship with no `Id` or no `Target` is not kept.
pub(crate) fn parse_relationships<R: BufRead>(
    source: R,
    part: &str,
) -> Result<HashMap<String, Relationship>, Error> {
    let mut targets = HashMap::new();
    match scan_relationships(source, part, &mut targets) {
        Ok(()) | Err(Error::Xml { .. } | Error::Malformed { .. }) => Ok(targets),
        Err(other) => Err(other),
    }
}

fn scan_relationships<R: BufRead>(
    source: R,
    part: &str,
    targets: &mut HashMap<String, Relationship>,
) -> Result<(), Error> {
    let mut reader = Reader::from_reader(source);
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Start(element) | Event::Empty(element) => {
                checked_attributes(&element, part)?;
                if element.local_name().as_ref() != "Relationship" {
                    continue;
                }
                let (Some(id), Some(target)) = (
                    attribute(&element, "Id", part)?,
                    attribute(&element, "Target", part)?,
                ) else {
                    continue;
                };
                let kind = attribute(&element, "Type", part)?.unwrap_or_default();
                let external =
                    attribute(&element, "TargetMode", part)?.as_deref() == Some("External");
                targets.insert(
                    id,
                    Relationship {
                        kind,
                        target,
                        external,
                    },
                );
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

/// The shared strings in order, with rich-text runs joined and phonetic runs dropped.
/// The shared strings of a workbook.
pub(crate) struct SharedStrings {
    /// The text of each string, without formatting.
    pub plain: Vec<Arc<str>>,
    /// The strings that have formatting runs, by index, as the part writes them.
    pub formatted: HashMap<usize, String>,
}

pub(crate) fn parse_shared_strings<R: BufRead>(
    source: R,
    part: &str,
) -> Result<SharedStrings, Error> {
    let mut strings = SharedStrings {
        plain: Vec::new(),
        formatted: HashMap::new(),
    };
    let mut prefixed = false;
    // `LibreOffice` stops reading the part at the first thing in it that is not well formed and
    // keeps the strings it read before; a string that was not finished is not kept.
    match scan_strings(source, part, &mut strings, &mut prefixed) {
        Ok(()) | Err(Error::Xml { .. } | Error::Malformed { .. }) => {}
        Err(other) => return Err(other),
    }
    // Formatted text is written under unprefixed elements, which a prefixed part does not have.
    if prefixed {
        strings.formatted.clear();
    }
    Ok(strings)
}

fn scan_strings<R: BufRead>(
    source: R,
    part: &str,
    strings: &mut SharedStrings,
    prefixed: &mut bool,
) -> Result<(), Error> {
    let mut reader = Reader::from_reader(Tee::new(source, true));
    let mut buf = Vec::new();
    let mut current: Option<String> = None;
    let mut start_tag = String::new();
    let mut has_runs = false;
    let mut namespaces = Namespaces::default();
    loop {
        buf.clear();
        let event = reader
            .read_event_into(&mut buf)
            .map_err(|source| Error::xml(part, source))?;
        if !namespaces.filter(&mut reader, &event, part)? {
            continue;
        }
        if let Event::Start(element) | Event::Empty(element) = &event {
            checked_attributes(element, part)?;
        }
        match event {
            Event::Start(element) => match (element.local_name().as_ref(), current.as_mut()) {
                ("si", _) => {
                    *prefixed |= element.name().as_ref().contains(':');
                    current = Some(String::new());
                    has_runs = false;
                    // What is kept of the element is its start tag and what follows it.
                    reader.get_mut().take();
                    let attributes = raw_attributes(&element, &[], part)?;
                    start_tag = if attributes.is_empty() {
                        "<si>".to_owned()
                    } else {
                        format!("<si {attributes}>")
                    };
                }
                ("r", Some(_)) => has_runs = true,
                ("rPh", Some(_)) => {
                    skip_element(&mut reader, &element, part)?;
                    namespaces.close();
                }
                ("t", Some(text)) => {
                    let mut scratch = Vec::new();
                    let raw = element_text(&mut reader, &mut scratch, part)?;
                    if has_forbidden_character(&raw) {
                        return Err(Error::malformed(part, "a forbidden character"));
                    }
                    text.push_str(&unescape_xstring(&raw));
                    namespaces.close();
                }
                _ => {}
            },
            Event::Empty(element) if element.local_name().as_ref() == "si" => {
                strings.plain.push(Arc::from(""));
            }
            Event::End(element) if element.local_name().as_ref() == "si" => {
                let text = current.take().unwrap_or_default();
                if has_runs {
                    let inside = String::from_utf8_lossy(&reader.get_mut().take()).into_owned();
                    strings
                        .formatted
                        .insert(strings.plain.len(), format!("{start_tag}{inside}"));
                }
                strings
                    .plain
                    .push(Arc::from(lexical::normalize_line_breaks(&text).as_ref()));
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

/// The relationship id of the document an external link part refers to, if it names one. What
/// comes after the `externalBook` element is not read, so a part that goes wrong later still
/// names its document, as it does for `LibreOffice`.
pub(crate) fn parse_external_link<R: BufRead>(
    source: R,
    part: &str,
) -> Result<Option<String>, Error> {
    let mut reader = Reader::from_reader(source);
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Start(element) | Event::Empty(element)
                if element.local_name().as_ref() == "externalBook" =>
            {
                // A tag that is not well formed names no document.
                checked_attributes(&element, part)?;
                return attribute(&element, "id", part);
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// The value of a cell of a cache of an external link, of the type `kind`.
fn cached_value(kind: &str, text: String) -> CachedValue {
    match (kind, text.trim().parse()) {
        // The office reads an error that is kept as a text.
        ("str" | "e" | "s", _) | (_, Err(_)) => CachedValue::Text(text),
        (_, Ok(number)) => CachedValue::Number(number),
    }
}

/// What an external link part keeps of the cells of the document it names.
pub(crate) fn parse_external_cache<R: BufRead>(
    source: R,
    part: &str,
) -> Result<ExternalCache, Error> {
    let mut reader = Reader::from_reader(source);
    let mut buf = Vec::new();
    let mut cache = ExternalCache::default();
    let mut sheet = None;
    let mut cell: Option<(CellPos, String)> = None;
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Start(element) | Event::Empty(element) => match element.local_name().as_ref() {
                "sheetName" => {
                    let name = attribute(&element, "val", part)?.unwrap_or_default();
                    cache.sheets.push((name, BTreeMap::new()));
                }
                "sheetData" => {
                    sheet = attribute(&element, "sheetId", part)?
                        .and_then(|number| number.parse::<usize>().ok());
                }
                "cell" => {
                    let kind = attribute(&element, "t", part)?.unwrap_or_default();
                    cell = attribute(&element, "r", part)?
                        .and_then(|address| CellRef::from_a1(&address).ok())
                        .map(|address| {
                            let pos = CellPos {
                                row: address.row.index,
                                col: address.col.index,
                            };
                            (pos, kind)
                        });
                }
                "v" => {
                    let text = element_text(&mut reader, &mut buf, part)?;
                    if let (Some((pos, kind)), Some(index)) = (cell.take(), sheet)
                        && let Some((_, cells)) = cache.sheets.get_mut(index)
                    {
                        cells.insert(pos, cached_value(&kind, text));
                    }
                }
                _ => {}
            },
            Event::Eof => return Ok(cache),
            _ => {}
        }
    }
}

/// The name and size in points of the first font of a styles part, which is the default font of
/// the document; a font without `sz` is 11 points, as the office reads it. `None` when the part
/// has no font with a name.
pub(crate) fn parse_default_font<R: BufRead>(source: R) -> Result<Option<(String, f64)>, String> {
    let mut reader = Reader::from_reader(source);
    let mut buf = Vec::new();
    let (mut fonts, mut inside, mut name, mut size) = (false, false, None, None);
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|error| error.to_string())?
        {
            Event::Start(element) if element.local_name().as_ref() == "fonts" => fonts = true,
            // The element of the fonts ends before any other `font` of the part, such as the ones
            // of the differential styles, which are not the default font.
            Event::End(element) if element.local_name().as_ref() == "fonts" => return Ok(None),
            Event::Empty(element) if element.local_name().as_ref() == "fonts" => return Ok(None),
            Event::Start(element) if fonts && element.local_name().as_ref() == "font" => {
                inside = true;
            }
            // A first font with nothing in it names no font.
            Event::Empty(element)
                if fonts && !inside && element.local_name().as_ref() == "font" =>
            {
                return Ok(None);
            }
            Event::Empty(element) | Event::Start(element) if inside => {
                let value = attribute(&element, "val", "styles").ok().flatten();
                match element.local_name().as_ref() {
                    "name" if name.is_none() => name = value,
                    "sz" if size.is_none() => {
                        size = Some(
                            value
                                .and_then(|text| text.trim().parse::<f64>().ok())
                                .ok_or("the size of the first font is not a number")?,
                        );
                    }
                    _ => {}
                }
            }
            Event::End(element) if element.local_name().as_ref() == "font" => {
                return Ok(name.map(|name| (name, size.unwrap_or(11.0))));
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// Whether a styles part names the built-in style `Normal` (a `cellStyle` whose `builtinId` is 0),
/// which `LibreOffice` takes as its default cell style.
pub(crate) fn names_normal_style<R: BufRead>(source: R) -> bool {
    let mut reader = Reader::from_reader(source);
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element) | Event::Empty(element))
                if element.local_name().as_ref() == "cellStyle"
                    && attribute(&element, "builtinId", "styles")
                        .ok()
                        .flatten()
                        .is_some_and(|id| id.trim() == "0") =>
            {
                return true;
            }
            Ok(Event::Eof) | Err(_) => return false,
            _ => {}
        }
    }
}

/// When the document was created, as the `dcterms:created` of the core properties says it: a
/// serial number of the 1900 date system, in UTC; `None` when the part has none, or not a date.
pub(crate) fn parse_created<R: BufRead>(source: R) -> Option<f64> {
    let mut reader = Reader::from_reader(source);
    let mut buf = Vec::new();
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf).ok()? {
            Event::Start(element) if element.local_name().as_ref() == "created" => {
                let mut scratch = Vec::new();
                let text = element_text(&mut reader, &mut scratch, CORE_PROPERTIES_PART).ok()?;
                return sheetrs_io::iso_date(
                    &text,
                    DateSystem::Date1900,
                    sheetrs_io::DateRules::XLSX,
                );
            }
            Event::Eof => return None,
            _ => {}
        }
    }
}

/// The list of the styles part whose elements are being read.
#[derive(Clone, Copy, Default, PartialEq, Eq)]
enum StyleList {
    #[default]
    Other,
    Fonts,
    Fills,
    StyleXfs,
    CellXfs,
}

/// The font and the fill that an `xf` names, and the entry of `cellStyleXfs` it is based on.
#[derive(Clone, Copy, Default)]
struct XfLinks {
    font: u32,
    fill: u32,
    style: u32,
}

/// The cell styles of a styles part.
pub(crate) struct CellStyles {
    /// Those of `cellXfs`, in its order.
    pub(crate) cells: Vec<CellStyle>,
    /// The entry of `cellStyleXfs` of the built-in style `Normal` (the `cellStyle` whose
    /// `builtinId` is 0), which is the style of the cells without an `s`.
    pub(crate) normal: Option<CellStyle>,
}

/// The cell styles of the styles part: the number format of each, as the office shows its code, its
/// protection, which an `xf` without a `protection` child, or a `protection` without an attribute,
/// leaves locked and with its formula shown, and the colors of its font and of its fill (see
/// [`cell_colors`]), with the colors of the theme `theme`.
pub(crate) fn parse_cell_styles<R: BufRead>(
    source: R,
    theme: Option<Vec<Option<u32>>>,
) -> Result<CellStyles, String> {
    let mut reader = Reader::from_reader(source);
    let mut buf = Vec::new();
    let mut read = StylesRead {
        palette: Palette {
            theme,
            custom_indexed: false,
        },
        ..StylesRead::default()
    };
    // Whether the end of `cellXfs` was read.
    let mut styles_read = false;
    loop {
        buf.clear();
        let event = match reader.read_event_into(&mut buf) {
            Ok(event) => event,
            // What follows the cell styles only adds the palette: an error there keeps them.
            Err(_) if styles_read => break,
            Err(error) => return Err(error.to_string()),
        };
        match &event {
            Event::Start(element) => read.element(element, true),
            Event::Empty(element) => read.element(element, false),
            Event::End(element)
                if ["fonts", "fills", "cellStyleXfs", "cellXfs"]
                    .contains(&element.local_name().as_ref()) =>
            {
                styles_read |= read.list == StyleList::CellXfs;
                read.list = StyleList::Other;
            }
            Event::End(element) if element.local_name().as_ref() == "xf" => read.in_xf = false,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(read.finish())
}

/// What the elements of a styles part read so far say of its cell styles.
#[derive(Default)]
struct StylesRead {
    /// The codes that `numFmts` defines, by their id.
    defined: HashMap<u32, String>,
    /// The styles of `cellXfs` and what each names.
    cells: Vec<CellStyle>,
    links: Vec<XfLinks>,
    /// The entries of `cellStyleXfs` and what each names.
    entries: Vec<CellStyle>,
    entry_links: Vec<XfLinks>,
    /// The entry that `Normal` names.
    normal: Option<usize>,
    /// Whether a `cellStyle` names the first entry.
    first_named: bool,
    fonts: Vec<Option<ColorSpec>>,
    fills: Vec<FillSpec>,
    palette: Palette,
    list: StyleList,
    /// Whether the `xf` read last is open, so that a `protection` inside it belongs to it.
    in_xf: bool,
}

impl StylesRead {
    /// Records the element `element`, which `opens` when it has content to come.
    fn element(&mut self, element: &quick_xml::events::BytesStart<'_>, opens: bool) {
        let number = |name: &str| number_of(element, name).unwrap_or(0);
        let xf_links = || XfLinks {
            font: number("fontId"),
            fill: number("fillId"),
            style: number("xfId"),
        };
        let code = |defined: &HashMap<u32, String>| {
            let id = number("numFmtId");
            defined
                .get(&id)
                .cloned()
                .or_else(|| sheetrs_io::built_in_number_format(id).map(str::to_owned))
                .unwrap_or_else(|| "General".to_owned())
        };
        let local = element.local_name();
        let name: &str = local.as_ref();
        match (self.list, name) {
            (_, "fonts") if opens => self.list = StyleList::Fonts,
            (_, "fills") if opens => self.list = StyleList::Fills,
            (_, "cellStyleXfs") if opens => self.list = StyleList::StyleXfs,
            (_, "cellXfs") if opens => self.list = StyleList::CellXfs,
            (_, "indexedColors") => self.palette.custom_indexed = true,
            (StyleList::Fonts, "font") => self.fonts.push(None),
            (StyleList::Fonts, "color") => {
                if let Some(font) = self.fonts.last_mut() {
                    *font = Some(parse_color(element, "styles"));
                }
            }
            (StyleList::Fills, name) => read_fill_element(&mut self.fills, name, element),
            (StyleList::StyleXfs, "xf") => {
                self.entry_links.push(xf_links());
                self.entries
                    .push(CellStyle::with_format(&code(&self.defined)));
                self.in_xf = opens;
            }
            (StyleList::CellXfs, "xf") => {
                self.links.push(xf_links());
                self.cells
                    .push(CellStyle::with_format(&code(&self.defined)));
                self.in_xf = opens;
            }
            (_, "cellStyle") => {
                let entry = number_of(element, "xfId").and_then(|id| usize::try_from(id).ok());
                if number_of(element, "builtinId") == Some(0) {
                    self.normal = entry;
                }
                self.first_named |= entry == Some(0);
            }
            (_, "numFmt") => {
                let id = number_of(element, "numFmtId");
                let code = attribute(element, "formatCode", "styles").ok().flatten();
                if let (Some(id), Some(code)) = (id, code) {
                    self.defined
                        .insert(id, sheetrs_io::office_number_format(&code));
                }
            }
            (list, "protection") if self.in_xf => {
                let held = if list == StyleList::StyleXfs {
                    &mut self.entries
                } else {
                    &mut self.cells
                };
                if let Some(style) = held.last_mut() {
                    read_protection(&mut style.protection, element);
                }
            }
            _ => {}
        }
    }

    /// The entry of `cellStyleXfs` at `index` with the colors of its font and fill.
    fn entry(&self, index: usize) -> Option<CellStyle> {
        let (mut style, links) = (
            self.entries.get(index)?.clone(),
            self.entry_links.get(index)?,
        );
        let font = self.fonts.get(usize::try_from(links.font).ok()?);
        style.font_color = self.palette.font_color(font.copied().flatten());
        style.background = self
            .fills
            .get(usize::try_from(links.fill).ok()?)
            .and_then(|fill| self.palette.fill_color(fill));
        Some(style)
    }

    /// The cell styles, with their colors.
    fn finish(mut self) -> CellStyles {
        let normal = self.normal.and_then(|index| self.entry(index));
        // The colors of a first entry that has a name count for the styles based on it, whether
        // or not it is `Normal`.
        let default = normal
            .clone()
            .or_else(|| self.first_named.then(|| self.entry(0)).flatten())
            .map_or((None, None), |style| (style.font_color, style.background));
        let mut cells = std::mem::take(&mut self.cells);
        for (style, xf) in cells.iter_mut().zip(&self.links) {
            (style.font_color, style.background) = cell_colors(
                *xf,
                &self.entry_links,
                (&self.fonts, &self.fills),
                &self.palette,
                default,
            );
        }
        CellStyles { cells, normal }
    }
}

/// The attribute `name` of `element` as a number.
fn number_of(element: &quick_xml::events::BytesStart<'_>, name: &str) -> Option<u32> {
    attribute(element, name, "styles")
        .ok()
        .flatten()
        .and_then(|text| text.trim().parse().ok())
}

/// The differential styles of the styles part, in the order of `dxfs`, which the conditional
/// formats name by their place, and the palette that gives their colors and those of the rules.
/// Each is the style `ConditionalStyle_N` of the office, with its number format, the color of its
/// font and the background of its fill: the color of `bgColor`, else that of `fgColor`.
pub(crate) fn parse_differential_styles<R: BufRead>(
    source: R,
    theme: Option<Vec<Option<u32>>>,
) -> (Palette, Vec<ConditionalStyle>) {
    let mut reader = Reader::from_reader(source);
    let mut buf = Vec::new();
    let mut palette = Palette {
        theme,
        custom_indexed: false,
    };
    // The colors wait for the whole part, whose palette may follow them.
    let mut found: Vec<(Option<String>, [Option<ColorSpec>; 3])> = Vec::new();
    let (mut inside, mut font) = (false, false);
    loop {
        buf.clear();
        let Ok(event) = reader.read_event_into(&mut buf) else {
            break;
        };
        let (element, opens) = match &event {
            Event::Start(element) => (element, true),
            Event::Empty(element) => (element, false),
            Event::End(element) => {
                match element.local_name().as_ref() {
                    "dxfs" => inside = false,
                    "font" => font = false,
                    _ => {}
                }
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let local = element.local_name();
        let name: &str = local.as_ref();
        match name {
            "dxfs" => inside = opens,
            "indexedColors" => palette.custom_indexed = true,
            "dxf" if inside => found.push((None, [None; 3])),
            _ if !inside => {}
            "font" => font = opens,
            _ => {
                let Some((code, [text, background, foreground])) = found.last_mut() else {
                    continue;
                };
                let color = || Some(parse_color(element, "styles"));
                match name {
                    "color" if font => *text = color(),
                    "bgColor" => *background = color(),
                    "fgColor" => *foreground = color(),
                    "numFmt" => {
                        *code = attribute(element, "formatCode", "styles")
                            .ok()
                            .flatten()
                            .map(|code| sheetrs_io::office_number_format(&code));
                    }
                    _ => {}
                }
            }
        }
    }
    let styles = found
        .into_iter()
        .enumerate()
        .map(|(index, (code, [text, background, foreground]))| {
            let fill = background.or(foreground);
            ConditionalStyle {
                name: format!("ConditionalStyle_{}", index + 1).into(),
                number_format: code.map(Into::into),
                font_color: palette.font_color(text),
                // A fill whose color the office has none for is white.
                background: fill.and_then(|fill| {
                    palette.fill_color(&FillSpec::Pattern {
                        pattern: Some("solid".to_owned()),
                        foreground: Some(fill),
                        background: None,
                    })
                }),
            }
        })
        .collect();
    (palette, styles)
}

/// Sets in `protection` the `locked` and `hidden` that the `protection` element `element` says.
fn read_protection(
    protection: &mut sheetrs_core::CellProtection,
    element: &quick_xml::events::BytesStart<'_>,
) {
    let flag = |name: &str| {
        attribute(element, name, "styles")
            .ok()
            .flatten()
            .map(|text| crate::lexical::workbook_flag(&text))
    };
    if let Some(locked) = flag("locked") {
        protection.locked = locked;
    }
    if let Some(hidden) = flag("hidden") {
        protection.formula_hidden = hidden;
    }
}

/// The colors of the text and of the background of the cell style `xf`. The font and the fill of
/// an `xf` count when they are not those of the entry of `cellStyleXfs` it is based on; when they
/// are, those of that entry count, unless it is the first one, the default style: then those of
/// `default_colors` count, which are those of that entry when a `cellStyle` names it, or those of
/// `Normal`, else the automatic color and no background. A fill without a color leaves the
/// background of `default_colors` too. The `applyFont` and `applyFill` of an `xf` change nothing.
fn cell_colors(
    xf: XfLinks,
    style_links: &[XfLinks],
    (fonts, fills): (&[Option<ColorSpec>], &[FillSpec]),
    palette: &Palette,
    default_colors: (Option<sheetrs_core::Rgb>, Option<sheetrs_core::Rgb>),
) -> (Option<sheetrs_core::Rgb>, Option<sheetrs_core::Rgb>) {
    let default = style_links.first().copied().unwrap_or_default();
    let base = usize::try_from(xf.style)
        .ok()
        .and_then(|index| style_links.get(index))
        .copied()
        .unwrap_or(default);
    let chosen = |own: u32, based: u32, default: u32| {
        if own != based {
            Some(own)
        } else if based != default {
            Some(based)
        } else {
            None
        }
    };
    let font = match chosen(xf.font, base.font, default.font) {
        Some(index) => usize::try_from(index)
            .ok()
            .and_then(|index| fonts.get(index).copied())
            .and_then(|color| palette.font_color(color)),
        None => default_colors.0,
    };
    let fill = chosen(xf.fill, base.fill, default.fill)
        .and_then(|index| fills.get(usize::try_from(index).ok()?))
        .and_then(|fill| palette.fill_color(fill))
        .or(default_colors.1);
    (font, fill)
}

#[cfg(test)]
mod default_font_tests {
    use super::parse_default_font;

    fn font(styles: &str) -> Result<Option<(String, f64)>, String> {
        parse_default_font(styles.as_bytes())
    }

    #[test]
    fn only_the_first_font_is_read() {
        let first = r#"<fonts count="2"><font><sz val="12"/><name val="Arial"/></font><font><sz val="30"/><name val="Calibri"/></font></fonts>"#;
        assert_eq!(font(first), Ok(Some(("Arial".to_owned(), 12.0))));
    }

    #[test]
    fn the_fonts_of_a_differential_style_are_not_the_default_font() {
        for empty in [
            r#"<fonts count="0"></fonts><dxfs><dxf><font><sz val="20"/><name val="Arial"/></font></dxf></dxfs>"#,
            r#"<fonts count="0"/><dxfs><dxf><font><sz val="20"/><name val="Arial"/></font></dxf></dxfs>"#,
            r#"<dxfs><dxf><font><sz val="20"/><name val="Arial"/></font></dxf></dxfs>"#,
        ] {
            assert_eq!(font(empty), Ok(None), "{empty}");
        }
    }

    #[test]
    fn a_font_without_a_name_and_a_size_is_not_the_default_font() {
        assert_eq!(font(r"<fonts><font/></fonts>"), Ok(None));
    }
}
