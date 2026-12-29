//! XML helpers shared by the part parsers.

use std::borrow::Cow;
use std::io::BufRead;

use quick_xml::escape::resolve_xml_entity;
use quick_xml::events::attributes::Attribute;
use quick_xml::events::{BytesRef, BytesStart, Event};
use quick_xml::{Reader, XmlVersion};

use sheetrs_core::{LineAttrs, LineVisibility, Size};

use crate::Error;

/// The value of the attribute whose local name is `local_name`, whatever its prefix.
pub(crate) fn attribute(
    start: &BytesStart<'_>,
    local_name: &str,
    part: &str,
) -> Result<Option<String>, Error> {
    let mut attributes = start.attributes();
    // A repeated attribute is not an error here: the worksheets, where `LibreOffice` stops at one,
    // are checked by the scan of the part; the other parts have not been measured.
    attributes.with_checks(false);
    for attribute in attributes {
        let attribute = attribute.map_err(|error| Error::malformed(part, error.to_string()))?;
        if attribute.key.local_name().as_ref() == local_name {
            let value = attribute
                .normalized_value(XmlVersion::Implicit1_0)
                .map_err(|source| Error::xml(part, source))?;
            return Ok(Some(value.into_owned()));
        }
    }
    Ok(None)
}

/// The attributes of `start` whose local names are `local_names`, whatever their prefix, in that
/// order and with their values as written: [`value`] resolves one. When a name repeats, its first
/// attribute counts, as in [`attribute`].
pub(crate) fn read_attributes<'a, const N: usize>(
    start: &'a BytesStart<'_>,
    local_names: [&str; N],
    part: &str,
) -> Result<[Option<Attribute<'a>>; N], Error> {
    let mut found: [Option<Attribute<'a>>; N] = std::array::from_fn(|_| None);
    let mut attributes = start.attributes();
    attributes.with_checks(false);
    for attribute in attributes {
        let attribute = attribute.map_err(|error| Error::malformed(part, error.to_string()))?;
        let local_name = attribute.key.local_name();
        let Some(at) = local_names
            .iter()
            .position(|name| *name == local_name.as_ref())
        else {
            continue;
        };
        if found[at].is_none() {
            found[at] = Some(attribute);
        }
    }
    Ok(found)
}

/// The value of an attribute that [`attributes`] found, with its entities resolved and its line
/// breaks and tabs as spaces.
pub(crate) fn resolve_attribute_value(
    attribute: Option<&Attribute<'_>>,
    part: &str,
) -> Result<Option<String>, Error> {
    attribute
        .map(|attribute| {
            attribute
                .normalized_value(XmlVersion::Implicit1_0)
                .map(Cow::into_owned)
                .map_err(|source| Error::xml(part, source))
        })
        .transpose()
}

/// Whether text holds a character that XML 1.0 forbids.
pub(crate) fn has_forbidden_character(text: &str) -> bool {
    text.chars()
        .any(|character| character < ' ' && !matches!(character, '\t' | '\n' | '\r'))
}

/// Checks that the attributes of `start` are well formed as `LibreOffice` needs them to be to go on
/// reading the part: none is repeated, their entities are defined and none holds a character that
/// XML 1.0 forbids, which a character reference can give it.
pub(crate) fn checked_attributes(start: &BytesStart<'_>, part: &str) -> Result<(), Error> {
    if start.attributes_raw().is_empty() {
        return Ok(());
    }
    for attribute in start.attributes() {
        let attribute = attribute.map_err(|error| Error::malformed(part, error.to_string()))?;
        let value = attribute
            .normalized_value(XmlVersion::Implicit1_0)
            .map_err(|source| Error::xml(part, source))?;
        if has_forbidden_character(&value) {
            return Err(Error::malformed(
                part,
                "a forbidden character in an attribute",
            ));
        }
    }
    Ok(())
}

/// The attributes of `start` as XML text, in order and with their values as written, except
/// those whose local name is in `skip`.
pub(crate) fn raw_attributes(
    start: &BytesStart<'_>,
    skip: &[&str],
    part: &str,
) -> Result<String, Error> {
    let mut attributes = start.attributes();
    attributes.with_checks(false);
    let mut text = String::new();
    for attribute in attributes {
        let attribute = attribute.map_err(|error| Error::malformed(part, error.to_string()))?;
        let local = attribute.key.local_name();
        if skip.iter().any(|name| local.as_ref() == *name) {
            continue;
        }
        if !text.is_empty() {
            text.push(' ');
        }
        text.push_str(attribute.key.as_ref());
        text.push_str("=\"");
        text.push_str(&attribute.value.replace('"', "&quot;"));
        text.push('"');
    }
    Ok(text)
}

/// How an element of a row or a column spells the attributes that the model interprets.
pub(crate) struct LineNames {
    /// The attribute that holds the height of a row or the width of a column.
    pub size: &'static str,
    /// The attribute that says the size was set.
    pub custom: &'static str,
    /// Whether the size is a width in characters, and not a height in points.
    pub characters: bool,
    /// The attribute that holds the cell style of the line.
    pub style: &'static str,
    /// The attribute that says the line has its own cell style, when the line needs one: a row
    /// takes its style only when it is set.
    pub style_flag: Option<&'static str>,
}

pub(crate) const ROW_NAMES: LineNames = LineNames {
    size: "ht",
    custom: "customHeight",
    characters: false,
    style: "s",
    style_flag: Some("customFormat"),
};

pub(crate) const COLUMN_NAMES: LineNames = LineNames {
    size: "width",
    custom: "customWidth",
    characters: true,
    style: "style",
    style_flag: None,
};

fn is_set(value: &str) -> bool {
    matches!(value.trim(), "1" | "true")
}

/// The attributes of a row or a column in `start`, except those whose local name is in `skip`:
/// the interpreted ones as such, and the others as XML text in `extra`.
pub(crate) fn line_attributes(
    start: &BytesStart<'_>,
    skip: &[&str],
    names: &LineNames,
    part: &str,
) -> Result<LineAttrs, Error> {
    let mut attributes = start.attributes();
    attributes.with_checks(false);
    let mut attrs = LineAttrs::default();
    let mut style: Option<(u32, String)> = None;
    let mut flag = false;
    for attribute in attributes {
        let attribute = attribute.map_err(|error| Error::malformed(part, error.to_string()))?;
        let key = attribute.key.as_ref();
        let local = attribute.key.local_name();
        let local = local.as_ref();
        if skip.contains(&local) {
            continue;
        }
        let value = attribute
            .normalized_value(XmlVersion::Implicit1_0)
            .map_err(|source| Error::xml(part, source))?;
        if key == local
            && local == names.style
            && let Ok(number) = value.trim().parse::<u32>()
        {
            style = Some((number, names.style.to_owned()));
        } else if key == local && names.style_flag == Some(local) {
            flag = is_set(&value);
        } else if local == "hidden" && key == local {
            attrs.visibility = if is_set(&value) {
                LineVisibility::Hidden
            } else {
                LineVisibility::Shown
            };
        } else if local == names.custom && key == local {
            attrs.custom = is_set(&value);
        } else if let Some(size) = (local == names.size && key == local)
            .then(|| value.trim().parse::<f64>().ok())
            .flatten()
            .filter(|size| size.is_finite() && *size >= 0.0)
        {
            attrs.size = Some(if names.characters {
                Size::Characters(size)
            } else {
                Size::Points(size)
            });
        } else {
            if !attrs.extra.is_empty() {
                attrs.extra.push(' ');
            }
            attrs.extra.push_str(key);
            attrs.extra.push_str("=\"");
            attrs
                .extra
                .push_str(&attribute.value.replace('"', "&quot;"));
            attrs.extra.push('"');
        }
    }
    // A row that says it has a style of its own and names none has the style 0.
    if flag && style.is_none() {
        attrs.style = Some(0);
    }
    if let Some((number, key)) = style {
        if names.style_flag.is_none() || flag {
            attrs.style = Some(number);
        } else {
            attrs.push_extra(&format!(r#"{key}="{number}""#));
        }
    }
    Ok(attrs)
}

/// Decodes the `_xHHHH_` escapes of the `ST_Xstring` type, such as `_x000D_` for a carriage
/// return and `_x005F_` for an underscore. A high and a low surrogate escape in a row make one
/// character; a lone surrogate escape ends the text before it. Text that only resembles an
/// escape is kept.
pub(crate) fn unescape_xstring(text: &str) -> Cow<'_, str> {
    if !text.contains("_x") {
        return Cow::Borrowed(text);
    }
    let mut decoded = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(start) = rest.find("_x") {
        let (before, tail) = rest.split_at(start);
        decoded.push_str(before);
        match escape_at(tail) {
            Escape::Character(character, length) => {
                decoded.push(character);
                rest = tail.get(length..).unwrap_or_default();
            }
            Escape::LoneSurrogate => return Cow::Owned(decoded),
            Escape::Plain => {
                decoded.push_str("_x");
                rest = tail.get(2..).unwrap_or_default();
            }
        }
    }
    decoded.push_str(rest);
    Cow::Owned(decoded)
}

const ESCAPE_LEN: usize = "_x0000_".len();

enum Escape {
    /// A character and the bytes its escapes take.
    Character(char, usize),
    LoneSurrogate,
    Plain,
}

/// The code of the escape that `tail` starts with, if it starts with one.
fn escape_code(tail: &str) -> Option<u32> {
    let digits = tail.get(2..6)?;
    if tail.as_bytes().get(6) != Some(&b'_') || !digits.bytes().all(|byte| byte.is_ascii_hexdigit())
    {
        return None;
    }
    u32::from_str_radix(digits, 16).ok()
}

/// What the escape that `tail` may start with stands for.
fn escape_at(tail: &str) -> Escape {
    let Some(code) = escape_code(tail) else {
        return Escape::Plain;
    };
    let low_surrogate = |code: Option<u32>| code.filter(|code| (0xDC00..0xE000).contains(code));
    if (0xD800..0xDC00).contains(&code) {
        let low = tail
            .get(ESCAPE_LEN..)
            .and_then(escape_code)
            .and_then(|low| low_surrogate(Some(low)));
        return match low {
            Some(low) => {
                let combined = 0x1_0000 + ((code - 0xD800) << 10) + (low - 0xDC00);
                char::from_u32(combined).map_or(Escape::LoneSurrogate, |character| {
                    Escape::Character(character, 2 * ESCAPE_LEN)
                })
            }
            None => Escape::LoneSurrogate,
        };
    }
    match char::from_u32(code) {
        Some(character) => Escape::Character(character, ESCAPE_LEN),
        None => Escape::LoneSurrogate,
    }
}

/// The text of the element just opened, read up to its end tag.
pub(crate) fn element_text<R: BufRead>(
    reader: &mut Reader<R>,
    buf: &mut Vec<u8>,
    part: &str,
) -> Result<String, Error> {
    let mut text = String::new();
    let mut depth = 0_usize;
    loop {
        buf.clear();
        match reader
            .read_event_into(buf)
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Text(content) => text.push_str(&content.xml10_content()),
            Event::CData(content) => text.push_str(&content.xml10_content()),
            Event::GeneralRef(reference) => push_reference(&mut text, &reference, part)?,
            Event::Start(_) => depth += 1,
            Event::End(_) => {
                if depth == 0 {
                    return Ok(text);
                }
                depth -= 1;
            }
            Event::Eof => return Err(Error::malformed(part, "unexpected end of file")),
            _ => {}
        }
    }
}

/// Skips the element just opened, including everything inside it.
pub(crate) fn skip_element<R: BufRead>(
    reader: &mut Reader<R>,
    start: &BytesStart<'_>,
    part: &str,
) -> Result<(), Error> {
    let mut scratch = Vec::new();
    reader
        .read_to_end_into(start.name(), &mut scratch)
        .map_err(|source| Error::xml(part, source))?;
    Ok(())
}

fn push_reference(text: &mut String, reference: &BytesRef<'_>, part: &str) -> Result<(), Error> {
    if let Some(character) = reference
        .resolve_char_ref()
        .map_err(|source| Error::xml(part, source))?
    {
        text.push(character);
        return Ok(());
    }
    let name = reference.xml10_content();
    let resolved = resolve_xml_entity(&name)
        .ok_or_else(|| Error::malformed(part, format!("unknown entity &{name};")))?;
    text.push_str(resolved);
    Ok(())
}

#[cfg(test)]
mod tests {
    use quick_xml::events::BytesStart;

    use super::{read_attributes, resolve_attribute_value};
    use crate::Error;

    fn element(attributes: &str) -> BytesStart<'_> {
        BytesStart::from_content(format!("c {attributes}"), 1)
    }

    #[test]
    fn attributes_come_in_the_order_asked() {
        let start = element(r#"s="2" r="1""#);
        let [r, t, s] = read_attributes(&start, ["r", "t", "s"], "sheet").expect("well formed");
        assert_eq!(
            resolve_attribute_value(r.as_ref(), "sheet").expect("a value"),
            Some("1".to_owned())
        );
        assert!(t.is_none());
        assert_eq!(
            resolve_attribute_value(s.as_ref(), "sheet").expect("a value"),
            Some("2".to_owned())
        );
    }

    #[test]
    fn the_first_attribute_of_a_name_counts() {
        let start = element(r#"s="2" x:r="1" r="9""#);
        let [r] = read_attributes(&start, ["r"], "sheet").expect("well formed");
        assert_eq!(
            resolve_attribute_value(r.as_ref(), "sheet").expect("a value"),
            Some("1".to_owned())
        );
    }

    #[test]
    fn a_value_is_resolved_only_when_it_is_asked_for() {
        let start = element(r#"r="a&amp;b" ref="&bogus;""#);
        let [r, reference] = read_attributes(&start, ["r", "ref"], "sheet").expect("well formed");
        assert_eq!(
            resolve_attribute_value(r.as_ref(), "sheet").expect("a value"),
            Some("a&b".to_owned())
        );
        assert!(matches!(
            resolve_attribute_value(reference.as_ref(), "sheet"),
            Err(Error::Xml { part, .. }) if part == "sheet"
        ));
    }
}
