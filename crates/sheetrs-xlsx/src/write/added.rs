//! What a package needs when the sheets of its workbook are not the ones it was read with: the
//! parts, relationships and entries of the sheets that were added, and the places that the
//! names and the active tab give to the sheets that moved.

use std::borrow::Cow;
use std::collections::HashSet;
use std::fmt::Write as _;

use sheetrs_core::{OpaquePackage, OpaquePart, SheetOpaque, Visibility, Workbook};

use crate::CONTENT_TYPES_PART;
use crate::parts::RELATIONSHIPS_PART;

const RELATIONSHIPS_NAMESPACE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WORKSHEET_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

/// Where a sheet of the workbook goes in the package.
pub(super) struct Slot<'a> {
    /// The path of the part of the sheet.
    pub part: String,
    /// The attributes of its entry in the workbook part, except its name and state.
    pub entry: String,
    /// What the sheet carries from the package; `None` for a sheet that was added.
    pub opaque: Option<&'a SheetOpaque>,
}

/// The slots of the sheets of a workbook, and the parts that the added ones are registered in.
pub(super) struct Layout<'a> {
    pub slots: Vec<Slot<'a>>,
    added: Vec<(String, String)>,
    /// The parts of the sheets the package had and the workbook no longer has.
    gone: Vec<String>,
}

/// The values of the attribute `name` in `text`, in order.
fn values<'a>(text: &'a str, name: &str) -> Vec<&'a str> {
    let needle = format!(" {name}=\"");
    let mut found = Vec::new();
    let mut rest = text;
    while let Some(at) = rest.find(&needle) {
        let after = &rest[at + needle.len()..];
        let Some(end) = after.find('"') else { break };
        found.push(&after[..end]);
        rest = &after[end..];
    }
    found
}

/// The prefix that the workbook part gives to the namespace of relationships.
fn relationship_prefix(head: &str) -> &str {
    let marker = format!("=\"{RELATIONSHIPS_NAMESPACE}\"");
    head.find(&marker)
        .and_then(|end| {
            head[..end]
                .rfind("xmlns:")
                .map(|start| &head[start + 6..end])
        })
        .unwrap_or("r")
}

impl<'a> Layout<'a> {
    pub(super) fn new(workbook: &'a Workbook, package: &OpaquePackage) -> Self {
        let mut parts: HashSet<String> = package.parts.iter().map(|p| p.name.clone()).collect();
        parts.extend(package.sheet_parts.iter().cloned());
        let mut sheet_ids: u64 = 0;
        for opaque in workbook.sheets().filter_map(|sheet| sheet.opaque()) {
            parts.insert(opaque.part.clone());
            sheet_ids = sheet_ids.max(
                values(&format!(" {}", opaque.entry), "sheetId")
                    .iter()
                    .filter_map(|id| id.parse().ok())
                    .max()
                    .unwrap_or(0),
            );
        }
        let relationships = package
            .parts
            .iter()
            .find(|part| part.name == RELATIONSHIPS_PART)
            .map(|part| String::from_utf8_lossy(&part.bytes).into_owned())
            .unwrap_or_default();
        let mut ids: HashSet<String> = values(&relationships, "Id")
            .into_iter()
            .map(str::to_owned)
            .collect();
        let head = String::from_utf8_lossy(&package.frame.head).into_owned();
        let prefix = relationship_prefix(&head);
        let workbook_parts: HashSet<&String> = workbook
            .sheets()
            .filter_map(|sheet| sheet.opaque().map(|opaque| &opaque.part))
            .collect();
        let mut slots = Vec::new();
        let mut added = Vec::new();
        for sheet in workbook.sheets() {
            if let Some(opaque) = sheet.opaque() {
                slots.push(Slot {
                    part: opaque.part.clone(),
                    entry: opaque.entry.clone(),
                    opaque: Some(opaque),
                });
                continue;
            }
            let part = (1..=u32::MAX)
                .map(|number| format!("xl/worksheets/sheet{number}.xml"))
                .find(|part| !parts.contains(part))
                .unwrap_or_default();
            let id = (1..=u32::MAX)
                .map(|number| format!("rId{number}"))
                .find(|id| !ids.contains(id))
                .unwrap_or_default();
            sheet_ids += 1;
            parts.insert(part.clone());
            ids.insert(id.clone());
            slots.push(Slot {
                entry: format!(r#"sheetId="{sheet_ids}" {prefix}:id="{id}""#),
                part: part.clone(),
                opaque: None,
            });
            added.push((part, id));
        }
        Self {
            slots,
            added,
            gone: package
                .sheet_parts
                .iter()
                .filter(|part| !workbook_parts.contains(*part))
                .cloned()
                .collect(),
        }
    }

    /// Whether the package keeps the entry `name`: the relationships of the part of a sheet that
    /// is no longer in the workbook go with it.
    pub(super) fn keeps(&self, name: &str) -> bool {
        !self.gone.iter().any(|part| {
            part.rsplit_once('/')
                .is_some_and(|(directory, file)| name == format!("{directory}/_rels/{file}.rels"))
        })
    }

    /// The bytes of `part` with the sheets that were added registered in it, when it is a part
    /// that lists the sheets of the package.
    pub(super) fn patch<'b>(&self, part: &'b OpaquePart) -> Cow<'b, [u8]> {
        let end = match part.name.as_str() {
            RELATIONSHIPS_PART => "</Relationships>",
            CONTENT_TYPES_PART => "</Types>",
            _ => return Cow::Borrowed(&part.bytes),
        };
        let mut elements = String::new();
        for (path, id) in &self.added {
            if part.name == RELATIONSHIPS_PART {
                let _ = write!(
                    elements,
                    r#"<Relationship Id="{id}" Type="{RELATIONSHIPS_NAMESPACE}/worksheet" Target="{}"/>"#,
                    path.strip_prefix("xl/").unwrap_or(path)
                );
            } else if !String::from_utf8_lossy(&part.bytes)
                .contains(&format!(r#"PartName="/{path}""#))
            {
                let _ = write!(
                    elements,
                    r#"<Override PartName="/{path}" ContentType="{WORKSHEET_CONTENT_TYPE}"/>"#
                );
            }
        }
        let lossy = String::from_utf8_lossy(&part.bytes);
        let text = if part.name == RELATIONSHIPS_PART {
            without_elements(&lossy, "Relationship", "Target", |target| {
                self.gone.contains(&crate::resolve_target(target))
            })
        } else {
            without_elements(&lossy, "Override", "PartName", |name| {
                self.gone
                    .iter()
                    .any(|gone| name.strip_prefix('/') == Some(gone))
            })
        };
        let changed = text != lossy;
        match text.rfind(end) {
            Some(at) if !elements.is_empty() => {
                Cow::Owned(format!("{}{elements}{}", &text[..at], &text[at..]).into_bytes())
            }
            _ if changed => Cow::Owned(text.into_bytes()),
            _ => Cow::Borrowed(&part.bytes),
        }
    }
}

/// `text` without the elements `tag` whose attribute `attribute` is one that `gone` accepts; an
/// element is taken as far as its `/>` or its closing tag.
fn without_elements(text: &str, tag: &str, attribute: &str, gone: impl Fn(&str) -> bool) -> String {
    let open = format!("<{tag}");
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(start) = rest.find(&open) {
        let after = &rest[start + open.len()..];
        let named = after.starts_with([' ', '/', '>', '\n', '\t', '\r']);
        let tag_end = after.find('>').map(|at| start + open.len() + at + 1);
        let Some(tag_end) = tag_end.filter(|_| named) else {
            out.push_str(&rest[..start + open.len()]);
            rest = &rest[start + open.len()..];
            continue;
        };
        let end = if rest[..tag_end].ends_with("/>") {
            tag_end
        } else {
            let close = format!("</{tag}>");
            rest[tag_end..]
                .find(&close)
                .map_or(tag_end, |at| tag_end + at + close.len())
        };
        let element = &rest[start..tag_end];
        let value = values(element, attribute).first().copied();
        out.push_str(&rest[..start]);
        if !value.is_some_and(&gone) {
            out.push_str(&rest[start..end]);
        }
        rest = &rest[end..];
    }
    out.push_str(rest);
    out
}

/// The index that the sheet which was at `position` when the package was read has now.
fn current_index(workbook: &Workbook, position: usize) -> Option<usize> {
    workbook.sheets().position(|sheet| {
        sheet
            .opaque()
            .is_some_and(|opaque| opaque.position == position)
    })
}

/// Where the value of the attribute `name` that follows `marker` is in `text`.
fn value_span(text: &str, marker: &str, name: &str) -> Option<(usize, usize)> {
    let needle = format!(" {name}=\"");
    let start = text.find(marker)?;
    let at = start + text[start..].find(&needle)? + needle.len();
    let end = at + text[at..].find('"')?;
    Some((at, end))
}

/// `text` with the value of the attribute `name` that follows `marker` replaced by the index
/// that the sheet it names has now; `None` when that sheet is no longer in the workbook.
fn renumbered(text: &str, marker: &str, name: &str, workbook: &Workbook) -> Option<String> {
    let Some((at, end)) = value_span(text, marker, name) else {
        return Some(text.to_owned());
    };
    let index = text[at..end]
        .parse::<usize>()
        .ok()
        .and_then(|position| current_index(workbook, position))?;
    Some(format!("{}{index}{}", &text[..at], &text[end..]))
}

/// The elements of the names that the package keeps as text, with the sheet of each as the
/// workbook has it now; a name of a sheet that is gone is dropped.
pub(super) fn renumbered_names(unread: &[String], workbook: &Workbook) -> Vec<String> {
    unread
        .iter()
        .filter_map(|element| renumbered(element, "<definedName", "localSheetId", workbook))
        .collect()
}

/// The head of the workbook part with the active tab on the sheet that was active, or, when that
/// sheet is gone, on the first shown sheet that came after it in the package, or the last shown
/// one before it, or the sheet that took its place when none is shown.
pub(super) fn renumbered_head(head: &str, workbook: &Workbook) -> String {
    renumbered(head, "<workbookView", "activeTab", workbook).unwrap_or_else(|| {
        let Some((at, end)) = value_span(head, "<workbookView", "activeTab") else {
            return head.to_owned();
        };
        let old = head[at..end].parse::<usize>().unwrap_or(0);
        let count = workbook.sheets().len();
        let place = workbook
            .sheets()
            .position(|sheet| sheet.opaque().is_some_and(|opaque| opaque.position > old))
            .unwrap_or(count);
        let shown: Vec<bool> = workbook
            .sheets()
            .map(|sheet| sheet.visibility() == Visibility::Visible)
            .collect();
        let index = (place..count)
            .find(|index| shown[*index])
            .or_else(|| (0..place).rev().find(|index| shown[*index]))
            .unwrap_or_else(|| place.min(count.saturating_sub(1)));
        format!("{}{index}{}", &head[..at], &head[end..])
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_prefix_of_the_relationships_is_the_one_the_part_declares() {
        let head = format!(r#"<workbook xmlns:rel="{RELATIONSHIPS_NAMESPACE}">"#);
        assert_eq!(relationship_prefix(&head), "rel");
        assert_eq!(relationship_prefix("<workbook>"), "r");
    }

    #[test]
    fn the_values_of_an_attribute_are_listed_in_order() {
        assert_eq!(values(r#"<a Id="x"/><b Id="y"/>"#, "Id"), ["x", "y"]);
    }
}
