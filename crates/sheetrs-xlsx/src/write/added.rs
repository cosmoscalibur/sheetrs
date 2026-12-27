//! What a package needs when the sheets of its workbook are not the ones it was read with: the
//! parts, relationships and entries of the sheets that were added, and the places that the
//! names and the active tab give to the sheets that moved.

use std::borrow::Cow;
use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;

use sheetrs_core::{CellRef, OpaquePackage, OpaquePart, SheetOpaque, Visibility, Workbook};

use crate::CONTENT_TYPES_PART;
use crate::Error;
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
    /// The new path of the part of each sheet that is not named by its place.
    renames: HashMap<String, String>,
}

/// The part that `LibreOffice` gives the sheet at `index` when it saves a workbook: sheets are
/// numbered in the order of the tabs, from 1, in the directory `xl/worksheets`. A number that an
/// entry of the package that is not a sheet already has, or that another sheet took, is skipped.
fn numbered_part(index: usize, used: &mut HashSet<String>) -> String {
    let part = (index + 1..=index + 1 + used.len())
        .map(|number| format!("xl/worksheets/sheet{number}.xml"))
        .find(|part| !used.contains(part))
        .expect("among one more candidate than there are used names, one is free");
    used.insert(part.clone());
    part
}

/// Whether a part is directly in `xl/worksheets`, where the relative targets of its relationships
/// stay valid after the part is renamed in the same directory.
fn in_worksheets(part: &str) -> bool {
    part.strip_prefix("xl/worksheets/")
        .is_some_and(|file| !file.contains('/'))
}

/// Where the value of the first attribute `name` in `text` is, between double or single quotes.
fn attribute_span(text: &str, name: &str) -> Option<(usize, usize)> {
    text.match_indices(name).find_map(|(at, _)| {
        text[..at]
            .ends_with([' ', '\t', '\r', '\n'])
            .then_some(())?;
        let rest = text[at + name.len()..].trim_start().strip_prefix('=')?;
        let rest = rest.trim_start();
        let quote = rest.chars().next().filter(|c| matches!(c, '"' | '\''))?;
        let from = text.len() - rest.len() + 1;
        Some((from, from + text[from..].find(quote)?))
    })
}

/// The values of the attribute `name` in `text`, in order.
fn values<'a>(text: &'a str, name: &str) -> Vec<&'a str> {
    let mut found = Vec::new();
    let mut rest = text;
    while let Some((at, end)) = attribute_span(rest, name) {
        found.push(&rest[at..end]);
        rest = &rest[end..];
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
        let mut sheet_ids: u64 = 0;
        for opaque in workbook.sheets().filter_map(|sheet| sheet.opaque()) {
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
        let mut renames = HashMap::new();
        let mut used: HashSet<String> = package.parts.iter().map(|p| p.name.clone()).collect();
        for (index, sheet) in workbook.sheets().enumerate() {
            // A sheet that was added has no entry, though it may hold what is around its cells.
            if let Some(opaque) = sheet.opaque().filter(|opaque| !opaque.entry.is_empty()) {
                // A sheet outside `xl/worksheets` keeps its part: its relationships have targets
                // relative to the directory it is in.
                let part = if in_worksheets(&opaque.part) {
                    numbered_part(index, &mut used)
                } else {
                    opaque.part.clone()
                };
                if part != opaque.part {
                    renames.insert(opaque.part.clone(), part.clone());
                }
                slots.push(Slot {
                    part,
                    entry: opaque.entry.clone(),
                    opaque: Some(opaque),
                });
                continue;
            }
            let part = numbered_part(index, &mut used);
            let id = (1..=u32::MAX)
                .map(|number| format!("rId{number}"))
                .find(|id| !ids.contains(id))
                .expect("there are more numbers than relationships");
            sheet_ids += 1;
            ids.insert(id.clone());
            let framed = sheet.opaque();
            if let Some(opaque) = framed {
                renames.insert(opaque.part.clone(), part.clone());
            }
            slots.push(Slot {
                entry: format!(r#"sheetId="{sheet_ids}" {prefix}:id="{id}""#),
                part: part.clone(),
                opaque: framed,
            });
            added.push((part, id));
        }
        Self {
            slots,
            added,
            renames,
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
        // The relationships of the part that a sheet was framed with, and that no sheet has any
        // more, go too.
        let orphan = name
            .strip_prefix("xl/worksheets/_rels/frame")
            .and_then(|file| file.strip_suffix(".rels"))
            .is_some_and(|file| {
                !self
                    .renames
                    .contains_key(&format!("xl/worksheets/frame{file}"))
            });
        !orphan
            && !self.gone.iter().any(|part| {
                part.rsplit_once('/').is_some_and(|(directory, file)| {
                    name == format!("{directory}/_rels/{file}.rels")
                })
            })
    }

    /// The name `name` has in the package written: the relationships of a sheet go with its part.
    pub(super) fn named<'b>(&self, name: &'b str) -> Cow<'b, str> {
        let renamed = name
            .strip_prefix("xl/worksheets/_rels/")
            .and_then(|file| file.strip_suffix(".rels"))
            .and_then(|file| self.renames.get(&format!("xl/worksheets/{file}")))
            .and_then(|new| new.strip_prefix("xl/worksheets/"));
        match renamed {
            Some(file) => Cow::Owned(format!("xl/worksheets/_rels/{file}.rels")),
            None => Cow::Borrowed(name),
        }
    }

    /// The bytes of `part` with the sheets that were added registered in it and the sheets that
    /// were renamed under their new names, when it is a part that lists the sheets of the package.
    pub(super) fn patch<'b>(&self, part: &'b OpaquePart) -> Result<Cow<'b, [u8]>, Error> {
        let end = match part.name.as_str() {
            RELATIONSHIPS_PART => "</Relationships>",
            CONTENT_TYPES_PART => "</Types>",
            _ => return Ok(Cow::Borrowed(&part.bytes)),
        };
        let lossy = String::from_utf8_lossy(&part.bytes);
        let (tag, attribute) = if part.name == RELATIONSHIPS_PART {
            ("Relationship", "Target")
        } else {
            ("Override", "PartName")
        };
        let rewrites = !self.renames.is_empty() || !self.gone.is_empty();
        if rewrites && !all_have(&lossy, tag, attribute) {
            return Err(Error::Unsupported(format!(
                "an element {tag} of {} has no {attribute} in quotes, so the sheets cannot be renamed or removed in it",
                part.name
            )));
        }
        let moved = if part.name == RELATIONSHIPS_PART {
            let kept = without_elements(&lossy, "Relationship", "Target", |target| {
                self.gone.contains(&crate::resolve_target(target))
            });
            mapped_values(&kept, "Relationship", "Target", |target| {
                self.renames
                    .get(&crate::resolve_target(target))
                    .map(|new| new.strip_prefix("xl/").unwrap_or(new).to_owned())
            })
        } else {
            let kept = without_elements(&lossy, "Override", "PartName", |name| {
                self.gone
                    .iter()
                    .any(|gone| name.strip_prefix('/') == Some(gone))
            });
            mapped_values(&kept, "Override", "PartName", |name| {
                name.strip_prefix('/')
                    .and_then(|old| self.renames.get(old))
                    .map(|new| format!("/{new}"))
            })
        };
        let mut elements = String::new();
        for (path, id) in &self.added {
            if part.name == RELATIONSHIPS_PART {
                let _ = write!(
                    elements,
                    r#"<Relationship Id="{id}" Type="{RELATIONSHIPS_NAMESPACE}/worksheet" Target="{}"/>"#,
                    path.strip_prefix("xl/").unwrap_or(path)
                );
            } else if !values(&moved, "PartName").contains(&format!("/{path}").as_str()) {
                let _ = write!(
                    elements,
                    r#"<Override PartName="/{path}" ContentType="{WORKSHEET_CONTENT_TYPE}"/>"#
                );
            }
        }
        let changed = moved != lossy;
        Ok(match moved.rfind(end) {
            Some(at) if !elements.is_empty() => {
                Cow::Owned(format!("{}{elements}{}", &moved[..at], &moved[at..]).into_bytes())
            }
            _ if changed => Cow::Owned(moved.into_bytes()),
            _ => Cow::Borrowed(&part.bytes),
        })
    }
}

/// Whether every element `tag` of `text` has the attribute `attribute`.
fn all_have(text: &str, tag: &str, attribute: &str) -> bool {
    let open = format!("<{tag}");
    text.split(&open).skip(1).all(|rest| {
        let named = rest.starts_with([' ', '/', '>', '\n', '\t', '\r']);
        let element = rest.split('>').next().unwrap_or_default();
        !named || attribute_span(element, attribute).is_some()
    })
}

/// `text` with the value of the attribute `attribute` of each element `tag` replaced by what
/// `renamed` gives for it, when it gives one.
fn mapped_values(
    text: &str,
    tag: &str,
    attribute: &str,
    renamed: impl Fn(&str) -> Option<String>,
) -> String {
    let open = format!("<{tag}");
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(start) = rest.find(&open) {
        let after = &rest[start + open.len()..];
        let Some(tag_end) = after
            .starts_with([' ', '/', '>', '\n', '\t', '\r'])
            .then(|| after.find('>'))
            .flatten()
            .map(|at| start + open.len() + at + 1)
        else {
            out.push_str(&rest[..start + open.len()]);
            rest = &rest[start + open.len()..];
            continue;
        };
        let element = &rest[start..tag_end];
        let value = attribute_span(element, attribute);
        match value.and_then(|(from, to)| renamed(&element[from..to]).map(|new| (from, to, new))) {
            Some((from, to, new)) => {
                out.push_str(&rest[..start + from]);
                out.push_str(&new);
                out.push_str(&rest[start + to..tag_end]);
            }
            None => out.push_str(&rest[..tag_end]),
        }
        rest = &rest[tag_end..];
    }
    out.push_str(rest);
    out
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
    let start = text.find(marker)?;
    let (at, end) = attribute_span(&text[start..], name)?;
    Some((start + at, start + end))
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

/// The elements `kept` with, for each sheet that has an automatic filter, the name of the range
/// it covers in place of the one they have, as `LibreOffice` writes it from the filter.
pub(super) fn with_filter_names(mut kept: Vec<String>, workbook: &Workbook) -> Vec<String> {
    for (index, sheet) in workbook.sheets().enumerate() {
        let Some(range) = sheet
            .opaque()
            .and_then(|opaque| filtered_range(&opaque.frame.tail))
        else {
            continue;
        };
        let scope = format!(r#"localSheetId="{index}""#);
        kept.retain(|element| {
            !(element.contains("_xlnm._FilterDatabase") && element.contains(&scope))
        });
        let name = sheet.name().replace('\'', "''");
        let mut element =
            format!(r#"<definedName name="_xlnm._FilterDatabase" {scope} hidden="1">"#);
        super::push_text(&mut element, &format!("'{name}'!{range}"));
        element.push_str("</definedName>");
        kept.push(element);
    }
    kept
}

/// The range of the automatic filter of a sheet, with absolute addresses from the first corner to
/// the last, from the XML after its cells. The filters of its custom views are not the one of the
/// sheet.
fn filtered_range(tail: &[u8]) -> Option<String> {
    let tail = String::from_utf8_lossy(tail);
    let own = tail.split("<customSheetViews").next()?;
    let tag = own
        .split("<autoFilter")
        .skip(1)
        .find(|after| after.starts_with(char::is_whitespace))?;
    let tag = &tag[..tag.find('>')?];
    let (from, to) = attribute_span(tag, "ref")?;
    let (first, last) = tag[from..to]
        .split_once(':')
        .map_or((&tag[from..to], None), |(first, last)| (first, Some(last)));
    let first = CellRef::from_a1(first).ok()?;
    let last = match last {
        Some(last) => Some(CellRef::from_a1(last).ok()?),
        None => None,
    };
    let written = |row: u32, col: u32| {
        let mut cell = first;
        (cell.row.index, cell.col.index) = (row, col);
        (cell.row.absolute, cell.col.absolute) = (true, true);
        cell.to_a1()
    };
    Some(match last {
        Some(last) => format!(
            "{}:{}",
            written(
                first.row.index.min(last.row.index),
                first.col.index.min(last.col.index)
            ),
            written(
                first.row.index.max(last.row.index),
                first.col.index.max(last.col.index)
            )
        ),
        None => written(first.row.index, first.col.index),
    })
}

/// The head of the workbook part with the flag of the date system set to whether the workbook
/// counts from 1904, which is all that XLSX says, as `LibreOffice` writes it.
pub(super) fn head_with_date_system(head: &str, from_1904: bool) -> String {
    // Of several, the last one is read.
    let properties = head
        .match_indices("<workbookPr")
        .map(|(at, found)| (at, at + found.len()))
        .filter(|&(_, after)| head[after..].starts_with([' ', '/', '>', '\n', '\t', '\r']))
        .last();
    let Some((at, after)) = properties else {
        let element = r#"<workbookPr date1904="true"/>"#;
        if !from_1904 {
            return head.to_owned();
        }
        // It comes before the protection and the views of the workbook.
        let before = ["<workbookProtection", "<bookViews"]
            .into_iter()
            .find_map(|next| head.find(next))
            .unwrap_or(head.len());
        return format!("{}{element}{}", &head[..before], &head[before..]);
    };
    let tag = &head[at..at + head[at..].find('>').unwrap_or(head.len() - at)];
    match attribute_span(tag, "date1904") {
        Some((from, to)) => format!("{}{from_1904}{}", &head[..at + from], &head[at + to..]),
        None => format!(
            r#"{} date1904="{from_1904}"{}"#,
            &head[..after],
            &head[after..]
        ),
    }
}

/// The head of the workbook part with the active tab of its first workbook view, the one that is
/// read, on the active sheet of the workbook, and the tabs of that view starting at the first
/// shown sheet, as `LibreOffice` writes it; a head without a workbook view gets one when that
/// sheet is not the first.
pub(super) fn head_with_active_sheet(head: &str, workbook: &Workbook) -> String {
    let active = workbook.active_sheet();
    let first = workbook
        .sheets()
        .position(|sheet| sheet.visibility() == Visibility::Visible)
        .unwrap_or(0);
    let view = head
        .find("<workbookView")
        .and_then(|at| Some((at, at + head[at..].find('>')?)));
    if let Some((at, end)) = view {
        let mut tag = head[at..end].to_owned();
        match attribute_span(&tag, "firstSheet") {
            Some((from, to)) => tag.replace_range(from..to, &first.to_string()),
            None if first == 0 => {}
            None => tag.insert_str("<workbookView".len(), &format!(r#" firstSheet="{first}""#)),
        }
        let head = format!("{}{tag}{}", &head[..at], &head[end..]);
        let end = at + tag.len();
        let tag = &head[at..end];
        return match attribute_span(tag, "activeTab") {
            Some((from, to)) => format!("{}{active}{}", &head[..at + from], &head[at + to..]),
            None if active == 0 => head.clone(),
            None => {
                let name_end = at + "<workbookView".len();
                format!(
                    r#"{} activeTab="{active}"{}"#,
                    &head[..name_end],
                    &head[name_end..]
                )
            }
        };
    }
    if active == 0 && first == 0 {
        return head.to_owned();
    }
    let views = format!(
        r#"<bookViews><workbookView firstSheet="{first}" activeTab="{active}"/></bookViews>"#
    );
    match head.find("<bookViews/>") {
        Some(at) => format!(
            "{}{views}{}",
            &head[..at],
            &head[at + "<bookViews/>".len()..]
        ),
        None => format!("{head}{views}"),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_flag_of_the_date_system_is_added_to_the_properties_that_lack_it() {
        assert_eq!(
            head_with_date_system(r#"<workbook><workbookPr backupFile="false"/>"#, true),
            r#"<workbook><workbookPr date1904="true" backupFile="false"/>"#
        );
    }

    #[test]
    fn the_flag_of_the_date_system_is_replaced_however_it_is_spaced() {
        assert_eq!(
            head_with_date_system("<workbook><workbookPr\ndate1904 = '1'/>", false),
            "<workbook><workbookPr\ndate1904 = 'false'/>"
        );
    }

    #[test]
    fn the_prefix_of_the_relationships_follows_the_part() {
        let head = format!(r#"<workbook xmlns:rel="{RELATIONSHIPS_NAMESPACE}">"#);
        assert_eq!(relationship_prefix(&head), "rel");
    }

    #[test]
    fn the_prefix_of_the_relationships_is_r_when_the_part_declares_none() {
        assert_eq!(relationship_prefix("<workbook>"), "r");
    }
}
