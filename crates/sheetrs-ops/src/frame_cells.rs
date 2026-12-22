//! What the XML around the cells of an XLSX sheet ties to a rectangle of cells, and that travels
//! with them when they are copied or cut: the merged cells, the conditional formats, the data
//! validations and the hyperlinks.

use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;
use std::ops::Range;

use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS};

use crate::frame::{
    attribute, element_end, parse_cell, recount, rewrite_formulas, with_attribute, write_cell,
};

/// Writes a formula as it reads so many rows and columns away: its relative references move.
pub(crate) type Shift<'a> = dyn Fn(&str, i64, i64) -> String + 'a;

/// The [`Shift`] of a validation, which keeps its text wherever it goes.
fn kept(formula: &str, _: i64, _: i64) -> String {
    formula.to_owned()
}

/// A rectangle of cells as its first and last one.
pub(crate) type Rect = (CellPos, CellPos);

/// The elements of a sheet that a rectangle of its cells carries.
#[derive(Debug, Clone, Default)]
pub(crate) struct FrameCells {
    merges: Vec<Rect>,
    formats: Vec<Rule>,
    validations: Vec<Rule>,
    links: Vec<Link>,
}

/// A hyperlink, with the relationship of its part that it names, when it names one.
#[derive(Debug, Clone)]
struct Link {
    element: String,
    area: Rect,
    relationship: Option<String>,
}

/// A conditional format or a data validation, with the areas of the rectangle that it covers, and
/// the cell that its relative references are written from (see [`origin`]).
#[derive(Debug, Clone)]
struct Rule {
    element: String,
    areas: Vec<Rect>,
    base: CellPos,
}

/// The elements of the worksheet, after the cells, in the order that the format requires.
const ORDER: [&str; 32] = [
    "sheetCalcPr",
    "sheetProtection",
    "protectedRanges",
    "scenarios",
    "autoFilter",
    "sortState",
    "dataConsolidate",
    "customSheetViews",
    "mergeCells",
    "phoneticPr",
    "conditionalFormatting",
    "dataValidations",
    "hyperlinks",
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "rowBreaks",
    "colBreaks",
    "customProperties",
    "cellWatches",
    "ignoredErrors",
    "smartTags",
    "drawing",
    "legacyDrawing",
    "legacyDrawingHF",
    "picture",
    "oleObjects",
    "controls",
    "webPublishItems",
    "tableParts",
    "extLst",
];

pub(crate) fn intersection(a: Rect, b: Rect) -> Option<Rect> {
    let first = CellPos {
        row: a.0.row.max(b.0.row),
        col: a.0.col.max(b.0.col),
    };
    let last = CellPos {
        row: a.1.row.min(b.1.row),
        col: a.1.col.min(b.1.col),
    };
    (first.row <= last.row && first.col <= last.col).then_some((first, last))
}

fn inside(area: Rect, outer: Rect) -> bool {
    intersection(area, outer) == Some(area)
}

/// The parts of `area` that `hole` does not cover.
pub(crate) fn without_rect(area: Rect, hole: Rect) -> Vec<Rect> {
    let Some(cut) = intersection(area, hole) else {
        return vec![area];
    };
    let rect = |top: u32, left: u32, bottom: u32, right: u32| {
        (
            CellPos {
                row: top,
                col: left,
            },
            CellPos {
                row: bottom,
                col: right,
            },
        )
    };
    let (first, last) = area;
    let mut parts = Vec::new();
    if first.row < cut.0.row {
        parts.push(rect(first.row, first.col, cut.0.row - 1, last.col));
    }
    if cut.1.row < last.row {
        parts.push(rect(cut.1.row + 1, first.col, last.row, last.col));
    }
    if first.col < cut.0.col {
        parts.push(rect(cut.0.row, first.col, cut.1.row, cut.0.col - 1));
    }
    if cut.1.col < last.col {
        parts.push(rect(cut.0.row, cut.1.col + 1, cut.1.row, last.col));
    }
    parts
}

fn parse_area(text: &str) -> Option<Rect> {
    let (from, to) = text.split_once(':').unwrap_or((text, text));
    let (c1, r1, ..) = parse_cell(from)?;
    let (c2, r2, ..) = parse_cell(to)?;
    Some((
        CellPos {
            row: r1.min(r2),
            col: c1.min(c2),
        },
        CellPos {
            row: r1.max(r2),
            col: c1.max(c2),
        },
    ))
}

fn parse_areas(text: &str) -> Vec<Rect> {
    text.split_whitespace().filter_map(parse_area).collect()
}

fn write_area((first, last): Rect) -> String {
    let from = write_cell(first.col, first.row, false, false);
    if first == last {
        from
    } else {
        format!("{from}:{}", write_cell(last.col, last.row, false, false))
    }
}

fn write_areas(areas: &[Rect]) -> String {
    areas
        .iter()
        .map(|area| write_area(*area))
        .collect::<Vec<_>>()
        .join(" ")
}

/// The start tags of the elements called `name` in `text`, as the range of each whole element.
fn elements(text: &str, name: &str) -> Vec<Range<usize>> {
    let open = format!("<{name}");
    let mut found = Vec::new();
    let mut at = 0;
    while let Some(start) = text[at..].find(&open).map(|place| at + place) {
        let after = text[start + open.len()..].chars().next();
        if after.is_some_and(|c| c.is_whitespace() || c == '/' || c == '>') {
            let end = element_end(text, start, name);
            found.push(start..end);
            at = end;
        } else {
            at = start + open.len();
        }
    }
    found
}

fn start_tag(element: &str) -> &str {
    &element[..element.find('>').map_or(element.len(), |at| at + 1)]
}

fn value_of<'a>(element: &'a str, name: &str) -> Option<&'a str> {
    attribute(start_tag(element), name).map(|(_, _, value)| value)
}

fn with_value(element: &str, name: &str, value: &str) -> String {
    let tag = start_tag(element);
    format!(
        "{}{}",
        with_attribute(tag, name, value),
        &element[tag.len()..]
    )
}

/// What two rules that do the same share: the element without its areas and its priority.
fn signature(element: &str) -> String {
    let mut out = with_value(element, "sqref", "");
    let mut at = 0;
    while let Some(start) = out[at..].find(" priority=\"").map(|place| at + place) {
        let value = start + " priority=\"".len();
        let Some(end) = out[value..].find('"').map(|place| value + place) else {
            break;
        };
        out.replace_range(value..end, "");
        at = value;
    }
    out
}

/// The top left corner of the rectangle that holds `areas`, from which the relative references of a
/// conditional format or a validation are written.
pub(crate) fn origin(areas: &[Rect]) -> Option<CellPos> {
    Some(CellPos {
        row: areas.iter().map(|area| area.0.row).min()?,
        col: areas.iter().map(|area| area.0.col).min()?,
    })
}

/// `element` with its formulas, written from `from`, written from `to`.
fn rebased(element: &str, from: CellPos, to: CellPos, shift: &Shift<'_>) -> String {
    let rows = i64::from(to.row) - i64::from(from.row);
    let columns = i64::from(to.col) - i64::from(from.col);
    rewrite_formulas(element, &|formula| shift(formula, rows, columns))
}

/// `element` without the identifier that Excel gives it, which no other element may repeat.
fn anonymous(element: &str) -> String {
    let mut out = element.to_owned();
    if let Some(start) = out.find(" xr:uid=\"") {
        let value = start + " xr:uid=\"".len();
        if let Some(end) = out[value..].find('"') {
            out.replace_range(start..=value + end, "");
        }
    }
    out
}

impl FrameCells {
    /// What the rectangle `taken` of the sheet whose XML after the cells is `tail` carries, with
    /// the relationships that the part of the sheet has, as the XML `relationships`.
    pub(crate) fn capture(tail: &str, relationships: &str, taken: Rect, shift: &Shift<'_>) -> Self {
        let merges = elements(tail, "mergeCell")
            .into_iter()
            .filter_map(|range| parse_area(value_of(&tail[range], "ref")?))
            .filter(|area| intersection((area.0, area.0), taken).is_some())
            .collect();
        let rules = |name: &str, shift: &Shift<'_>| {
            elements(tail, name)
                .into_iter()
                .filter_map(|range| {
                    let element = &tail[range];
                    let whole = parse_areas(value_of(element, "sqref")?);
                    let areas: Vec<Rect> = whole
                        .iter()
                        .filter_map(|area| intersection(*area, taken))
                        .collect();
                    let base = origin(&areas)?;
                    Some(Rule {
                        element: rebased(&anonymous(element), origin(&whole)?, base, shift),
                        areas,
                        base,
                    })
                })
                .collect()
        };
        let by_id: HashMap<&str, &str> = elements(relationships, "Relationship")
            .into_iter()
            .filter_map(|range| {
                let element = &relationships[range];
                Some((value_of(element, "Id")?, element))
            })
            .collect();
        let links = elements(tail, "hyperlink")
            .into_iter()
            .filter_map(|range| {
                let element = &tail[range];
                let area = parse_area(value_of(element, "ref")?)?;
                inside(area, taken).then(|| Link {
                    element: anonymous(element),
                    area,
                    relationship: value_of(element, "r:id")
                        .and_then(|id| by_id.get(id))
                        .map(|element| (*element).to_owned()),
                })
            })
            .collect();
        Self {
            merges,
            formats: rules("conditionalFormatting", shift),
            validations: rules("dataValidation", &kept),
            links,
        }
    }

    /// Whether a hyperlink that is carried names a relationship of its part.
    pub(crate) fn names_relationships(&self) -> bool {
        self.links.iter().any(|link| link.relationship.is_some())
    }

    /// How many elements are carried, which each place of a paste writes again.
    pub(crate) fn len(&self) -> usize {
        self.merges.len() + self.formats.len() + self.validations.len() + self.links.len()
    }

    /// Whether there is nothing to place.
    pub(crate) fn is_empty(&self) -> bool {
        self.merges.is_empty()
            && self.formats.is_empty()
            && self.validations.is_empty()
            && self.links.is_empty()
    }

    /// Writes the formulas that the conditional formats and validations hold again with
    /// `rewrite`.
    pub(crate) fn rewrite_rules(&mut self, rewrite: &dyn Fn(&str) -> String) {
        for rule in self.formats.iter_mut().chain(&mut self.validations) {
            rule.element = rewrite_formulas(&rule.element, rewrite);
        }
    }

    /// Names in the XML `relationships` of the part of another sheet the relationships of the
    /// hyperlinks, adding them to it; gives the XML to write when any was added.
    pub(crate) fn relate(&mut self, relationships: &str) -> Option<String> {
        let ids: HashSet<&str> = elements(relationships, "Relationship")
            .into_iter()
            .filter_map(|range| value_of(&relationships[range], "Id"))
            .collect();
        let mut number = 0_u32;
        let mut added = String::new();
        for link in &mut self.links {
            let Some(element) = &link.relationship else {
                continue;
            };
            let id = loop {
                number += 1;
                let id = format!("rId{number}");
                if !ids.contains(id.as_str()) {
                    break id;
                }
            };
            added.push_str(&with_value(element, "Id", &id));
            link.element = with_value(&link.element, "r:id", &id);
        }
        if added.is_empty() {
            return None;
        }
        let mut out = relationships.to_owned();
        let at = out.rfind("</Relationships>").unwrap_or(out.len());
        out.insert_str(at, &added);
        Some(out)
    }

    /// The XML after the cells of the sheet that is pasted into, with the elements of the
    /// rectangle taken from `from` placed in each rectangle of `places`, which lie side by side.
    /// The conditional formats, validations and hyperlinks that the places had give way to the
    /// ones carried, and the merged cells they had stay. A merged area that would overlap one of
    /// the sheet is left out. A rule that the sheet lacks is added. The formulas of the
    /// conditional formats are written by `formats` as they read from their new place. A
    /// hyperlink that names a relationship which its part lacks is left out.
    pub(crate) fn place(
        &self,
        tail: &str,
        from: CellPos,
        places: &[Rect],
        (shift, formats): (&Shift<'_>, &Shift<'_>),
    ) -> String {
        let Some(hole) = places.iter().copied().reduce(|a, b| {
            (
                CellPos {
                    row: a.0.row.min(b.0.row),
                    col: a.0.col.min(b.0.col),
                },
                CellPos {
                    row: a.1.row.max(b.1.row),
                    col: a.1.col.max(b.1.col),
                },
            )
        }) else {
            return tail.to_owned();
        };
        let out = remove_rules(tail, "conditionalFormatting", hole, shift);
        let mut out = without_links(&remove_rules(&out, "dataValidation", hole, &kept), hole);
        out = without_empty_containers(&out);
        if self.is_empty() {
            return out;
        }
        let moved = |area: Rect, place: Rect| -> Option<Rect> {
            let cell = |pos: CellPos| {
                let row = i64::from(pos.row) - i64::from(from.row) + i64::from(place.0.row);
                let col = i64::from(pos.col) - i64::from(from.col) + i64::from(place.0.col);
                Some(CellPos {
                    row: u32::try_from(row).ok().filter(|row| *row < MAX_ROWS)?,
                    col: u32::try_from(col).ok().filter(|col| *col < MAX_COLS)?,
                })
            };
            intersection((cell(area.0)?, cell(area.1)?), place)
        };
        out = self.place_areas(&out, hole, from, places, &moved);
        for (rules, container, name, rewrite, shift) in [
            (&self.formats, None, "conditionalFormatting", formats, shift),
            (
                &self.validations,
                Some("dataValidations"),
                "dataValidation",
                &kept as &Shift<'_>,
                &kept as &Shift<'_>,
            ),
        ] {
            for rule in rules {
                let areas: Vec<Rect> = places
                    .iter()
                    .flat_map(|place| rule.areas.iter().filter_map(|area| moved(*area, *place)))
                    .collect();
                let Some(base) = origin(&areas) else {
                    continue;
                };
                let carried = rebased(&rule.element, rule.base, base, rewrite);
                if let Some((range, whole)) = same_rule(&out, name, &carried, base, shift) {
                    joined(&mut out, range, &whole, areas, shift);
                    continue;
                }
                let element = with_value(&carried, "sqref", &write_areas(&coalesced(areas)));
                out = match container {
                    Some(container) => append_in(&out, container, &element),
                    None => insert_top(&out, name, &prioritized(&element, next_priority(&out))),
                };
            }
        }
        recount(&out)
    }

    /// `tail` with the merged areas and hyperlinks placed in each of `places`, which `hole` holds.
    fn place_areas(
        &self,
        tail: &str,
        hole: Rect,
        from: CellPos,
        places: &[Rect],
        moved: &dyn Fn(Rect, Rect) -> Option<Rect>,
    ) -> String {
        // A merged area goes whole where its first cell goes, so it can reach beyond the places.
        let extra_rows = self.merges.iter().map(|area| area.1.row - area.0.row).max();
        let extra_columns = self.merges.iter().map(|area| area.1.col - area.0.col).max();
        let mut reach = hole;
        reach.1.row = reach.1.row.saturating_add(extra_rows.unwrap_or(0));
        reach.1.col = reach.1.col.saturating_add(extra_columns.unwrap_or(0));
        // The places do not overlap, and neither do the merged areas of the clipboard, so a new
        // area only has to be checked against the ones that the sheet had.
        let held: Vec<Rect> = elements(tail, "mergeCell")
            .into_iter()
            .filter_map(|range| parse_area(value_of(&tail[range], "ref")?))
            .filter(|area| intersection(*area, reach).is_some())
            .collect();
        let mut merges = String::new();
        let mut links = String::new();
        // The written areas that reach beyond their place, which a later one could overlap.
        let mut reaching: Vec<Rect> = Vec::new();
        for place in places {
            reaching.retain(|area| area.1.row >= place.0.row);
            for merge in &self.merges {
                if let Some(area) = moved_merge(*merge, from, *place)
                    && held
                        .iter()
                        .chain(&reaching)
                        .all(|other| intersection(*other, area).is_none())
                {
                    if !inside(area, *place) {
                        reaching.push(area);
                    }
                    let _ = write!(merges, "<mergeCell ref=\"{}\"/>", write_area(area));
                }
            }
            for link in &self.links {
                if (link.relationship.is_some() || value_of(&link.element, "r:id").is_none())
                    && let Some(area) = moved(link.area, *place)
                {
                    links.push_str(&with_value(&link.element, "ref", &write_area(area)));
                }
            }
        }
        let out = append_in(tail, "mergeCells", &merges);
        append_in(&out, "hyperlinks", &links)
    }
}

/// Where the merged area `area` of cells taken from `from` goes when they are placed in `place`:
/// whole, from where its first cell goes, when that is in the place and the area in the sheet.
fn moved_merge(area: Rect, from: CellPos, place: Rect) -> Option<Rect> {
    let cell = |pos: CellPos| {
        Some(CellPos {
            row: (pos.row + place.0.row)
                .checked_sub(from.row)
                .filter(|row| *row < MAX_ROWS)?,
            col: (pos.col + place.0.col)
                .checked_sub(from.col)
                .filter(|col| *col < MAX_COLS)?,
        })
    };
    let first = cell(area.0)?;
    intersection((first, first), place)?;
    Some((first, cell(area.1)?))
}

/// Adds `areas` to the rule at `range` of `tail`, which covers `whole`.
fn joined(
    tail: &mut String,
    range: Range<usize>,
    whole: &[Rect],
    areas: Vec<Rect>,
    shift: &Shift<'_>,
) {
    let mut all = whole.to_vec();
    all.extend(
        areas
            .into_iter()
            .filter(|area| !whole.iter().any(|other| inside(*area, *other))),
    );
    let all = coalesced(all);
    let (Some(before), Some(after)) = (origin(whole), origin(&all)) else {
        return;
    };
    let written = rebased(&tail[range.clone()], before, after, shift);
    let written = with_value(&written, "sqref", &write_areas(&all));
    tail.replace_range(range, &written);
}

/// The element called `name` of `tail` that does the same as `carried`, written from `base`, as
/// the range it has and the areas it covers.
fn same_rule(
    tail: &str,
    name: &str,
    carried: &str,
    base: CellPos,
    shift: &Shift<'_>,
) -> Option<(Range<usize>, Vec<Rect>)> {
    // References that leave the sheet all read alike, so a rule with one is like no other.
    let lost = |element: &str| element.contains("#REF!");
    if lost(carried) {
        return None;
    }
    let wanted = signature(carried);
    let shape = signature(&rewrite_formulas(carried, &|_| String::new()));
    elements(tail, name).into_iter().find_map(|range| {
        let element = &tail[range.clone()];
        // The formulas are only read where all else is alike.
        if signature(&rewrite_formulas(element, &|_| String::new())) != shape {
            return None;
        }
        let areas = parse_areas(value_of(element, "sqref")?);
        let there = rebased(element, origin(&areas)?, base, shift);
        (!lost(&there) && signature(&there) == wanted).then_some((range, areas))
    })
}

/// `areas` with the ones that are one above the other over the same columns, or side by side over
/// the same rows, made one.
pub(crate) fn coalesced(mut areas: Vec<Rect>) -> Vec<Rect> {
    let mut columns: Vec<Rect> = Vec::with_capacity(areas.len());
    areas.sort_by_key(|(first, last)| (first.col, last.col, first.row));
    for area in areas {
        match columns.last_mut() {
            Some(before)
                if before.0.col == area.0.col
                    && before.1.col == area.1.col
                    && area.0.row <= before.1.row + 1 =>
            {
                before.1.row = before.1.row.max(area.1.row);
            }
            _ => columns.push(area),
        }
    }
    let mut out: Vec<Rect> = Vec::with_capacity(columns.len());
    columns.sort_by_key(|(first, last)| (first.row, last.row, first.col));
    for area in columns {
        match out.last_mut() {
            Some(before)
                if before.0.row == area.0.row
                    && before.1.row == area.1.row
                    && area.0.col <= before.1.col + 1 =>
            {
                before.1.col = before.1.col.max(area.1.col);
            }
            _ => out.push(area),
        }
    }
    out
}

/// `text` without any attribute called `name`.
fn without_attribute(text: &str, name: &str) -> String {
    let opening = format!(" {name}=\"");
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(start) = rest.find(&opening) {
        let value = start + opening.len();
        let Some(end) = rest[value..].find('"') else {
            break;
        };
        out.push_str(&rest[..start]);
        rest = &rest[value + end + 1..];
    }
    out.push_str(rest);
    out
}

/// The XML around the cells of a sheet as a copy of the sheet starts with it: without what the
/// parts of the source that are not copied hold (drawings, notes, tables and printer settings),
/// without the identifier of the source and not selected.
pub(crate) fn copied_sheet(head: &str, tail: &str) -> (String, String) {
    let mut head = without_attribute(head, "xr:uid");
    head = without_attribute(&head, "codeName");
    head = head.replace(" tabSelected=\"1\"", "");
    let mut tail = without_attribute(tail, "xr:uid");
    // What names a relationship among the extensions goes with the part it names, and so do the
    // alternatives that hold a control.
    for (name, holds) in [("ext", " r:id="), ("mc:AlternateContent", " r:id=")] {
        for found in elements(&tail, name).into_iter().rev() {
            if tail[found.clone()].contains(holds) {
                tail.replace_range(found, "");
            }
        }
    }
    for name in [
        "drawing",
        "legacyDrawing",
        "legacyDrawingHF",
        "picture",
        "oleObjects",
        "controls",
        "tableParts",
        "customProperties",
    ] {
        for found in elements(&tail, name).into_iter().rev() {
            tail.replace_range(found, "");
        }
    }
    for found in elements(&tail, "pageSetup").into_iter().rev() {
        let element = &tail[found.clone()];
        if let Some(value) = value_of(element, "r:id") {
            let without = element.replace(&format!(" r:id=\"{value}\""), "");
            tail.replace_range(found, &without);
        }
    }
    (head, tail)
}

/// The relationships among `relationships`, the XML of a relationships part, that the hyperlinks
/// of a sheet name; `None` when it has none.
pub(crate) fn link_relationships(relationships: &str) -> Option<String> {
    let mut written = relationships.to_owned();
    let mut kept = false;
    for found in elements(relationships, "Relationship").into_iter().rev() {
        if value_of(&relationships[found.clone()], "Type")
            .is_some_and(|kind| kind.ends_with("/hyperlink"))
        {
            kept = true;
        } else {
            written.replace_range(found, "");
        }
    }
    kept.then_some(written)
}

fn next_priority(tail: &str) -> u32 {
    tail.split(" priority=\"")
        .skip(1)
        .filter_map(|rest| rest.split('"').next()?.parse::<u32>().ok())
        .max()
        .map_or(1, |highest| highest.saturating_add(1))
}

/// `element` with its rules numbered from `first`.
fn prioritized(element: &str, first: u32) -> String {
    let mut out = String::new();
    let mut next = first;
    for (index, piece) in element.split(" priority=\"").enumerate() {
        if index == 0 {
            out.push_str(piece);
            continue;
        }
        let _ = write!(out, " priority=\"{next}");
        out.push_str(&piece[piece.find('"').unwrap_or(piece.len())..]);
        next = next.saturating_add(1);
    }
    out
}

/// `tail` with `element`, a child of the worksheet called `name`, at its place in [`ORDER`].
fn insert_top(tail: &str, name: &str, element: &str) -> String {
    let rank = |wanted: &str| ORDER.iter().position(|known| *known == wanted);
    let own = rank(name);
    let mut at = 0;
    let mut place = tail.rfind("</worksheet>").unwrap_or(tail.len());
    while let Some(open) = tail[at..].find('<').map(|found| at + found) {
        let child = tail[open + 1..]
            .split(|c: char| c.is_whitespace() || c == '>' || c == '/')
            .next()
            .unwrap_or("");
        match rank(child) {
            Some(found) if Some(found) > own => {
                place = open;
                break;
            }
            Some(_) => at = element_end(tail, open, child),
            None => at = open + 1,
        }
    }
    format!("{}{element}{}", &tail[..place], &tail[place..])
}

/// `tail` with the drawing of the notes named by the relationship `id`.
pub(crate) fn with_notes_drawing(tail: &str, id: &str) -> String {
    insert_top(
        tail,
        "legacyDrawing",
        &format!("<legacyDrawing r:id=\"{id}\"/>"),
    )
}

/// `tail` with `children` inside its element `container`, which is made when it is not there.
fn append_in(tail: &str, container: &str, children: &str) -> String {
    if children.is_empty() {
        return tail.to_owned();
    }
    let close = format!("</{container}>");
    if let Some(at) = tail.find(&close) {
        return format!("{}{children}{}", &tail[..at], &tail[at..]);
    }
    let counted = if container == "hyperlinks" {
        ""
    } else {
        " count=\"0\""
    };
    insert_top(
        tail,
        container,
        &format!("<{container}{counted}>{children}</{container}>"),
    )
}

/// The parts of the `area` of a conditional format that stay when the cells of `hole` lose it.
/// As `LibreOffice` does, a hole over the whole width of the area that starts at its first row
/// and ends before its last takes that first row alone.
pub(crate) fn without_formatted(area: Rect, mut hole: Rect) -> Vec<Rect> {
    if hole.0.row == area.0.row
        && hole.1.row < area.1.row
        && hole.0.col <= area.0.col
        && hole.1.col >= area.1.col
    {
        hole.1.row = hole.0.row;
    }
    without_rect(area, hole)
}

/// `tail` without the cells of `hole` in the rules called `name`: a rule that keeps no cell is
/// dropped, and the formulas of one that keeps some are written from its new first cell.
fn remove_rules(tail: &str, name: &str, hole: Rect, shift: &Shift<'_>) -> String {
    let mut pieces = Vec::new();
    for range in elements(tail, name) {
        let element = &tail[range.clone()];
        let Some(held) = value_of(element, "sqref").map(parse_areas) else {
            continue;
        };
        let left: Vec<Rect> = held
            .iter()
            .flat_map(|area| {
                if name == "conditionalFormatting" {
                    without_formatted(*area, hole)
                } else {
                    without_rect(*area, hole)
                }
            })
            .collect();
        if left == held {
            continue;
        }
        let written = match (origin(&held), origin(&left)) {
            (Some(before), Some(after)) => with_value(
                &rebased(element, before, after, shift),
                "sqref",
                &write_areas(&left),
            ),
            _ => String::new(),
        };
        pieces.push((range, written));
    }
    replaced(tail, pieces)
}

/// `tail` without the hyperlinks of the cells of `hole`: one that reaches beyond it keeps the
/// cells that are outside.
fn without_links(tail: &str, hole: Rect) -> String {
    let pieces = elements(tail, "hyperlink")
        .into_iter()
        .filter_map(|range| {
            let element = &tail[range.clone()];
            let area = value_of(element, "ref").and_then(parse_area)?;
            intersection(area, hole)?;
            let written = without_rect(area, hole)
                .into_iter()
                .enumerate()
                .map(|(number, part)| {
                    let written = with_value(element, "ref", &write_area(part));
                    // The identifier of the element stays with the first of its pieces.
                    if number == 0 {
                        written
                    } else {
                        anonymous(&written)
                    }
                })
                .collect();
            Some((range, written))
        })
        .collect();
    replaced(tail, pieces)
}

/// `text` with each of the ranges of `pieces`, which come in order, replaced by its text.
fn replaced(text: &str, pieces: Vec<(Range<usize>, String)>) -> String {
    if pieces.is_empty() {
        return text.to_owned();
    }
    let mut out = String::with_capacity(text.len());
    let mut at = 0;
    for (range, piece) in pieces {
        out.push_str(&text[at..range.start]);
        out.push_str(&piece);
        at = range.end;
    }
    out.push_str(&text[at..]);
    out
}

/// `tail` without the containers that hold no element.
fn without_empty_containers(tail: &str) -> String {
    let mut out = tail.to_owned();
    for (container, child) in [
        ("mergeCells", "mergeCell"),
        ("dataValidations", "dataValidation"),
        ("hyperlinks", "hyperlink"),
    ] {
        for range in elements(&out, container).into_iter().rev() {
            if elements(&out[range.clone()], child).is_empty() {
                out.replace_range(range, "");
            }
        }
    }
    recount(&out)
}

/// `tail` without what the rectangle `cut` carries away: its merged cells and hyperlinks, and the
/// cells of it that conditional formats and validations cover.
pub(crate) fn remove(tail: &str, cut: Rect, shift: &Shift<'_>) -> String {
    let pieces = elements(tail, "mergeCell")
        .into_iter()
        .filter(|range| {
            value_of(&tail[range.clone()], "ref")
                .and_then(parse_area)
                .is_some_and(|area| intersection((area.0, area.0), cut).is_some())
        })
        .map(|range| (range, String::new()))
        .collect();
    let mut out = without_links(&replaced(tail, pieces), cut);
    out = remove_rules(&out, "conditionalFormatting", cut, shift);
    out = remove_rules(&out, "dataValidation", cut, &kept);
    without_empty_containers(&out)
}
