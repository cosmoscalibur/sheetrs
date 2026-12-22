//! What the XML around the cells of an XLSX sheet ties to a rectangle of cells, and that travels
//! with them when they are copied or cut: the merged cells, the conditional formats, the data
//! validations and the hyperlinks.

use std::fmt::Write as _;
use std::ops::Range;

use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS};

use crate::frame::{attribute, element_end, parse_cell, recount, with_attribute, write_cell};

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

/// A conditional format or a data validation, with the areas of the rectangle that it covers and
/// the first cell of its areas, from which its relative references are written.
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

fn intersection(a: Rect, b: Rect) -> Option<Rect> {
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
fn without_rect(area: Rect, hole: Rect) -> Vec<Rect> {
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

/// The element of the relationship called `id` among `relationships`.
fn relationship(relationships: &str, id: &str) -> Option<String> {
    elements(relationships, "Relationship")
        .into_iter()
        .map(|range| &relationships[range])
        .find(|element| value_of(element, "Id") == Some(id))
        .map(str::to_owned)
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

impl FrameCells {
    /// What the rectangle `taken` of the sheet whose XML after the cells is `tail` carries, with
    /// the relationships that the part of the sheet has, as the XML `relationships`.
    pub(crate) fn capture(tail: &str, relationships: &str, taken: Rect) -> Self {
        let merges = elements(tail, "mergeCell")
            .into_iter()
            .filter_map(|range| parse_area(value_of(&tail[range], "ref")?))
            .filter(|area| inside(*area, taken))
            .collect();
        let rules = |name: &str| {
            elements(tail, name)
                .into_iter()
                .filter_map(|range| {
                    let element = &tail[range];
                    let whole = parse_areas(value_of(element, "sqref")?);
                    let base = whole.first()?.0;
                    let areas: Vec<Rect> = whole
                        .iter()
                        .filter_map(|area| intersection(*area, taken))
                        .collect();
                    (!areas.is_empty()).then(|| Rule {
                        element: element.to_owned(),
                        areas,
                        base,
                    })
                })
                .collect()
        };
        let links = elements(tail, "hyperlink")
            .into_iter()
            .filter_map(|range| {
                let element = &tail[range];
                let area = parse_area(value_of(element, "ref")?)?;
                inside(area, taken).then(|| Link {
                    element: element.to_owned(),
                    area,
                    relationship: value_of(element, "r:id")
                        .and_then(|id| relationship(relationships, id)),
                })
            })
            .collect();
        Self {
            merges,
            formats: rules("conditionalFormatting"),
            validations: rules("dataValidation"),
            links,
        }
    }

    /// Writes the formulas that the conditional formats hold again with `rewrite`.
    pub(crate) fn rewrite_formats(&mut self, rewrite: &dyn Fn(&str) -> String) {
        for rule in &mut self.formats {
            rule.element = crate::frame::rewrite_formulas(&rule.element, rewrite);
        }
    }

    /// Names in the XML `relationships` of the part of another sheet the relationships of the
    /// hyperlinks, adding them to it; gives the XML to write when any was added.
    pub(crate) fn relate(&mut self, relationships: &str) -> Option<String> {
        let mut out = relationships.to_owned();
        for link in &mut self.links {
            let Some(element) = &link.relationship else {
                continue;
            };
            let mut number = 1_u32;
            while relationship(&out, &format!("rId{number}")).is_some() {
                number += 1;
            }
            let id = format!("rId{number}");
            let added = with_value(element, "Id", &id);
            let at = out.rfind("</Relationships>").unwrap_or(out.len());
            out.insert_str(at, &added);
            link.element = with_value(&link.element, "r:id", &id);
        }
        (out != relationships).then_some(out)
    }

    /// The XML after the cells of the sheet that is pasted into, with the elements of the
    /// rectangle taken from `from` placed in each rectangle of `places`: the validations that the
    /// places had give way to the ones carried, and the conditional formats and the merged cells
    /// they had stay. A merged area that would overlap another one is left out. A rule that the
    /// sheet lacks is added, with its formulas written again by `shift`, which is given the rows
    /// and columns from the first cell of the rule to its new one. A hyperlink that names a
    /// relationship which its part lacks is left out.
    pub(crate) fn place(
        &self,
        tail: &str,
        from: CellPos,
        places: &[Rect],
        shift: &dyn Fn(&str, i64, i64) -> String,
    ) -> String {
        let mut out = tail.to_owned();
        for place in places {
            out = remove_validations(&out, *place);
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
        let mut taken: Vec<Rect> = elements(&out, "mergeCell")
            .into_iter()
            .filter_map(|range| parse_area(value_of(&out[range], "ref")?))
            .collect();
        let mut merges = String::new();
        let mut links = String::new();
        for place in places {
            for merge in &self.merges {
                if let Some(area) = moved(*merge, *place)
                    && taken
                        .iter()
                        .all(|other| intersection(*other, area).is_none())
                {
                    taken.push(area);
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
        out = append_in(&out, "mergeCells", &merges);
        out = append_in(&out, "hyperlinks", &links);
        for (rules, container, name) in [
            (&self.formats, None, "conditionalFormatting"),
            (&self.validations, Some("dataValidations"), "dataValidation"),
        ] {
            for rule in rules {
                let areas: Vec<Rect> = places
                    .iter()
                    .flat_map(|place| rule.areas.iter().filter_map(|area| moved(*area, *place)))
                    .collect();
                let Some(first) = areas.first() else {
                    continue;
                };
                let same = signature(&rule.element);
                let found = elements(&out, name)
                    .into_iter()
                    .find(|range| signature(&out[range.clone()]) == same);
                if let Some(range) = found {
                    let element = &out[range.clone()];
                    let mut held = parse_areas(value_of(element, "sqref").unwrap_or(""));
                    for area in areas {
                        if !held.iter().any(|other| inside(area, *other)) {
                            held.push(area);
                        }
                    }
                    let written = with_value(element, "sqref", &write_areas(&coalesced(held)));
                    out.replace_range(range, &written);
                    continue;
                }
                let rows = i64::from(first.0.row) - i64::from(rule.base.row);
                let columns = i64::from(first.0.col) - i64::from(rule.base.col);
                let element = with_value(&rule.element, "sqref", &write_areas(&coalesced(areas)));
                let element = if container.is_none() {
                    let element = prioritized(&element, next_priority(&out));
                    crate::frame::rewrite_formulas(&element, &|formula| {
                        shift(formula, rows, columns)
                    })
                } else {
                    element
                };
                out = match container {
                    Some(container) => append_in(&out, container, &element),
                    None => insert_top(&out, name, &element),
                };
            }
        }
        recount(&out)
    }
}

/// `areas` with the ones that are one above the other, over the same columns, made one.
fn coalesced(mut areas: Vec<Rect>) -> Vec<Rect> {
    let mut out: Vec<Rect> = Vec::with_capacity(areas.len());
    areas.sort_by_key(|(first, last)| (first.col, last.col, first.row));
    for area in areas {
        match out.last_mut() {
            Some(before)
                if before.0.col == area.0.col
                    && before.1.col == area.1.col
                    && area.0.row <= before.1.row + 1 =>
            {
                before.1.row = before.1.row.max(area.1.row);
            }
            _ => out.push(area),
        }
    }
    out.sort_by_key(|(first, _)| (first.row, first.col));
    out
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

/// `tail` without the parts of the elements called `name` that `hole` covers, in the attribute
/// `areas`: an element that keeps no area is dropped.
fn remove_areas(tail: &str, name: &str, areas: &str, hole: Rect) -> String {
    let mut out = tail.to_owned();
    for range in elements(tail, name).into_iter().rev() {
        let element = &tail[range.clone()];
        let Some(value) = value_of(element, areas) else {
            continue;
        };
        let held = parse_areas(value);
        let kept: Vec<Rect> = held
            .iter()
            .flat_map(|area| without_rect(*area, hole))
            .collect();
        if kept == held {
            continue;
        }
        if kept.is_empty() {
            out.replace_range(range, "");
        } else {
            out.replace_range(range, &with_value(element, areas, &write_areas(&kept)));
        }
    }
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

fn remove_validations(tail: &str, hole: Rect) -> String {
    without_empty_containers(&remove_areas(tail, "dataValidation", "sqref", hole))
}

/// `tail` without what the rectangle `cut` carries away: its merged cells and hyperlinks, and the
/// cells of it that conditional formats and validations cover.
pub(crate) fn remove(tail: &str, cut: Rect) -> String {
    let mut out = tail.to_owned();
    for name in ["mergeCell", "hyperlink"] {
        for range in elements(&out, name).into_iter().rev() {
            let area = value_of(&out[range.clone()], "ref").and_then(parse_area);
            if area.is_some_and(|area| inside(area, cut)) {
                out.replace_range(range, "");
            }
        }
    }
    for name in ["conditionalFormatting", "dataValidation"] {
        out = remove_areas(&out, name, "sqref", cut);
    }
    without_empty_containers(&out)
}

/// The rectangle `taken` grown to hold whole every merged area of `tail` that it reaches.
pub(crate) fn grown(tail: &str, mut taken: Rect) -> Rect {
    let merges: Vec<Rect> = elements(tail, "mergeCell")
        .into_iter()
        .filter_map(|range| parse_area(value_of(&tail[range], "ref")?))
        .collect();
    loop {
        let before = taken;
        for merge in &merges {
            if intersection(*merge, taken).is_some() {
                taken.0.row = taken.0.row.min(merge.0.row);
                taken.0.col = taken.0.col.min(merge.0.col);
                taken.1.row = taken.1.row.max(merge.1.row);
                taken.1.col = taken.1.col.max(merge.1.col);
            }
        }
        if taken == before {
            return taken;
        }
    }
}
