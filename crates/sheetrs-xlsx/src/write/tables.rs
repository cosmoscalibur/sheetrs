//! The table parts of a package that is built from the model, with the relationships of their sheets.

use std::collections::HashSet;
use std::fmt::Write as _;
use std::io::{Seek, Write};

use sheetrs_core::{SheetView, Table, Workbook};
use zip::write::{SimpleFileOptions, ZipWriter};

use super::{RELATIONSHIPS_NAMESPACE, address, part};
use crate::Error;
use crate::validation::push_attribute;

const CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";

/// The tables of `sheet` that have a row of data, the ones that `LibreOffice` writes a part for.
fn written(sheet: SheetView<'_>) -> impl Iterator<Item = &Table> {
    sheet.named_tables().iter().filter(|table| {
        let (first, last) = table.area;
        last.row - first.row >= u32::from(table.header) + u32::from(table.totals)
    })
}

/// The `<tableParts>` of `sheet`, whose relationships are numbered from 1.
pub(super) fn references(sheet: SheetView<'_>) -> String {
    let count = written(sheet).count();
    if count == 0 {
        return String::new();
    }
    let mut out = format!(r#"<tableParts xmlns:r="{RELATIONSHIPS_NAMESPACE}" count="{count}">"#);
    for number in 1..=count {
        let _ = write!(out, r#"<tablePart r:id="rId{number}"/>"#);
    }
    out.push_str("</tableParts>");
    out
}

/// The overrides of the content types of the table parts of `workbook`.
pub(super) fn content_types(workbook: &Workbook) -> String {
    let count: usize = workbook.sheets().map(|sheet| written(sheet).count()).sum();
    let mut out = String::new();
    for number in 1..=count {
        let _ = write!(
            out,
            r#"<Override PartName="/xl/tables/table{number}.xml" ContentType="{CONTENT_TYPE}"/>"#
        );
    }
    out
}

/// Writes the table parts of `workbook`, numbered through the sheets, and the relationships of
/// each sheet that has some.
pub(super) fn write_parts<W: Write + Seek>(
    archive: &mut ZipWriter<W>,
    options: SimpleFileOptions,
    workbook: &Workbook,
) -> Result<(), Error> {
    let mut number = 0;
    for (index, sheet) in workbook.sheets().enumerate() {
        if written(sheet).next().is_none() {
            continue;
        }
        let mut relationships = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        );
        for (place, table) in written(sheet).enumerate() {
            number += 1;
            let _ = write!(
                relationships,
                r#"<Relationship Id="rId{}" Type="{RELATIONSHIPS_NAMESPACE}/table" Target="../tables/table{number}.xml"/>"#,
                place + 1
            );
            part(
                archive,
                options,
                &format!("xl/tables/table{number}.xml"),
                &table_part(table, number),
            )?;
        }
        relationships.push_str("</Relationships>");
        part(
            archive,
            options,
            &format!("xl/worksheets/_rels/sheet{}.xml.rels", index + 1),
            &relationships,
        )?;
    }
    Ok(())
}

/// The part of `table`. Each column of its range has a name of its own, as the format
/// asks: one without a name, or with that of another, is named by its place.
fn table_part(table: &Table, number: usize) -> String {
    let (first, last) = table.area;
    let mut out = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="{number}""#
    );
    push_attribute(&mut out, "name", &table.name);
    push_attribute(&mut out, "displayName", &table.name);
    let _ = write!(out, r#" ref="{}:{}""#, address(first), address(last));
    if !table.header {
        out.push_str(r#" headerRowCount="0""#);
    }
    if table.totals {
        out.push_str(r#" totalsRowCount="1""#);
    }
    let width = last.col - first.col + 1;
    let _ = write!(out, r#"><tableColumns count="{width}">"#);
    let names: Vec<&str> = (0..width)
        .map(|place| {
            usize::try_from(place)
                .ok()
                .and_then(|place| table.columns.get(place))
                .map_or("", String::as_str)
        })
        .collect();
    // The names that the columns have are theirs before any other is made.
    let mut taken: HashSet<String> = names.iter().map(|name| name.to_lowercase()).collect();
    let mut kept = HashSet::new();
    for (place, own) in (0..).zip(names) {
        let name = if !own.is_empty() && kept.insert(own.to_lowercase()) {
            own.to_owned()
        } else {
            let mut suffix = place + 1;
            loop {
                let made = format!("Column{suffix}");
                if taken.insert(made.to_lowercase()) {
                    break made;
                }
                suffix += 1;
            }
        };
        let _ = write!(out, r#"<tableColumn id="{}""#, place + 1);
        push_attribute(&mut out, "name", &name);
        out.push_str("/>");
    }
    out.push_str("</tableColumns></table>");
    out
}
