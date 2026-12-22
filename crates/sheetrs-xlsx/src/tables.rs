//! The table parts of a sheet, which give the names that formulas read their columns by.

use std::io::BufRead;

use quick_xml::Reader;
use quick_xml::events::Event;
use sheetrs_core::{MAX_COLS, MAX_ROWS, Table};

use crate::Error;
use crate::lexical;
use crate::xml::attribute;

/// The table that `source` describes; `None` when it has no name or no range that holds it.
pub(crate) fn parse_table<R: BufRead>(source: R, part: &str) -> Result<Option<Table>, Error> {
    let mut reader = Reader::from_reader(source);
    let mut buf = Vec::new();
    let mut table = None;
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Start(element) | Event::Empty(element) => match element.local_name().as_ref() {
                "table" => {
                    let name = match attribute(&element, "displayName", part)? {
                        Some(name) => Some(name),
                        None => attribute(&element, "name", part)?,
                    };
                    let area = attribute(&element, "ref", part)?
                        .and_then(|area| lexical::area(&area))
                        .map(|area| area.corners(MAX_ROWS, MAX_COLS));
                    let (Some(name), Some(area)) = (name, area) else {
                        return Ok(None);
                    };
                    let count = |key: &str, written: u32| -> Result<bool, Error> {
                        Ok(attribute(&element, key, part)?
                            .and_then(|count| count.parse::<u32>().ok())
                            .unwrap_or(written)
                            > 0)
                    };
                    let header = count("headerRowCount", 1)?;
                    let totals = count("totalsRowCount", 0)?;
                    // A range with no room for the rows that the part declares is no table.
                    if area.1.row - area.0.row + 1 < u32::from(header) + u32::from(totals) {
                        return Ok(None);
                    }
                    table = Some(Table {
                        name,
                        area,
                        header,
                        totals,
                        columns: Vec::new(),
                    });
                }
                "tableColumn" => {
                    if let Some(table) = &mut table {
                        let name = attribute(&element, "name", part)?.unwrap_or_default();
                        table.columns.push(name);
                    }
                }
                _ => {}
            },
            Event::Eof => return Ok(table),
            _ => {}
        }
    }
}
