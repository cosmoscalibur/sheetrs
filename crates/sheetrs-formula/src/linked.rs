//! What a reference to the cells of another document reads, from the values the file keeps.

use std::convert::Infallible;

use sheetrs_core::{CachedValue, ErrorKind, ExternalCache, Value, Workbook};

use crate::ast::{Area, Expr, Kind, Reference};
use crate::eval::{Array, Operand};
use crate::leaves::{map_leaves, visit};
use crate::print::{Dialect, print};
use crate::rename::map_sheets;

/// The most values that a range of another document is read with.
const MAX_VALUES: u64 = 1 << 20;

/// The value of the cells `area` of the sheet `sheet` of a document whose cache is `cache`; a
/// workbook without a cache for the number has no such document. A sheet that the cache lacks is
/// `Err:540` for a cell and `#REF!` for a range.
pub(crate) fn linked(cache: Option<&ExternalCache>, sheet: &str, area: Area) -> Operand {
    let Some(cache) = cache else {
        return Operand::Scalar(Value::Error(ErrorKind::Name));
    };
    let Some(cells) = cache
        .sheets
        .iter()
        .find(|(name, _)| sheetrs_core::is_same_name(name, sheet))
        .map(|(_, cells)| cells)
    else {
        return Operand::Scalar(Value::Error(match area {
            Area::Cell(_) => ErrorKind::Other("Err:540".into()),
            _ => ErrorKind::Ref,
        }));
    };
    // The last cell that the file holds, where whole rows and columns end.
    let end = || {
        cells
            .keys()
            .fold((0, 0), |end, pos| (end.0.max(pos.row), end.1.max(pos.col)))
    };
    let ordered = |one: u32, other: u32| (one.min(other), one.max(other));
    let (mut rows, mut columns) = match area {
        Area::Cell(cell) => (
            (cell.row.index, cell.row.index),
            (cell.col.index, cell.col.index),
        ),
        Area::Range(first, last) => (
            ordered(first.row.index, last.row.index),
            ordered(first.col.index, last.col.index),
        ),
        Area::Columns(first, last) => ((0, end().0), ordered(first.index, last.index)),
        Area::Rows(first, last) => (ordered(first.index, last.index), (0, end().1)),
    };
    // A range too large to hold ends where the cells of the file do.
    let size = u64::from(rows.1 - rows.0 + 1) * u64::from(columns.1 - columns.0 + 1);
    if size > MAX_VALUES {
        let end = end();
        rows.1 = rows.1.min(end.0).max(rows.0);
        columns.1 = columns.1.min(end.1).max(columns.0);
    }
    if u64::from(rows.1 - rows.0 + 1) * u64::from(columns.1 - columns.0 + 1) > MAX_VALUES {
        return Operand::Scalar(Value::Error(ErrorKind::Other("Err:502".into())));
    }
    let value = |row, col| match cells.get(&sheetrs_core::CellPos { row, col }) {
        Some(CachedValue::Number(number)) => Value::Number(*number),
        Some(CachedValue::Text(text)) => Value::Text(text.as_str().into()),
        None => Value::Empty,
    };
    // A single cell is a reference too: functions ignore its text and its emptiness.
    let mut values = Vec::new();
    for row in rows.0..=rows.1 {
        values.extend((columns.0..=columns.1).map(|col| value(row, col)));
    }
    Operand::Array(Array {
        columns: (columns.1 - columns.0 + 1) as usize,
        values,
    })
}

/// The number of the document and the sheet that `named` refers to, the sheet of a reference of
/// XLSX (`[1]Data`) or of ODS (`'file:///a.ods'#Data`).
pub(crate) fn link_of<'a>(workbook: &Workbook, named: &'a str) -> Option<(usize, &'a str)> {
    sheetrs_core::external_sheet(named).or_else(|| {
        let (address, sheet) = sheetrs_core::linked_sheet(named)?;
        Some((workbook.external_number_of(address)?, sheet))
    })
}

/// Whether `named` is the sheet of a reference to another document, in either grammar.
pub(crate) fn is_linked(named: &str) -> bool {
    sheetrs_core::external_sheet(named).is_some() || sheetrs_core::linked_sheet(named).is_some()
}

/// `expression` with each reference to another document by number written by its address, as
/// ODS writes it; the ones without a document stay.
#[must_use]
pub fn address_links(workbook: &Workbook, expression: &Expr) -> Expr {
    map_sheets(expression, &mut |name| {
        let address = sheetrs_core::external_sheet(name).and_then(|(number, sheet)| {
            let place = workbook.external_link_numbered(number)?;
            let target = &workbook.external_links().get(place)?.target;
            Some(sheetrs_core::linked_sheet_name(target, sheet))
        });
        address.unwrap_or_else(|| name.to_owned())
    })
}

/// `expression` with each reference to a sheet that is neither one of `sheets` nor one of another
/// document written by its address replaced by the name that the office leaves of its text.
#[must_use]
pub fn unread_missing_sheets(expression: &Expr, sheets: &[&str]) -> Expr {
    let missing = |name: &str| {
        sheetrs_core::linked_sheet(name).is_none()
            && !sheets
                .iter()
                .any(|sheet| sheetrs_core::is_same_name(sheet, name))
    };
    let replaced = map_leaves(expression, &mut |leaf| {
        let unread = match leaf {
            Kind::Reference(Reference {
                sheets: Some(named),
                ..
            }) => missing(&named.first) || named.last.as_deref().is_some_and(missing),
            _ => false,
        };
        Ok::<_, Infallible>(unread.then(|| {
            let written = Expr {
                before: String::new(),
                kind: leaf.clone(),
            };
            Kind::Name {
                text: print(&written, Dialect::Ooxml).to_lowercase(),
                defined: false,
            }
        }))
    });
    replaced.unwrap_or_else(|never| match never {})
}

/// Whether a reference of `expression` reads another document by its address.
#[must_use]
pub fn reads_link(expression: &Expr) -> bool {
    let mut found = false;
    visit(expression, &mut |kind| {
        if let Kind::Reference(Reference {
            sheets: Some(named),
            ..
        }) = kind
        {
            found |= sheetrs_core::linked_sheet(&named.first).is_some();
        }
    });
    found
}
