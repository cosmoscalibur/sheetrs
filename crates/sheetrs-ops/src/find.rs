//! Looking for a text in the cells that a reference or a selection covers.

use std::collections::HashSet;

use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS, ValueRef, Workbook};

use crate::{CellsRef, Error, Reference};

/// Where the searched text comes from, which tells the planner whether the cells it finds can be
/// known before the operations that come earlier in a plan.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Needle {
    /// The text is fixed, so the cells it finds exist in the workbook as it opens.
    Constant,
    /// The text depends on what earlier operations leave in the workbook.
    Computed,
}

/// How much of a cell has to match.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Matching {
    /// The whole text of the cell.
    Whole,
    /// A part of the text of the cell.
    Contains,
}

/// A search for a text.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Search {
    /// The text to look for.
    pub text: String,
    /// How much of a cell has to match.
    pub matching: Matching,
    /// Whether upper and lower case differ.
    pub case_sensitive: bool,
    /// Whether the cells are visited row by row; `LibreOffice` visits them column by column.
    pub by_row: bool,
    /// Where the text comes from; the planner reads it, [`find`] does not.
    pub needle: Needle,
}

/// The cells of `workbook` whose text matches `search`, one reference each, in the order of the
/// visit.
///
/// The visit covers `scope` when there is one, each selection in the order it is given, and the
/// cells that `target` covers otherwise. Inside a rectangle the visit goes column by column, each
/// from the top, or row by row when [`Search::by_row`] is set. A cell that a later selection
/// covers again appears only where it was first found. Only cells whose value is a text match; a
/// formula matches by the text it caches, which is out of date when the formula is stale. An empty
/// text matches no cell. A rectangle whose corners are swapped covers the same cells as the
/// rectangle in order, and a reference of no columns or no rows covers none.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when a reference names a sheet that is not there, and
/// [`Error::UnsupportedReference`] for a defined name.
pub fn find(
    workbook: &Workbook,
    target: &Reference,
    search: &Search,
    scope: Option<&[Reference]>,
) -> Result<Vec<CellsRef>, Error> {
    let regions = match scope {
        Some(selection) => selection
            .iter()
            .map(rectangle)
            .collect::<Result<Vec<_>, _>>()?,
        None => vec![rectangle(target)?],
    };
    if search.text.is_empty() {
        return Ok(Vec::new());
    }
    // One region visits each cell once; only several can cover a cell again.
    let several = regions.len() > 1;
    let mut seen: HashSet<(String, CellPos)> = HashSet::new();
    let wanted = if search.case_sensitive {
        search.text.clone()
    } else {
        search.text.to_lowercase()
    };
    let mut found: Vec<CellsRef> = Vec::new();
    for region in regions {
        let Some((sheet, first, last)) = region else {
            continue;
        };
        let view = workbook
            .sheet(&sheet)
            .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?;
        let mut hits: Vec<CellPos> = view
            .cells_in(first, last)
            .filter(|(_, cell)| match cell.value {
                ValueRef::Text(text) => matches(text, &wanted, search),
                _ => false,
            })
            .map(|(pos, _)| pos)
            .collect();
        if search.by_row {
            hits.sort_unstable();
        }
        for pos in hits {
            let cell = CellsRef {
                sheet: sheet.clone(),
                first: pos,
                last: pos,
            };
            if !several || seen.insert((cell.sheet.clone(), pos)) {
                found.push(cell);
            }
        }
    }
    Ok(found)
}

/// Whether `text` matches the lowered or exact `wanted` text.
fn matches(text: &str, wanted: &str, search: &Search) -> bool {
    let lowered;
    let text = if search.case_sensitive {
        text
    } else {
        lowered = text.to_lowercase();
        &lowered
    };
    match search.matching {
        Matching::Whole => text == wanted,
        Matching::Contains => text.contains(wanted),
    }
}

/// The sheet and the corners, in order, of the rectangle that `reference` covers; `None` when it
/// covers no cell.
fn rectangle(reference: &Reference) -> Result<Option<(String, CellPos, CellPos)>, Error> {
    let corners = |sheet: &str, first: CellPos, last: CellPos| {
        Some((
            sheet.to_owned(),
            CellPos {
                row: first.row.min(last.row),
                col: first.col.min(last.col),
            },
            CellPos {
                row: first.row.max(last.row),
                col: first.col.max(last.col),
            },
        ))
    };
    match reference {
        Reference::Sheet(sheet) => Ok(corners(
            &sheet.sheet,
            CellPos { row: 0, col: 0 },
            CellPos {
                row: MAX_ROWS - 1,
                col: MAX_COLS - 1,
            },
        )),
        Reference::Columns(columns) if columns.count > 0 => Ok(corners(
            &columns.sheet,
            CellPos {
                row: 0,
                col: columns.first,
            },
            CellPos {
                row: MAX_ROWS - 1,
                col: columns
                    .first
                    .saturating_add(columns.count - 1)
                    .min(MAX_COLS - 1),
            },
        )),
        Reference::Rows(rows) if rows.count > 0 => Ok(corners(
            &rows.sheet,
            CellPos {
                row: rows.first,
                col: 0,
            },
            CellPos {
                row: rows.first.saturating_add(rows.count - 1).min(MAX_ROWS - 1),
                col: MAX_COLS - 1,
            },
        )),
        Reference::Columns(_) | Reference::Rows(_) => Ok(None),
        Reference::Cells(cells) => Ok(corners(&cells.sheet, cells.first, cells.last)),
        Reference::Name(_) => Err(Error::UnsupportedReference),
    }
}
