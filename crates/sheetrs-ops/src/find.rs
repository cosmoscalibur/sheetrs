//! Looking for a text in the cells that some references cover.

use std::collections::HashSet;

use sheetrs_core::{CellPos, ValueRef, Workbook};

use crate::reference::regions;
use crate::{CellsRef, Error, Reference};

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
}

/// The cells of `workbook` whose text matches `search`, one reference each, in the order of the
/// visit.
///
/// The visit covers the references of `within`, each in the order it is given. Inside a rectangle the visit goes column by column, each
/// from the top, or row by row when [`Search::by_row`] is set. A cell that a later reference
/// covers again appears only where it was first found. Only cells whose value is a text match; a
/// formula matches by the text it caches, which is out of date when the formula is stale. An empty
/// text matches no cell. A rectangle whose corners are swapped covers the same cells as the
/// rectangle in order, and a reference of no columns or no rows covers none.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when a reference names a sheet that is not there, and, for a defined
/// name, [`Error::NoSuchName`] when it is not defined and [`Error::NotARange`] when it does not
/// point at a range.
pub fn find(
    workbook: &Workbook,
    within: &[Reference],
    search: &Search,
) -> Result<Vec<CellsRef>, Error> {
    if search.text.is_empty() {
        // The sheets are still checked, as a search that looks at them is.
        regions(workbook, within)?;
        return Ok(Vec::new());
    }
    let wanted = if search.case_sensitive {
        search.text.clone()
    } else {
        search.text.to_lowercase()
    };
    visit(workbook, within, search.by_row, |value| match value {
        ValueRef::Text(text) => matches(text, &wanted, search),
        _ => false,
    })
}

/// The cells of `workbook` whose value is the number `number`, one reference each, in the order of
/// the visit of [`find`] (column by column). Only a cell whose value is a number matches: a text
/// that reads as the number does not, and a formula matches by the number it caches. The number
/// matches when it has the same bits, so `-0.0` is not `0.0`.
///
/// # Errors
///
/// The errors of [`find`].
pub fn find_number(
    workbook: &Workbook,
    within: &[Reference],
    number: f64,
) -> Result<Vec<CellsRef>, Error> {
    visit(
        workbook,
        within,
        false,
        |value| matches!(value, ValueRef::Number(found) if found.to_bits() == number.to_bits()),
    )
}

/// The cells that `within` covers whose value `wanted` accepts, in the order of the visit.
fn visit(
    workbook: &Workbook,
    within: &[Reference],
    by_row: bool,
    wanted: impl Fn(&ValueRef<'_>) -> bool,
) -> Result<Vec<CellsRef>, Error> {
    let regions = regions(workbook, within)?;
    // One region visits each cell once; only several can cover a cell again.
    let several = regions.len() > 1;
    let mut seen: HashSet<(String, CellPos)> = HashSet::new();
    let mut found: Vec<CellsRef> = Vec::new();
    for (sheet, first, last) in regions {
        let view = workbook
            .sheet(&sheet)
            .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?;
        let mut hits: Vec<CellPos> = view
            .cells_in(first, last)
            .filter(|(_, cell)| wanted(&cell.value))
            .map(|(pos, _)| pos)
            .collect();
        if by_row {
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
