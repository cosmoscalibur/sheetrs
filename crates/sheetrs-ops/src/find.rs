//! Looking for a text in the cells that some references cover.

use std::collections::HashSet;

use sheetrs_core::{CellPos, CellView, LineVisibility, SheetView, Workbook};

use crate::matcher::Matcher;
use crate::reference::regions;
use crate::texts::{Reader, body, dialect};
use crate::{CellsRef, Error, Reference};
use sheetrs_formula::{Context, Dialect};

/// How much of a cell has to match.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Matching {
    /// The whole text of the cell.
    Whole,
    /// A part of the text of the cell.
    Contains,
}

/// How the text of a [`Search`] is read.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Syntax {
    /// The text as it is.
    Text,
    /// `*` stands for any characters, `?` for one, and `\` takes the next character as it is.
    Wildcards,
    /// A regular expression, in the syntax of the `regex` crate.
    Regex,
}

/// What a search looks at in a cell that holds a formula.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SearchIn {
    /// The text of the formula, from its `=`; a replacement keeps it a formula while its text
    /// starts with `=`. A number is looked at as its text.
    Formulas,
    /// The result a formula shows, and a replacement turns the formula into a constant.
    Values,
}

/// A search for a text.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Search {
    /// The text to look for.
    pub text: String,
    /// How the text is read.
    pub syntax: Syntax,
    /// How much of a cell has to match.
    pub matching: Matching,
    /// Whether upper and lower case differ.
    pub case_sensitive: bool,
    /// Whether the cells are visited row by row; `LibreOffice` visits them column by column.
    pub by_row: bool,
    /// What is looked at in a formula.
    pub look_in: SearchIn,
    /// Whether the rows that a filter hides are searched; `LibreOffice` leaves them out unless
    /// asked, and searches the rows hidden by hand.
    pub filtered_rows: bool,
}

impl Search {
    /// A search for `text` as the dialog of `LibreOffice` starts: a part of the cell, without
    /// case, over what the cells show, column by column.
    #[must_use]
    pub fn containing(text: impl Into<String>) -> Self {
        Self {
            text: text.into(),
            syntax: Syntax::Text,
            matching: Matching::Contains,
            case_sensitive: false,
            by_row: false,
            look_in: SearchIn::Values,
            filtered_rows: false,
        }
    }
}

/// Whether `search` skips the cells of `row` of `view`.
pub(crate) fn skips_row(view: &SheetView<'_>, row: u32, search: &Search) -> bool {
    !search.filtered_rows
        && view
            .row_attrs_at(row)
            .is_some_and(|attrs| attrs.visibility == LineVisibility::Filtered)
}

/// The text that a search looks at in a cell.
pub(crate) struct SearchedText {
    pub(crate) text: String,
    /// For the text of a formula read from its `=`, what the formula is written with before the
    /// text that follows the `=` (`of:=` in ODS, nothing in XLSX).
    pub(crate) prefix: Option<&'static str>,
}

/// Reads the text that a search in `look_in` looks at in `cell`, or `None` when it looks at
/// nothing there: the text of its formula from the `=` when it looks in formulas (a formula of
/// ODS with a prefix other than `of:=` as it is written), and otherwise the text of its edit line
/// (see [`sheetrs_formula::edit_text`]).
///
/// # Errors
///
/// [`Error::SharedFormula`] when a shared formula cannot be read.
pub(crate) fn read_text(
    workbook: &Workbook,
    reader: &mut Reader<'_>,
    view: &SheetView<'_>,
    (index, pos): (usize, CellPos),
    cell: &CellView<'_>,
    look_in: SearchIn,
) -> Result<Option<SearchedText>, Error> {
    if let (SearchIn::Formulas, Some(formula)) = (look_in, cell.formula) {
        let text = reader
            .text(view, pos, formula)
            .ok_or(Error::SharedFormula)?
            .0;
        let dialect = dialect(workbook);
        return Ok(Some(match body(dialect, &text) {
            Some(inner) => SearchedText {
                text: format!("={inner}"),
                prefix: Some(match dialect {
                    Dialect::OpenFormula => "of:=",
                    Dialect::Ooxml => "",
                }),
            },
            None => SearchedText { text, prefix: None },
        }));
    }
    Ok(sheetrs_formula::edit_text(
        workbook.number_format_of(index, pos),
        &cell.value,
        workbook.locale(),
    )
    .map(|text| SearchedText { text, prefix: None }))
}

/// The cells of `workbook` whose text matches `search`, one reference each, in the order of the
/// visit.
///
/// The text of a cell is the one that its edit line shows (see
/// [`sheetrs_formula::edit_text`]): a number is looked at as its text, the digits of its value and
/// not the ones its format writes, and a boolean, or a number in a boolean format, as the word of the
/// locale. An empty cell and an error
/// match nothing. A formula matches by the value it caches, which is out of date when the formula
/// is stale, or by its text from the `=` when [`Search::look_in`] is [`SearchIn::Formulas`].
///
/// The visit covers the references of `within`, each in the order it is given. Inside a rectangle
/// the visit goes column by column, each from the top, or row by row when [`Search::by_row`] is
/// set. A cell that a later reference covers again appears only where it was first found. The
/// rows that a filter hides are left out unless [`Search::filtered_rows`] is set. An empty text,
/// and a regular expression that does not compile, match no cell. A rectangle whose corners are
/// swapped covers the same cells as the rectangle in order, and a reference of no columns or no
/// rows covers none.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when a reference names a sheet that is not there, and, for a defined
/// name, [`Error::NoSuchName`] when it is not defined and [`Error::NotARange`] when it does not
/// point at a range; [`Error::SharedFormula`] when a shared formula that the search looks at cannot
/// be read.
pub fn find(
    workbook: &Workbook,
    within: &[Reference],
    search: &Search,
) -> Result<Vec<CellsRef>, Error> {
    let regions = regions(workbook, within)?;
    let Some(matcher) = Matcher::new(search) else {
        return Ok(Vec::new());
    };
    let names: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let sheet_names: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    // One region visits each cell once; only several can cover a cell again.
    let several = regions.len() > 1;
    let mut seen: HashSet<(String, CellPos)> = HashSet::new();
    let mut found: Vec<CellsRef> = Vec::new();
    for (sheet, first, last) in regions {
        let index = workbook
            .find_sheet_position(&sheet)
            .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?;
        let view = workbook
            .sheets()
            .nth(index)
            .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?;
        let mut reader = Reader::new(
            dialect(workbook),
            Context {
                names: &names,
                sheets: Some(&sheet_names),
            },
        );
        let mut hits: Vec<CellPos> = Vec::new();
        for (pos, cell) in view.cells_in(first, last) {
            if skips_row(&view, pos.row, search) {
                continue;
            }
            let text = read_text(
                workbook,
                &mut reader,
                &view,
                (index, pos),
                &cell,
                search.look_in,
            )?;
            if text.is_some_and(|searched| matcher.is_match(&searched.text)) {
                hits.push(pos);
            }
        }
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
