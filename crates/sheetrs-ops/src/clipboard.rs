//! The clipboard: copying or cutting the cells of a reference and pasting them somewhere else.
//!
//! Copying keeps what the cells hold: values, formulas, styles, formatted texts and array
//! formulas. Cutting keeps the same and empties the cells at once; the formulas that read them
//! follow them when they are pasted. A paste writes what the clipboard holds over the cells it
//! covers, the empty ones included, and keeps the clipboard.

use sheetrs_core::{
    Block, Cell, CellPos, Formula, MAX_COLS, MAX_ROWS, NamedExpression, SheetView, StyleRun, Value,
    Workbook,
};
use sheetrs_formula::{
    Context, Dialect, Relocation, parse, parse_name, print, relocate, shift as shift_formula,
};

use crate::reference::rectangle;
use crate::texts::{Reader, body, dialect, text_of, unshare};
use crate::{Error, Reference, arrays};

/// What the clipboard holds: the cells that `Copy` or `Cut` took, until the next of them.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Clipboard {
    held: Option<Held>,
}

impl Clipboard {
    /// An empty clipboard.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Whether `Copy` or `Cut` has put something on the clipboard.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.held.is_none()
    }
}

/// The cells taken, where they were, and whether they were cut and not yet pasted.
#[derive(Debug, Clone, PartialEq)]
struct Held {
    sheet: String,
    first: CellPos,
    last: CellPos,
    block: Block,
    /// The cells were emptied and the formulas that read them still wait to follow them.
    cut: bool,
}

/// The index of the sheet called `name`.
fn index_of(workbook: &Workbook, name: &str) -> Result<usize, Error> {
    workbook
        .sheets()
        .position(|view| view.name() == name)
        .ok_or_else(|| Error::NoSuchSheet(name.to_owned()))
}

/// What the rectangle of `view` holds, with every formula written as the text of its cell.
fn take_block(
    view: &SheetView<'_>,
    first: CellPos,
    last: CellPos,
    reader: &mut Reader<'_>,
) -> Result<Block, Error> {
    let arrays = arrays::inside(view, first, last)?;
    let mut cells = Vec::new();
    for (pos, cell) in view.cells_in(first, last) {
        let formula = match cell.formula {
            None => None,
            Some(formula) => {
                let (text, _) = reader
                    .text(view, pos, formula)
                    .ok_or(Error::SharedFormula)?;
                Some(Formula::Text(text))
            }
        };
        let value = cell.to_cell().value;
        if formula.is_none() && value == Value::Empty {
            continue;
        }
        cells.push((
            pos,
            Cell {
                value,
                formula,
                stale: cell.stale,
            },
        ));
    }
    Ok(Block {
        cells,
        styles: view.styles_in(first, last),
        rich: view
            .rich_in(first, last)
            .into_iter()
            .map(|(pos, plain, formatted)| (pos, plain.to_owned(), formatted.to_owned()))
            .collect(),
        arrays: arrays
            .into_iter()
            .map(|(a, b)| (a, b, view.dynamic_arrays().contains(&a)))
            .collect(),
    })
}

/// Takes the cells that `target` covers into `clipboard`; `None` when it covers no cell. The
/// index of the sheet comes with them.
fn take(
    workbook: &Workbook,
    clipboard: &mut Clipboard,
    target: &Reference,
    cut: bool,
) -> Result<Option<usize>, Error> {
    let Some((sheet, first, last)) = rectangle(target)? else {
        return Ok(None);
    };
    let index = index_of(workbook, &sheet)?;
    let view = workbook
        .sheets()
        .nth(index)
        .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?;
    let dialect = dialect(workbook);
    let names = name_texts(workbook);
    let name_refs: Vec<&str> = names.iter().map(String::as_str).collect();
    let mut reader = Reader::new(dialect, &name_refs);
    let block = take_block(&view, first, last, &mut reader)?;
    clipboard.held = Some(Held {
        sheet,
        first,
        last,
        block,
        cut,
    });
    Ok(Some(index))
}

fn name_texts(workbook: &Workbook) -> Vec<String> {
    workbook
        .names()
        .iter()
        .map(|name| name.name.clone())
        .collect()
}

/// Copies the cells that `target` covers to the clipboard; nothing in the workbook changes.
///
/// # Errors
///
/// [`Error::NoSuchSheet`], [`Error::UnsupportedReference`] for a defined name,
/// [`Error::ArrayFormula`] when the rectangle cuts an array formula and [`Error::SharedFormula`]
/// when a shared formula cannot be read. The clipboard keeps what it held.
pub(crate) fn copy(
    workbook: &Workbook,
    clipboard: &mut Clipboard,
    target: &Reference,
) -> Result<(), Error> {
    take(workbook, clipboard, target, false).map(|_| ())
}

/// Cuts the cells that `target` covers: they go to the clipboard and the cells are emptied, their
/// styles and formatted texts and the array formulas inside them with them. The formulas that read
/// them are calculated again and follow the cells when the cells are pasted.
///
/// # Errors
///
/// The same as [`copy`]. The workbook and the clipboard stay as they were.
pub(crate) fn cut(
    workbook: &mut Workbook,
    clipboard: &mut Clipboard,
    target: &Reference,
) -> Result<(), Error> {
    let mut taken = Clipboard::new();
    let Some(index) = take(workbook, &mut taken, target, true)? else {
        return Ok(());
    };
    let Some(Held { first, last, .. }) = taken.held.clone() else {
        return Ok(());
    };
    if workbook
        .sheets()
        .nth(index)
        .is_some_and(|view| view.has_shared_groups())
    {
        unshare(workbook, index)?;
    }
    workbook.write_block(index, first, last, &Block::default())?;
    workbook.mark_formulas_stale();
    *clipboard = taken;
    Ok(())
}

/// The formula text of a cell moved by `rows` and `columns`, the references that are not absolute
/// moving with it; a text that cannot be read stays as it is.
fn shifted_text(dialect: Dialect, names: &[&str], text: &str, rows: i64, columns: i64) -> String {
    body(dialect, text)
        .and_then(|source| parse(source, dialect, Context { names }).ok())
        .map_or_else(
            || text.to_owned(),
            |expression| text_of(dialect, &shift_formula(&expression, rows, columns)),
        )
}

/// The block at the place `rows` and `columns` away, whose formulas `rewrite` writes again.
fn moved_block(
    block: &Block,
    rows: i64,
    columns: i64,
    rewrite: &dyn Fn(&str) -> String,
) -> Result<Block, Error> {
    let shifted =
        |index: u32, by: i64| u32::try_from(i64::from(index) + by).map_err(|_| Error::OutOfRange);
    let to = |pos: CellPos| -> Result<CellPos, Error> {
        Ok(CellPos {
            row: shifted(pos.row, rows)?,
            col: shifted(pos.col, columns)?,
        })
    };
    let mut moved = Block::default();
    for (pos, cell) in &block.cells {
        let formula = match &cell.formula {
            Some(Formula::Text(text)) => Some(Formula::Text(rewrite(text))),
            other => other.clone(),
        };
        moved.cells.push((
            to(*pos)?,
            Cell {
                value: cell.value.clone(),
                formula,
                // The result of a formula that moved is not known until it is calculated again.
                stale: cell.stale || cell.formula.is_some(),
            },
        ));
    }
    for run in &block.styles {
        moved.styles.push(StyleRun {
            col: shifted(run.col, columns)?,
            first: shifted(run.first, rows)?,
            last: shifted(run.last, rows)?,
            style: run.style,
        });
    }
    for (pos, plain, formatted) in &block.rich {
        moved
            .rich
            .push((to(*pos)?, plain.clone(), formatted.clone()));
    }
    for (a, b, dynamic) in &block.arrays {
        moved.arrays.push((to(*a)?, to(*b)?, *dynamic));
    }
    Ok(moved)
}

/// The formulas and names of the workbook with the references that follow the cells of `moved`,
/// found and not applied.
struct Following {
    rewrites: Vec<(usize, CellPos, String)>,
    names: Vec<NamedExpression>,
}

/// Finds the formulas and names whose references follow the cells that `moved` takes away.
fn find_followers(
    workbook: &Workbook,
    dialect: Dialect,
    name_refs: &[&str],
    sheet_refs: &[&str],
    moved: Relocation,
) -> Result<Following, Error> {
    let mention = sheet_refs[moved.from_sheet]
        .replace('\'', "''")
        .to_lowercase();
    let mut rewrites = Vec::new();
    for (index, view) in workbook.sheets().enumerate() {
        let mut reader = Reader::new(dialect, name_refs);
        for (pos, cell) in view.cells_by_column() {
            let Some(formula) = cell.formula else {
                continue;
            };
            let (text, _) = reader
                .text(&view, pos, formula)
                .ok_or(Error::SharedFormula)?;
            if index != moved.from_sheet && !text.to_lowercase().contains(&mention) {
                continue;
            }
            let Some(expression) = body(dialect, &text)
                .and_then(|source| parse(source, dialect, Context { names: name_refs }).ok())
            else {
                continue;
            };
            let after = relocate(&expression, sheet_refs, index, index, moved);
            if after != expression {
                rewrites.push((index, pos, text_of(dialect, &after)));
            }
        }
    }
    let names = workbook
        .names()
        .iter()
        .filter_map(|name| {
            let scope = name.scope.unwrap_or(0);
            let expression =
                parse_name(&name.expression, dialect, Context { names: name_refs }).ok()?;
            let after = relocate(&expression, sheet_refs, scope, scope, moved);
            (after != expression).then(|| NamedExpression {
                expression: print(&after, dialect),
                ..name.clone()
            })
        })
        .collect();
    Ok(Following { rewrites, names })
}

/// Pastes the clipboard with its first cell at the first cell of `target`, which can be in any
/// sheet. The cells it covers are replaced, the empty ones of the clipboard included. What was
/// copied keeps its formulas as they read from the new place (references that are not absolute
/// move with the cells); what was cut keeps the references it had and the formulas that read the
/// cells follow them, and the clipboard is then a copy of what was cut. An empty clipboard pastes
/// nothing.
///
/// # Errors
///
/// [`Error::OutOfRange`] when the cells do not fit the sheet from the first cell of `target`,
/// [`Error::ArrayFormula`] when the rectangle they cover cuts an array formula,
/// [`Error::NoSuchSheet`], [`Error::UnsupportedReference`] for a defined name and
/// [`Error::SharedFormula`] when a shared formula cannot be read. The workbook stays as it was.
pub(crate) fn paste(
    workbook: &mut Workbook,
    clipboard: &mut Clipboard,
    target: &Reference,
) -> Result<(), Error> {
    let Some(held) = clipboard.held.clone() else {
        return Ok(());
    };
    let Some((sheet, corner, _)) = rectangle(target)? else {
        return Ok(());
    };
    let dest = index_of(workbook, &sheet)?;
    let end_row = u64::from(corner.row) + u64::from(held.last.row - held.first.row);
    let end_col = u64::from(corner.col) + u64::from(held.last.col - held.first.col);
    if end_row >= u64::from(MAX_ROWS) || end_col >= u64::from(MAX_COLS) {
        return Err(Error::OutOfRange);
    }
    let end = CellPos {
        row: u32::try_from(end_row).map_err(|_| Error::OutOfRange)?,
        col: u32::try_from(end_col).map_err(|_| Error::OutOfRange)?,
    };
    let rows = i64::from(corner.row) - i64::from(held.first.row);
    let columns = i64::from(corner.col) - i64::from(held.first.col);
    let view = workbook
        .sheets()
        .nth(dest)
        .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?;
    arrays::inside(&view, corner, end)?;

    let dialect = dialect(workbook);
    let names = name_texts(workbook);
    let name_refs: Vec<&str> = names.iter().map(String::as_str).collect();
    let sheet_names: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    let sheet_refs: Vec<&str> = sheet_names.iter().map(String::as_str).collect();

    let (block, following) = if held.cut {
        let moved = Relocation {
            from_sheet: index_of(workbook, &held.sheet)?,
            rows: (held.first.row, held.last.row),
            columns: (held.first.col, held.last.col),
            to_sheet: dest,
            down: rows,
            right: columns,
        };
        let following = find_followers(workbook, dialect, &name_refs, &sheet_refs, moved)?;
        let rewrite = |text: &str| {
            body(dialect, text)
                .and_then(|source| parse(source, dialect, Context { names: &name_refs }).ok())
                .map_or_else(
                    || text.to_owned(),
                    |expression| {
                        let after =
                            relocate(&expression, &sheet_refs, moved.from_sheet, dest, moved);
                        text_of(dialect, &after)
                    },
                )
        };
        (
            moved_block(&held.block, rows, columns, &rewrite)?,
            Some(following),
        )
    } else {
        let rewrite = |text: &str| shifted_text(dialect, &name_refs, text, rows, columns);
        (moved_block(&held.block, rows, columns, &rewrite)?, None)
    };

    // What can fail from here on is a text that no longer fits the tables. A cut rewrites cells
    // outside the destination first, so the workbook is put back if a step fails.
    let backup = following.is_some().then(|| workbook.clone());
    let written = write_pasted(workbook, following, dest, (corner, end), &block);
    if let Err(error) = written {
        if let Some(backup) = backup {
            *workbook = backup;
        }
        return Err(error);
    }
    workbook.mark_formulas_stale();
    if let Some(held) = clipboard.held.as_mut() {
        held.cut = false;
    }
    Ok(())
}

/// Writes the rewritten formulas and names that follow a cut, and the `block` at the corners
/// `span` of the sheet `dest`.
fn write_pasted(
    workbook: &mut Workbook,
    following: Option<Following>,
    dest: usize,
    (corner, end): (CellPos, CellPos),
    block: &Block,
) -> Result<(), Error> {
    if let Some(Following { rewrites, names }) = following {
        let mut unshared = Vec::new();
        for (index, _, _) in &rewrites {
            if !unshared.contains(index)
                && workbook
                    .sheets()
                    .nth(*index)
                    .is_some_and(|view| view.has_shared_groups())
            {
                unshare(workbook, *index)?;
                unshared.push(*index);
            }
        }
        for (index, pos, text) in rewrites {
            workbook.set_formula_text(index, pos, &text, true)?;
        }
        for name in names {
            workbook.define_name_replacing(name);
        }
    }
    if workbook
        .sheets()
        .nth(dest)
        .is_some_and(|view| view.has_shared_groups())
    {
        unshare(workbook, dest)?;
    }
    workbook.write_block(dest, corner, end, block)?;
    Ok(())
}
