//! The clipboard: copying or cutting the cells of a reference and pasting them somewhere else.
//!
//! Several areas that cover the same rows, or the same columns, copy as one block of values.
//!
//! Copying keeps what the cells hold: values, formulas, styles, formatted texts and array
//! formulas. Cutting keeps the same and empties the cells at once; the formulas that read them
//! follow them when they are pasted. A paste writes what the clipboard holds over the cells it
//! covers, the empty ones included, and keeps the clipboard.
//!
//! What `Copy` and `Cut` put on the clipboard is a snapshot that holds everything a paste reads,
//! and no reference to the workbook it was taken from, so any workbook can paste it.

use std::sync::{Arc, Mutex, MutexGuard, OnceLock, PoisonError};

use sheetrs_core::{
    AxisRef, Block, Cell, CellPos, ErrorKind, Formula, MAX_COLS, MAX_ROWS, NamedExpression,
    OpaquePart, SheetOpaque, SheetView, StyleRun, Value, Workbook, is_same_name, max_array_cells,
    uppercase_name,
};
use sheetrs_formula::ast::{self, Area, Expr, Kind, Reference as Cells, Sheets};
use sheetrs_formula::{
    Context, Dialect, Relocation, find_name, map_leaves, map_sheets, parse_as_loaded,
    parse_name_as_loaded, print, relocate, resolve, shift as shift_formula,
};

use std::collections::HashSet;

use crate::areas::{Layout, Rectangle, layout};
use crate::frame;
use crate::frame_cells::{self, FrameCells};
use crate::line_sizes::{self, Sizes};
use crate::notes::{self, Note};
use crate::reference::located;
use crate::rules;
use crate::sheets::{after_deletion_by_position, sheet_after_rename};
use crate::tables;
use crate::texts::{Reader, body, dialect, text_of, unshare};
use crate::{AreasFault, CellsRef, Error, Reference, arrays};

/// A handle to a clipboard: what `Copy` and `Cut` took, until the next of them. A clone of a
/// handle is another handle to the same clipboard.
///
/// [`Clipboard::global`] is the clipboard of the process, which every workbook, thread and plan
/// shares; [`Clipboard::new`] is one of its own.
#[derive(Debug, Clone, Default)]
pub struct Clipboard {
    slot: Arc<Mutex<Option<Arc<Held>>>>,
}

static GLOBAL: OnceLock<Clipboard> = OnceLock::new();

impl Clipboard {
    /// An empty clipboard that no other handle reaches.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// A handle to the clipboard of the process.
    #[must_use]
    pub fn global() -> Self {
        GLOBAL.get_or_init(Self::new).clone()
    }

    /// Whether `Copy` or `Cut` has put something on the clipboard.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.lock().is_none()
    }

    fn lock(&self) -> MutexGuard<'_, Option<Arc<Held>>> {
        // A panic cannot leave the slot half written: it only ever holds a whole snapshot.
        self.slot.lock().unwrap_or_else(PoisonError::into_inner)
    }

    fn held(&self) -> Option<Arc<Held>> {
        self.lock().clone()
    }

    fn put(&self, held: Held) {
        *self.lock() = Some(Arc::new(held));
    }

    /// Puts back what the clipboard held before a paste that failed.
    fn reinstate(&self, held: Option<Arc<Held>>) {
        *self.lock() = held;
    }

    /// Makes what `pasted` was a copy, unless something else was put on the clipboard since.
    fn settle(&self, pasted: &Arc<Held>) {
        let mut slot = self.lock();
        if pasted.cut && slot.as_ref().is_some_and(|held| Arc::ptr_eq(held, pasted)) {
            *slot = Some(Arc::new(Held {
                cut: false,
                ..Held::clone(pasted)
            }));
        }
    }
}

/// What a paste reads of the workbook the cells were taken from.
#[derive(Debug, Clone)]
struct Origin {
    /// [`Workbook::identity`] of that workbook.
    workbook: u64,
    /// The names of its sheets, in order.
    sheets: Vec<String>,
    /// The place of the sheet of the cells among them.
    sheet: usize,
    /// The name that sheet has in the workbook now; `None` once it is deleted.
    source: Option<String>,
    /// The names it defines.
    names: Vec<String>,
    /// The grammar of its formulas.
    dialect: Dialect,
}

/// The cells taken, where they were, and whether they were cut and not yet pasted.
#[derive(Debug, Clone)]
struct Held {
    origin: Origin,
    first: CellPos,
    last: CellPos,
    block: Block,
    /// The cells of the block with a number format of dates or times.
    dated: HashSet<CellPos>,
    /// The cells were emptied and the formulas that read them still wait to follow them.
    cut: bool,
    /// [`Workbook::structure_fingerprint`] of the workbook right after a cut emptied the cells: the
    /// formulas that read them follow only while it still has it.
    fingerprint: Option<u64>,
    /// The block joins several areas of the sheet, and holds the values of their formulas.
    areas: bool,
    /// The widths and heights of the whole columns and rows that were taken.
    sizes: Sizes,
    /// What the XML around the cells ties to them.
    frame: FrameCells,
    /// The notes of the cells.
    notes: Vec<Note>,
    /// The validations and conditional formats of the cells.
    rules: rules::Rules,
    /// The merged areas that start in the cells, counted from the first one.
    merges: Vec<(CellPos, CellPos)>,
}

/// The XML after the cells of the sheet at `index`, when the package keeps it.
fn tail_of(workbook: &Workbook, index: usize) -> Option<String> {
    let view = workbook.sheets().nth(index)?;
    let tail = &view.opaque()?.frame.tail;
    let tail = String::from_utf8(tail.clone()).ok()?;
    // The validations of the extension are taken with the others.
    Some(frame::standard_validations(&tail).unwrap_or(tail))
}

/// Gives `run` the way to write a formula of the XML around the cells as it reads some rows and
/// columns away.
fn with_shift<T>(workbook: &Workbook, run: impl FnOnce(&frame_cells::Shift<'_>) -> T) -> T {
    let dialect = dialect(workbook);
    let names = name_texts(workbook);
    let name_refs: Vec<&str> = names.iter().map(String::as_str).collect();
    let sheet_refs: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &name_refs,
        sheets: Some(&sheet_refs),
    };
    run(&|text, rows, columns| {
        if rows == 0 && columns == 0 {
            text.to_owned()
        } else {
            shifted_text(dialect, context, text, rows, columns)
        }
    })
}

/// Gives the sheet at `index`, which has no part in the package of the workbook, one that holds
/// nothing around its cells, so that something can be placed there. Only a sheet without
/// validations and filter of its own takes one, since the part that is written for it otherwise
/// is made from them.
fn frame_sheet(workbook: &mut Workbook, index: usize) -> Result<(), Error> {
    let Some(view) = workbook.sheets().nth(index) else {
        return Ok(());
    };
    if workbook.opaque().is_none() || view.opaque().is_some() || unframed(workbook, index) {
        return Ok(());
    }
    let part = free_part(workbook);
    let head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet \
                xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" \
                xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">";
    let mut opaque = SheetOpaque {
        part,
        ..SheetOpaque::default()
    };
    opaque.frame.head = head.as_bytes().to_vec();
    opaque.frame.tail = b"</worksheet>".to_vec();
    workbook.frame_sheet(index, opaque)?;
    Ok(())
}

/// A path for the part of a sheet that was added, which no part of the package has.
fn free_part(workbook: &Workbook) -> String {
    // A part that a deleted sheet had can have left its relationships behind.
    let left = workbook.opaque().into_iter().flat_map(|package| {
        package.parts.iter().filter_map(|part| {
            let file = part.name.strip_prefix("xl/worksheets/_rels/")?;
            Some(format!("xl/worksheets/{}", file.strip_suffix(".rels")?))
        })
    });
    let taken: HashSet<String> = workbook
        .sheets()
        .filter_map(|sheet| sheet.opaque().map(|opaque| opaque.part.clone()))
        .chain(left)
        .collect();
    // There are more numbers than parts taken.
    (1..=taken.len() + 1)
        .map(|number| format!("xl/worksheets/frame{number}.xml"))
        .find(|part| !taken.contains(part))
        .unwrap_or_default()
}

/// What a copy of a sheet takes from the package of the sheet.
pub(crate) struct CopiedFrame {
    opaque: SheetOpaque,
    relationships: Option<String>,
}

/// What a copy of the sheet at `index` takes from the package; `None` when the sheet has no part
/// in it.
pub(crate) fn copied_frame(workbook: &Workbook, index: usize) -> Option<CopiedFrame> {
    let opaque = workbook.sheets().nth(index)?.opaque()?.clone();
    let relationships =
        relationships_of(workbook, index).and_then(|text| frame_cells::link_relationships(&text));
    Some(CopiedFrame {
        opaque,
        relationships,
    })
}

/// Gives the sheet at `index`, a copy, the XML around the cells of the sheet it was copied from.
pub(crate) fn frame_copy(
    workbook: &mut Workbook,
    index: usize,
    copied: CopiedFrame,
) -> Result<(), Error> {
    let CopiedFrame {
        mut opaque,
        relationships,
    } = copied;
    let (head, tail) = frame_cells::copied_sheet(
        &String::from_utf8_lossy(&opaque.frame.head),
        &String::from_utf8_lossy(&opaque.frame.tail),
    );
    opaque.frame.head = head.into_bytes();
    opaque.frame.tail = tail.into_bytes();
    opaque.part = free_part(workbook);
    opaque.entry = String::new();
    workbook.frame_sheet(index, opaque)?;
    if let Some(relationships) = relationships {
        set_relationships(workbook, index, relationships);
    }
    Ok(())
}

/// Declares in the part of the sheet at `index` the namespace of the attributes that name
/// relationships, when it is not declared.
fn declare_relationships(workbook: &mut Workbook, index: usize) -> Result<(), Error> {
    workbook.edit_sheet_opaque(index, |opaque| {
        let head = String::from_utf8_lossy(&opaque.frame.head);
        if !head.contains("xmlns:r=")
            && let Some(at) = head.find("<worksheet").map(|at| at + "<worksheet".len())
        {
            let declaration =
                " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
            let mut written = head.into_owned();
            written.insert_str(at, declaration);
            opaque.frame.head = written.into_bytes();
        }
    })?;
    Ok(())
}

/// What the XML `tail` after the cells of the sheet at `index` ties to the rectangle `taken`.
fn captured(
    workbook: &Workbook,
    index: usize,
    tail: &str,
    taken: (CellPos, CellPos),
) -> FrameCells {
    let relationships = relationships_of(workbook, index).unwrap_or_default();
    with_shift(workbook, |shift| {
        FrameCells::capture(tail, &relationships, taken, shift)
    })
}

/// The path of the part that names what the part of the sheet at `index` relates to.
fn relationships_path(workbook: &Workbook, index: usize) -> Option<String> {
    let part = &workbook.sheets().nth(index)?.opaque()?.part;
    let (folder, file) = part.rsplit_once('/')?;
    Some(format!("{folder}/_rels/{file}.rels"))
}

/// What the part of the sheet at `index` relates to, as XML, when the package keeps it.
fn relationships_of(workbook: &Workbook, index: usize) -> Option<String> {
    let path = relationships_path(workbook, index)?;
    let entry = workbook
        .opaque()?
        .parts
        .iter()
        .find(|entry| entry.name == path)?;
    String::from_utf8(entry.bytes.clone()).ok()
}

/// Sets what the part of the sheet at `index` relates to.
fn set_relationships(workbook: &mut Workbook, index: usize, text: String) {
    let (Some(path), Some(package)) = (relationships_path(workbook, index), workbook.opaque())
    else {
        return;
    };
    let mut package = package.clone();
    match package.parts.iter_mut().find(|entry| entry.name == path) {
        Some(entry) => entry.bytes = text.into_bytes(),
        None => package.parts.push(OpaquePart {
            name: path,
            bytes: text.into_bytes(),
        }),
    }
    workbook.set_opaque(package);
}

/// Sets the XML after the cells of the sheet at `index` when it differs from `before`.
fn set_tail(
    workbook: &mut Workbook,
    index: usize,
    before: &str,
    after: String,
) -> Result<(), Error> {
    if after != before {
        workbook.edit_sheet_opaque(index, |opaque| opaque.frame.tail = after.into_bytes())?;
    }
    Ok(())
}

/// The index of the sheet called `name`.
fn index_of(workbook: &Workbook, name: &str) -> Result<usize, Error> {
    workbook
        .find_sheet_position(name)
        .ok_or_else(|| Error::NoSuchSheet(name.to_owned()))
}

impl Held {
    /// Whether the cell of the clipboard that a paste at `corner` puts at `pos` has a format of
    /// dates or times; `transpose` exchanges its rows and columns.
    fn pastes_dated(&self, pos: CellPos, corner: CellPos, transpose: bool) -> bool {
        let (mut down, mut right) = (pos.row - corner.row, pos.col - corner.col);
        if transpose {
            std::mem::swap(&mut down, &mut right);
        }
        self.dated.contains(&CellPos {
            row: self.first.row + down,
            col: self.first.col + right,
        })
    }
}

/// What the rectangle of `view` holds, with every formula written as the text of its cell.
fn take_block(
    view: &SheetView<'_>,
    first: CellPos,
    last: CellPos,
    reader: &mut Reader<'_>,
    copying: bool,
) -> Result<Block, Error> {
    let (arrays, left) = if copying {
        arrays::copied(view, first, last)
    } else {
        (arrays::inside(view, first, last)?, Vec::new())
    };
    let in_left = |pos: CellPos| {
        left.iter()
            .any(|(a, b)| (a.row..=b.row).contains(&pos.row) && (a.col..=b.col).contains(&pos.col))
    };
    let mut cells = Vec::new();
    for (pos, cell) in view.cells_in(first, last) {
        if in_left(pos) {
            continue;
        }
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
        styles: held_area(view, first, last)
            .map_or_else(Vec::new, |last| view.shown_styles_in(first, last)),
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

/// The last cell of the rectangle from `first` to `last` whose style a copy, a cut or a paste
/// deals with: of whole rows, the office takes those of the columns it holds and no other, so
/// `None` when it holds none.
fn held_area(view: &SheetView<'_>, first: CellPos, last: CellPos) -> Option<CellPos> {
    if first.col != 0 || last.col != MAX_COLS - 1 {
        return Some(last);
    }
    let col = view.held_columns().checked_sub(1)?;
    Some(CellPos { row: last.row, col })
}

/// Gives the default style to the cells that an edit of the rectangle left without one in rows
/// and columns that have a style.
fn cover_line_styles(
    workbook: &mut Workbook,
    index: usize,
    first: CellPos,
    last: CellPos,
) -> Result<(), Error> {
    let view = workbook
        .sheets()
        .nth(index)
        .ok_or_else(|| Error::NoSuchSheet(index.to_string()))?;
    if let Some(last) = held_area(&view, first, last) {
        workbook.cover_line_styles(index, first, last)?;
    }
    Ok(())
}

/// Whether a paste of the kind `special` gives the cells the styles of the clipboard where they are.
fn takes_formats(special: Option<PasteSpecial>) -> bool {
    // The cells that a paste without the empty ones leaves out keep what they had.
    special.is_none_or(|chosen| {
        chosen.what.contains(PasteWhat::FORMATS)
            && (!chosen.skip_empty || chosen.operation.is_some())
            && chosen.shift.is_none()
    })
}

/// Takes the cell style from the rows of the rectangle from `first` to `last`, which holds whole
/// rows whose styles were written with their cells: the columns that no cell was written in have
/// the default style.
fn replace_row_styles(
    workbook: &mut Workbook,
    index: usize,
    first: CellPos,
    last: CellPos,
) -> Result<(), Error> {
    let view = workbook
        .sheets()
        .nth(index)
        .ok_or_else(|| Error::NoSuchSheet(index.to_string()))?;
    let held = view.held_columns();
    let styled: Vec<(u32, u32, sheetrs_core::LineAttrs)> = view
        .row_attrs_between(first.row, last.row)
        .filter(|(.., attrs)| attrs.style.is_some())
        .map(|(from, to, attrs)| (from.max(first.row), to.min(last.row), attrs.clone()))
        .collect();
    for (from, to, attrs) in styled {
        let attrs = sheetrs_core::LineAttrs {
            style: None,
            ..attrs
        };
        workbook.replace_row_attrs(index, from, to, &attrs)?;
    }
    // A column style that goes on to the last column is not held, and would show through.
    if held < MAX_COLS {
        let past = CellPos {
            row: first.row,
            col: held,
        };
        workbook.cover_line_styles(index, past, last)?;
    }
    Ok(())
}

/// What a paste reads of the workbook that the cells of the sheet at `index` are taken from.
fn origin_of(workbook: &Workbook, index: usize, names: Vec<String>, dialect: Dialect) -> Origin {
    Origin {
        workbook: workbook.identity(),
        sheets: workbook
            .sheets()
            .map(|view| view.name().to_owned())
            .collect(),
        sheet: index,
        source: workbook
            .sheets()
            .nth(index)
            .map(|view| view.name().to_owned()),
        names,
        dialect,
    }
}

/// Takes the cells that `targets` cover together; `None` when they cover no cell. The index of the
/// sheet comes with them.
fn take(
    workbook: &Workbook,
    targets: &[Reference],
    cut: bool,
) -> Result<Option<(usize, Held)>, Error> {
    if cut
        && targets
            .iter()
            .any(|target| matches!(target, Reference::Name(_)))
    {
        return Err(Error::UnsupportedReference {
            operation: "cut",
            kind: "name",
        });
    }
    let mut sheet: Option<usize> = None;
    let mut rectangles: Vec<Rectangle> = Vec::new();
    for target in targets {
        let Some((name, first, last)) = located(workbook, target)? else {
            continue;
        };
        let index = index_of(workbook, &name)?;
        match sheet {
            Some(found) if found != index => {
                return Err(Error::ClipboardAreas(AreasFault::Sheets));
            }
            Some(_) => {}
            None => sheet = Some(index),
        }
        rectangles.push((first, last));
    }
    let Some(index) = sheet else {
        return Ok(None);
    };
    let Some(areas) = layout(&rectangles).map_err(Error::ClipboardAreas)? else {
        return Ok(None);
    };
    if cut && !matches!(areas, Layout::Single(_)) {
        return Err(Error::ClipboardAreas(AreasFault::Cut));
    }
    let view = workbook
        .sheets()
        .nth(index)
        .ok_or_else(|| Error::NoSuchSheet(index.to_string()))?;
    let dialect = dialect(workbook);
    let names = name_texts(workbook);
    let name_refs: Vec<&str> = names.iter().map(String::as_str).collect();
    let sheet_refs: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let mut reader = Reader::new(
        dialect,
        Context {
            names: &name_refs,
            sheets: Some(&sheet_refs),
        },
    );
    let tail = tail_of(workbook, index);
    let (first, last, block, joined, sizes, (taken, beside)) = match areas {
        Layout::Single((first, last)) => {
            // A copy takes the whole of an array whose first cell it holds, and leaves out the
            // cells of an array that it cuts; a cut that cuts an array is refused.
            let (first, last) = if cut {
                (first, last)
            } else {
                arrays::grown(&view, first, last)
            };
            (
                first,
                last,
                take_block(&view, first, last, &mut reader, !cut)?,
                false,
                line_sizes::taken(&view, first, last),
                (vec![(first, last)], false),
            )
        }
        Layout::Beside(areas) => {
            let (first, last, block) = join_areas(&view, &areas, true)?;
            (first, last, block, true, Sizes::default(), (areas, true))
        }
        Layout::Below(areas) => {
            let (first, last, block) = join_areas(&view, &areas, false)?;
            (first, last, block, true, Sizes::default(), (areas, false))
        }
    };
    let origin = origin_of(workbook, index, names, dialect);
    let frame = match &tail {
        Some(tail) if !joined => captured(workbook, index, tail, (first, last)),
        _ => FrameCells::default(),
    };
    let dated = dated_cells(&view, &taken, beside, &block, &DateStyles::of(workbook));
    let held = Held {
        origin,
        first,
        last,
        dated,
        block,
        cut,
        fingerprint: None,
        areas: joined,
        sizes,
        frame,
        notes: taken_notes(workbook, index, &taken, beside),
        rules: with_shift(workbook, |shift| {
            rules::taken(workbook, index, (!joined).then_some((first, last)), shift)
        }),
        merges: rules::taken_merges(workbook, index, (!joined).then_some((first, last))),
    };
    Ok(Some((index, held)))
}

/// The cell styles of a workbook that have a number format of dates or times.
struct DateStyles {
    numbers: HashSet<u32>,
    /// Whether the default style, which a cell without a style has, is one of them.
    default: bool,
}

impl DateStyles {
    fn of(workbook: &Workbook) -> DateStyles {
        DateStyles {
            numbers: workbook
                .cell_styles()
                .iter()
                .zip(0..)
                .filter(|(style, _)| sheetrs_formula::is_date_code(&style.number_format))
                .map(|(_, number)| number)
                .collect(),
            default: sheetrs_formula::is_date_code(&workbook.default_cell_style().number_format),
        }
    }

    fn is_empty(&self) -> bool {
        self.numbers.is_empty() && !self.default
    }

    /// Whether a cell of the style `style` (its own, else that of its row or column; `None` for the
    /// default one) is one.
    fn has(&self, style: Option<u32>) -> bool {
        style.map_or(self.default, |style| self.numbers.contains(&style))
    }
}

/// The cells of `block`, what `areas` of `view` make, that have a style of `dates`, of their own,
/// of their row or column or the default one, at the positions they have in the block.
fn dated_cells(
    view: &SheetView<'_>,
    areas: &[Rectangle],
    beside: bool,
    block: &Block,
    dates: &DateStyles,
) -> HashSet<CellPos> {
    let mut found = HashSet::new();
    if dates.is_empty() {
        return found;
    }
    let taken: HashSet<CellPos> = block.cells.iter().map(|(pos, _)| *pos).collect();
    let origin = areas[0].0;
    let (mut down, mut right) = (0_u32, 0_u32);
    for (first, last) in areas {
        let rows_by = i64::from(origin.row) + i64::from(down) - i64::from(first.row);
        let cols_by = i64::from(origin.col) + i64::from(right) - i64::from(first.col);
        for (pos, _) in view.cells_in(*first, *last) {
            let at = CellPos {
                row: shifted(pos.row, rows_by),
                col: shifted(pos.col, cols_by),
            };
            if taken.contains(&at) && dates.has(view.style_at(pos)) {
                found.insert(at);
            }
        }
        if beside {
            right += last.col - first.col + 1;
        } else {
            down += last.row - first.row + 1;
        }
    }
    found
}

/// The one block that `areas` make, with the first cell of the first area where it starts: the
/// areas side by side when `beside`, one under the other when not. It holds the values of the
/// formulas and of the array formulas, and the styles and formatted texts of the cells. Gives the
/// first and the last cell of the block.
fn join_areas(
    view: &SheetView<'_>,
    areas: &[Rectangle],
    beside: bool,
) -> Result<(CellPos, CellPos, Block), Error> {
    let origin = areas[0].0;
    let mut block = Block::default();
    // The place where the next area starts, as a distance from the origin.
    let (mut down, mut right) = (0_u32, 0_u32);
    for (first, last) in areas {
        let rows_by = i64::from(origin.row) + i64::from(down) - i64::from(first.row);
        let cols_by = i64::from(origin.col) + i64::from(right) - i64::from(first.col);
        let to = |pos: CellPos| CellPos {
            row: shifted(pos.row, rows_by),
            col: shifted(pos.col, cols_by),
        };
        for (pos, cell) in view.cells_in(*first, *last) {
            if cell.formula.is_some() && cell.stale {
                return Err(Error::NotCalculated);
            }
            let value = cell.to_cell().value;
            if value == Value::Empty {
                continue;
            }
            block.cells.push((
                to(pos),
                Cell {
                    value,
                    formula: None,
                    stale: false,
                },
            ));
        }
        let styles = held_area(view, *first, *last)
            .map_or_else(Vec::new, |last| view.shown_styles_in(*first, last));
        for run in styles {
            let at = to(CellPos {
                row: run.first,
                col: run.col,
            });
            block.styles.push(StyleRun {
                col: at.col,
                first: at.row,
                last: shifted(run.last, rows_by),
                style: run.style,
            });
        }
        for (pos, plain, formatted) in view.rich_in(*first, *last) {
            block
                .rich
                .push((to(pos), plain.to_owned(), formatted.to_owned()));
        }
        if beside {
            right += last.col - first.col + 1;
        } else {
            down += last.row - first.row + 1;
        }
    }
    block.cells.sort_by_key(|(pos, _)| (pos.col, pos.row));
    block.styles.sort_by_key(|run| (run.col, run.first));
    let (first, last) = areas[0];
    let end = if beside {
        CellPos {
            row: origin.row + (last.row - first.row),
            col: origin.col + right - 1,
        }
    } else {
        CellPos {
            row: origin.row + down - 1,
            col: origin.col + (last.col - first.col),
        }
    };
    Ok((origin, end, block))
}

/// `position` moved by `by` rows or columns, inside the sheet by construction of the areas.
fn shifted(position: u32, by: i64) -> u32 {
    u32::try_from(i64::from(position) + by).expect("the areas lie inside the sheet")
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
/// [`Error::NoSuchSheet`], [`Error::NoSuchName`] and [`Error::NotARange`] for a defined name,
/// [`Error::ClipboardAreas`] for areas that are not one block, [`Error::NotCalculated`] for a
/// formula of several areas that has no result and [`Error::SharedFormula`] when a shared formula
/// cannot be read. The clipboard keeps what it held.
pub(crate) fn copy(
    workbook: &Workbook,
    clipboard: &Clipboard,
    targets: &[Reference],
) -> Result<(), Error> {
    if let Some((_, held)) = take(workbook, targets, false)? {
        clipboard.put(held);
    }
    Ok(())
}

/// Cuts the cells that `target` covers: they go to the clipboard and the cells are emptied, their
/// styles and formatted texts and the array formulas inside them with them. The formulas that read
/// them are calculated again and follow the cells when the cells are pasted.
///
/// # Errors
///
/// The same as [`copy`], and [`Error::UnsupportedReference`] for a defined name. The clipboard stays as it was and the workbook holds what it held (its
/// shared formulas may have been written out as the text they stand for, which is the same content).
pub(crate) fn cut(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    targets: &[Reference],
) -> Result<bool, Error> {
    let done = arrays::ignore_array_cut(cut_cells(workbook, clipboard, targets))?;
    Ok(done.is_some())
}

fn cut_cells(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    targets: &[Reference],
) -> Result<(), Error> {
    let Some((index, mut held)) = take(workbook, targets, true)? else {
        return Ok(());
    };
    let (first, last) = (held.first, held.last);
    if workbook
        .sheets()
        .nth(index)
        .is_some_and(|view| view.has_shared_groups())
    {
        unshare(workbook, index)?;
    }
    workbook.write_block(index, first, last, &Block::default())?;
    cover_line_styles(workbook, index, first, last)?;
    if let Some(tail) = tail_of(workbook, index) {
        let left = with_shift(workbook, |shift| {
            frame_cells::remove(&tail, (first, last), shift)
        });
        set_tail(workbook, index, &tail, left)?;
    }
    notes::remove(workbook, index, &|row, col| {
        (first.row..=last.row).contains(&row) && (first.col..=last.col).contains(&col)
    });
    rules::remove(workbook, index, (first, last))?;
    let formats = with_shift(workbook, |shift| {
        let held = workbook.sheets().nth(index)?.conditional_formats();
        rules::formats_without(held, (first, last), shift)
    });
    if let Some(formats) = formats {
        workbook.set_conditional_formats(index, formats)?;
    }
    rules::remove_merges(workbook, index, (first, last))?;
    mark_readers(workbook, &[(index, first, last)]);
    held.fingerprint = Some(workbook.structure_fingerprint());
    clipboard.put(held);
    Ok(())
}

/// The rectangles of the workbook that a paste or a cut changed, each as its sheet and its first
/// and last cell; `None` when the change cannot be told and every formula is to calculate again.
type Changed = Option<Vec<(usize, CellPos, CellPos)>>;

/// Marks the formulas that read a cell of `rectangles` to calculate again, as the office
/// calculates only the dependents of the cells that changed.
fn mark_readers(workbook: &mut Workbook, rectangles: &[(usize, CellPos, CellPos)]) {
    for (sheet, pos) in sheetrs_calc::Session::new().formulas_that_read_any(workbook, rectangles) {
        // A formula that the graph names exists, so marking it cannot fail.
        let _ = workbook.mark_formula_stale(sheet, pos);
    }
}

/// Marks what a paste changed to calculate again, or every formula when that is not known.
fn mark_changed(workbook: &mut Workbook, changed: Changed) {
    match changed {
        Some(rectangles) => mark_readers(workbook, &rectangles),
        None => workbook.mark_formulas_stale(),
    }
}

/// Whether the clipboard holds a cut of `workbook` whose formulas still follow it: the workbook is
/// as the cut left it.
pub(crate) fn pending_cut(workbook: &Workbook, clipboard: &Clipboard) -> bool {
    clipboard.held().is_some_and(|held| {
        held.origin.workbook == workbook.identity()
            && held.cut
            && held.fingerprint == Some(workbook.structure_fingerprint())
    })
}

/// Makes what the clipboard holds from `workbook` name the sheet called `old` as `new`, as a
/// sheet renamed after the cells were taken. `intact` is [`pending_cut`] from before the rename: a
/// cut that was followed stays followed.
pub(crate) fn after_sheet_rename(
    workbook: &Workbook,
    clipboard: &Clipboard,
    intact: bool,
    old: &str,
    new: &str,
) {
    let Some(held) = clipboard.held() else {
        return;
    };
    if held.origin.workbook != workbook.identity() {
        return;
    }
    let folded = uppercase_name(old);
    let mut origin = held.origin.clone();
    for sheet in origin.sheets.iter_mut().chain(&mut origin.source) {
        *sheet = sheet_after_rename(sheet, &folded, new);
    }
    let names: Vec<&str> = origin.names.iter().map(String::as_str).collect();
    let sheets: Vec<&str> = held.origin.sheets.iter().map(String::as_str).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let mut block = held.block.clone();
    for (_, cell) in &mut block.cells {
        let Some(Formula::Text(text)) = &mut cell.formula else {
            continue;
        };
        if let Some(expression) = body(origin.dialect, text)
            .and_then(|source| parse_as_loaded(source, origin.dialect, context).ok())
        {
            let renamed = map_sheets(&expression, &mut |sheet| {
                sheet_after_rename(sheet, &folded, new)
            });
            *text = text_of(origin.dialect, &renamed);
        }
    }
    let fingerprint = if intact {
        Some(workbook.structure_fingerprint())
    } else {
        held.fingerprint
    };
    let mut rules = held.rules.clone();
    rules::rewrite_formulas(&mut rules, held.origin.dialect, context, &|expression| {
        map_sheets(expression, &mut |sheet| {
            sheet_after_rename(sheet, &folded, new)
        })
    });
    clipboard.put(Held {
        origin,
        block,
        fingerprint,
        rules,
        ..Held::clone(&held)
    });
}

/// Makes what the clipboard holds from `workbook` read, in its formulas, what they read once the
/// sheet at `deleted` of `order` (the names of the sheets before the deletion) is gone. `intact`
/// is [`pending_cut`] from before the deletion.
pub(crate) fn after_sheet_deletion(
    workbook: &Workbook,
    clipboard: &Clipboard,
    intact: bool,
    order: &[String],
    deleted: usize,
) {
    let Some(held) = clipboard.held() else {
        return;
    };
    if held.origin.workbook != workbook.identity() {
        return;
    }
    let mut origin = held.origin.clone();
    if origin.source.as_ref() == Some(&order[deleted]) {
        origin.source = None;
    }
    // The place of the sheet of the cells moves up when a sheet before it goes.
    if origin
        .sheets
        .iter()
        .position(|sheet| *sheet == order[deleted])
        .is_some_and(|gone| gone < origin.sheet)
    {
        origin.sheet -= 1;
    }
    origin.sheets.retain(|sheet| *sheet != order[deleted]);
    let names: Vec<&str> = origin.names.iter().map(String::as_str).collect();
    let sheets: Vec<&str> = held.origin.sheets.iter().map(String::as_str).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let mut block = held.block.clone();
    for (_, cell) in &mut block.cells {
        let Some(Formula::Text(text)) = &mut cell.formula else {
            continue;
        };
        if let Some(expression) = body(origin.dialect, text)
            .and_then(|source| parse_as_loaded(source, origin.dialect, context).ok())
        {
            *text = text_of(
                origin.dialect,
                &after_deletion_by_position(&expression, order, deleted),
            );
        }
    }
    let mut rules = held.rules.clone();
    rules::rewrite_formulas(&mut rules, origin.dialect, context, &|expression| {
        after_deletion_by_position(expression, order, deleted)
    });
    let fingerprint = if intact {
        Some(workbook.structure_fingerprint())
    } else {
        held.fingerprint
    };
    clipboard.put(Held {
        origin,
        block,
        fingerprint,
        rules,
        ..Held::clone(&held)
    });
}

/// Makes what the clipboard holds from `workbook` read `#NAME?` where its formulas read the name
/// called `name` of `scope` (a sheet, or `None` for the workbook), as a name deleted after the
/// cells were taken: the oracle writes the formulas of the clipboard that way, and leaves those of
/// the sheets as they were.
pub(crate) fn after_name_deletion(
    workbook: &Workbook,
    clipboard: &Clipboard,
    name: &str,
    scope: Option<usize>,
) {
    let Some(held) = clipboard.held() else {
        return;
    };
    if held.origin.workbook != workbook.identity() {
        return;
    }
    // A name of the sheet of the cells hides the one of the workbook with its name.
    let source = source_sheet(&held, workbook);
    let hidden = scope.is_none()
        && workbook
            .names()
            .iter()
            .any(|other| other.scope == source && is_same_name(&other.name, name));
    if (hidden && source.is_some()) || scope.is_some_and(|sheet| Some(sheet) != source) {
        return;
    }
    let dialect = held.origin.dialect;
    let names: Vec<&str> = held.origin.names.iter().map(String::as_str).collect();
    let sheets: Vec<&str> = held.origin.sheets.iter().map(String::as_str).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let deleted = |expression: &Expr| {
        map_leaves(expression, &mut |kind| {
            Ok::<_, Error>(match kind {
                Kind::Name {
                    text,
                    defined: true,
                } if is_same_name(text, name) => Some(Kind::Error("#NAME?".to_owned())),
                _ => None,
            })
        })
        .unwrap_or_else(|_| expression.clone())
    };
    let mut rules = held.rules.clone();
    rules::rewrite_formulas(&mut rules, dialect, context, &deleted);
    let mut changed = rules != held.rules;
    let mut block = held.block.clone();
    for (_, cell) in &mut block.cells {
        let Some(Formula::Text(text)) = &mut cell.formula else {
            continue;
        };
        let Some(expression) =
            body(dialect, text).and_then(|source| parse_as_loaded(source, dialect, context).ok())
        else {
            continue;
        };
        let printed = text_of(dialect, &deleted(&expression));
        changed |= printed != *text;
        *text = printed;
    }
    if changed {
        clipboard.put(Held {
            block,
            rules,
            ..Held::clone(&held)
        });
    }
}

/// Makes what the clipboard holds from `workbook` read the name `new` where its formulas read the
/// name `old` of `scope` (a sheet, or `None` for the workbook), as a name renamed after the cells
/// were taken, and keeps a cut followed. `intact` is [`pending_cut`] from before the rename.
pub(crate) fn after_name_rename(
    workbook: &Workbook,
    clipboard: &Clipboard,
    intact: bool,
    (old, new, written): (&str, &str, &str),
    scope: Option<usize>,
) {
    let Some(held) = clipboard.held() else {
        return;
    };
    if held.origin.workbook != workbook.identity() {
        return;
    }
    let fingerprint = if intact {
        Some(workbook.structure_fingerprint())
    } else {
        held.fingerprint
    };
    // A name of the sheet of the cells hides the one of the workbook with its name.
    let source = source_sheet(&held, workbook);
    let hidden = scope.is_none()
        && source.is_some()
        && workbook
            .names()
            .iter()
            .any(|other| other.scope == source && is_same_name(&other.name, new));
    let other_sheet = scope.is_some_and(|sheet| Some(sheet) != source);
    let dialect = held.origin.dialect;
    let mut origin = held.origin.clone();
    let mut block = held.block.clone();
    let mut rules = held.rules.clone();
    if !hidden && !other_sheet {
        for name in &mut origin.names {
            if is_same_name(name, old) {
                new.clone_into(name);
            }
        }
        let names: Vec<&str> = held.origin.names.iter().map(String::as_str).collect();
        let sheets: Vec<&str> = held.origin.sheets.iter().map(String::as_str).collect();
        let context = Context {
            names: &names,
            sheets: Some(&sheets),
        };
        let renamed = |expression: &Expr| {
            map_leaves(expression, &mut |kind| {
                Ok::<_, Error>(match kind {
                    Kind::Name {
                        text,
                        defined: true,
                    } if is_same_name(text, old) => Some(Kind::Name {
                        text: written.to_owned(),
                        defined: true,
                    }),
                    _ => None,
                })
            })
            .unwrap_or_else(|_| expression.clone())
        };
        rules::rewrite_formulas(&mut rules, dialect, context, &renamed);
        for (_, cell) in &mut block.cells {
            let Some(Formula::Text(text)) = &mut cell.formula else {
                continue;
            };
            if let Some(expression) = body(dialect, text)
                .and_then(|source| parse_as_loaded(source, dialect, context).ok())
            {
                *text = text_of(dialect, &renamed(&expression));
            }
        }
    }
    clipboard.put(Held {
        origin,
        block,
        fingerprint,
        rules,
        ..Held::clone(&held)
    });
}

/// Keeps a cut of `workbook` followed after rows or columns were inserted or deleted. `intact` is
/// [`pending_cut`] from before the change. The cells of the cut stay at the coordinates they had
/// and the block keeps the formulas it was cut with, so the formulas that read those coordinates
/// follow it when it is pasted, as the oracle does.
pub(crate) fn after_lines_changed(workbook: &Workbook, clipboard: &Clipboard, intact: bool) {
    let Some(held) = clipboard.held() else {
        return;
    };
    if intact && held.cut && held.origin.workbook == workbook.identity() {
        clipboard.put(Held {
            fingerprint: Some(workbook.structure_fingerprint()),
            ..Held::clone(&held)
        });
    }
}

/// The formula text of a cell moved by `rows` and `columns`, the references that are not absolute
/// moving with it; a text that cannot be read stays as it is.
fn shifted_text(
    dialect: Dialect,
    context: Context<'_>,
    text: &str,
    rows: i64,
    columns: i64,
) -> String {
    body(dialect, text)
        .and_then(|source| parse_as_loaded(source, dialect, context).ok())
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
    rewrite: &dyn Fn(&str) -> Result<String, Error>,
) -> Result<Block, Error> {
    let shifted = |index: u32, by: i64| {
        u32::try_from(i64::from(index) + by).map_err(|_| Error::PasteOutOfRange)
    };
    let to = |pos: CellPos| -> Result<CellPos, Error> {
        Ok(CellPos {
            row: shifted(pos.row, rows)?,
            col: shifted(pos.col, columns)?,
        })
    };
    let mut moved = Block::default();
    for (pos, cell) in &block.cells {
        let formula = match &cell.formula {
            Some(Formula::Text(text)) => Some(Formula::Text(rewrite(text)?)),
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
    /// The sheets whose XML around the cells holds formulas that follow (conditional formats,
    /// validations), with the head and the tail of that XML written again.
    frames: Vec<(usize, Vec<u8>, Vec<u8>)>,
}

/// The XML around the cells of each sheet, written again where its formulas, which are in the
/// grammar of XLSX, follow the cells of `moved`.
fn follow_frames(
    workbook: &Workbook,
    context: Context<'_>,
    sheet_refs: &[&str],
    moved: Relocation,
) -> Vec<(usize, Vec<u8>, Vec<u8>)> {
    let mention = uppercase_name(&sheet_refs[moved.from_sheet].replace('\'', "''"));
    let mut frames = Vec::new();
    for (index, view) in workbook.sheets().enumerate() {
        let Some(opaque) = view.opaque() else {
            continue;
        };
        let rewrite = |formula: &str| {
            if index != moved.from_sheet && !uppercase_name(formula).contains(&mention) {
                return formula.to_owned();
            }
            parse_as_loaded(formula, Dialect::Ooxml, context).map_or_else(
                |_| formula.to_owned(),
                |expression| {
                    let after = relocate(&expression, sheet_refs, index, index, moved);
                    if after == expression {
                        formula.to_owned()
                    } else {
                        print(&after, Dialect::Ooxml)
                    }
                },
            )
        };
        let [head, tail] = [&opaque.frame.head, &opaque.frame.tail].map(|part| {
            let read = String::from_utf8_lossy(part);
            // The formulas of the validations of the extension follow with the others.
            let text = frame::standard_validations(&read).unwrap_or_else(|| read.to_string());
            let rewritten = frame::rewrite_formulas(&text, &rewrite);
            (rewritten != text).then(|| rewritten.into_bytes())
        });
        if head.is_some() || tail.is_some() {
            frames.push((
                index,
                head.unwrap_or_else(|| opaque.frame.head.clone()),
                tail.unwrap_or_else(|| opaque.frame.tail.clone()),
            ));
        }
    }
    frames
}

/// Finds the formulas and names whose references follow the cells that `moved` takes away.
fn find_followers(
    workbook: &Workbook,
    dialect: Dialect,
    name_refs: &[&str],
    sheet_refs: &[&str],
    moved: Relocation,
) -> Result<Following, Error> {
    let mention = uppercase_name(&sheet_refs[moved.from_sheet].replace('\'', "''"));
    let context = Context {
        names: name_refs,
        sheets: Some(sheet_refs),
    };
    let mut rewrites = Vec::new();
    for (index, view) in workbook.sheets().enumerate() {
        let mut reader = Reader::new(dialect, context);
        for (pos, cell) in view.cells_by_column() {
            let Some(formula) = cell.formula else {
                continue;
            };
            let (text, _) = reader
                .text(&view, pos, formula)
                .ok_or(Error::SharedFormula)?;
            if index != moved.from_sheet && !uppercase_name(&text).contains(&mention) {
                continue;
            }
            let Some(expression) = body(dialect, &text)
                .and_then(|source| parse_as_loaded(source, dialect, context).ok())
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
            // A reference without sheet of a name of the workbook is of no sheet for a cut,
            // which leaves it where it is, as the oracle does.
            // That of a name of a sheet is of the sheet of its base cell.
            let scope = name.scope.map_or(usize::MAX, |_| name.base_sheet);
            let expression = parse_name_as_loaded(&name.expression, dialect, context).ok()?;
            let after = relocate(&expression, sheet_refs, scope, scope, moved);
            (after != expression).then(|| NamedExpression {
                expression: print(&after, dialect),
                ..name.clone()
            })
        })
        .collect();
    let frames = follow_frames(workbook, context, sheet_refs, moved);
    Ok(Following {
        rewrites,
        names,
        frames,
    })
}

/// The place `rows` and `columns` away of an axis of a reference that follows cells that moved.
fn followed_axis(axis: AxisRef, by: i64) -> Result<AxisRef, Error> {
    let index = u32::try_from(i64::from(axis.index) + by).map_err(|_| Error::PasteOutOfRange)?;
    Ok(AxisRef { index, ..axis })
}

/// The area that covers the cells of `area` after they moved `rows` and `columns`, whatever
/// marks its axes have.
fn followed_area(area: Area, rows: i64, columns: i64) -> Result<Area, Error> {
    let cell = |cell: ast::Cell| -> Result<ast::Cell, Error> {
        Ok(ast::Cell {
            col: followed_axis(cell.col, columns)?,
            row: followed_axis(cell.row, rows)?,
        })
    };
    Ok(match area {
        Area::Cell(only) => Area::Cell(cell(only)?),
        Area::Range(from, to) => Area::Range(cell(from)?, cell(to)?),
        Area::Columns(from, to) => {
            Area::Columns(followed_axis(from, columns)?, followed_axis(to, columns)?)
        }
        Area::Rows(from, to) => Area::Rows(followed_axis(from, rows)?, followed_axis(to, rows)?),
    })
}

/// What a paste into a workbook other than the one the cells come from needs to rewrite a formula.
struct Carry<'a> {
    held: &'a Held,
    /// The sheets of the workbook the cells come from, as references.
    sheets: &'a [&'a str],
    /// The workbook that is pasted into: the names it defines, as (name, sheet), and the name of
    /// the sheet.
    defined: &'a [(&'a str, Option<usize>)],
    dest: usize,
    dest_name: &'a str,
    rows: i64,
    columns: i64,
    /// The paste is a cut in the workbook the cells come from: the references outside the block
    /// keep reading what they read, and no error is possible.
    keep: bool,
}

impl Carry<'_> {
    /// The reference as it reads in the other workbook: one that covers only cells of the block
    /// follows them, absolute marks included, and names the sheet they go to when it names one;
    /// the others move as in a copy, unless they name a sheet. When `keep` is set the others
    /// keep reading the cells they read, naming the sheet the cells came from if the block goes
    /// to another one.
    fn reference(&self, reference: &Cells) -> Result<Option<Kind>, Error> {
        let origin = &self.held.origin;
        // A sheet that the workbook of the cells does not have makes the reference an error
        // there, as it does in the oracle, which writes the error to the other document.
        let Some(resolved) = resolve(reference, self.sheets, origin.sheet) else {
            return Ok(if self.keep {
                None
            } else {
                Some(Kind::ReferenceError(None))
            });
        };
        let inside = resolved.sheets == (origin.sheet, origin.sheet)
            && (self.held.first.row..=self.held.last.row).contains(&resolved.rows.0)
            && (self.held.first.row..=self.held.last.row).contains(&resolved.rows.1)
            && (self.held.first.col..=self.held.last.col).contains(&resolved.columns.0)
            && (self.held.first.col..=self.held.last.col).contains(&resolved.columns.1);
        if inside {
            return Ok(Some(Kind::Reference(Cells {
                sheets: reference.sheets.as_ref().map(|written| Sheets {
                    first: self.dest_name.to_owned(),
                    last: None,
                    repeated: written.repeated,
                    first_relative: written.first_relative,
                    last_relative: false,
                }),
                area: followed_area(reference.area, self.rows, self.columns)?,
            })));
        }
        if self.keep {
            // With the sheet of the cells deleted, the place it had is that of the sheet after it,
            // which the oracle reads there; past the last sheet there is none.
            let Some(source) = origin.sheets.get(origin.sheet) else {
                let lost = reference.sheets.is_none();
                return Ok(lost.then_some(Kind::ReferenceError(None)));
            };
            let leaves_sheet = !is_same_name(source, self.dest_name);
            return Ok((reference.sheets.is_none() && leaves_sheet).then(|| {
                Kind::Reference(Cells {
                    sheets: Some(Sheets {
                        first: source.clone(),
                        last: None,
                        repeated: false,
                        first_relative: false,
                        last_relative: false,
                    }),
                    area: reference.area,
                })
            }));
        }
        if reference.sheets.is_some() {
            return Err(Error::ExternalReference);
        }
        let alone = Expr {
            before: String::new(),
            kind: Kind::Reference(reference.clone()),
        };
        Ok(Some(shift_formula(&alone, self.rows, self.columns).kind))
    }

    fn leaf(&self, leaf: &Kind) -> Result<Option<Kind>, Error> {
        match leaf {
            Kind::Reference(reference) => self.reference(reference),
            Kind::Name {
                text,
                defined: true,
            } if !self.keep && find_name(text, self.dest, self.defined).is_none() => {
                Err(Error::ExternalReference)
            }
            _ => Ok(None),
        }
    }
}

/// The block of `held` as it is written in `workbook`. When `keep` is set the workbook is the one
/// the cells were cut from, which has changed since: the block keeps the styles and the references
/// it had, and no formula of the workbook is rewritten. Otherwise the workbook is another one,
/// and the styles stay behind because its package does not number them as the source does.
fn carried_block(
    held: &Held,
    workbook: &Workbook,
    (dest, dest_name): (usize, &str),
    rows: i64,
    columns: i64,
    keep: bool,
) -> Result<Block, Error> {
    let origin = &held.origin;
    let sheets: Vec<&str> = origin.sheets.iter().map(String::as_str).collect();
    let source_names: Vec<&str> = origin.names.iter().map(String::as_str).collect();
    let defined: Vec<(&str, Option<usize>)> = workbook
        .names()
        .iter()
        .map(|name| (name.name.as_str(), name.scope))
        .collect();
    let carry = Carry {
        held,
        sheets: &sheets,
        defined: &defined,
        dest,
        dest_name,
        rows,
        columns,
        keep,
    };
    let to = dialect(workbook);
    let rewrite = |text: &str| -> Result<String, Error> {
        let Some(expression) = body(origin.dialect, text).and_then(|source| {
            parse_as_loaded(
                source,
                origin.dialect,
                Context {
                    names: &source_names,
                    sheets: Some(&sheets),
                },
            )
            .ok()
        }) else {
            return Ok(text.to_owned());
        };
        let carried = map_leaves(&expression, &mut |leaf| carry.leaf(leaf))?;
        Ok(text_of(to, &carried))
    };
    let mut block = moved_block(&held.block, rows, columns, &rewrite)?;
    if !keep {
        block.styles.clear();
    }
    Ok(block)
}

/// Pastes the clipboard with its first cell at the first cell of `target`, which can be in any
/// sheet of any workbook. The cells it covers are replaced, the empty ones of the clipboard
/// included.
///
/// In the workbook the cells were taken from, what was copied keeps its formulas as they read
/// from the new place (references that are not absolute move with the cells), and what was cut
/// keeps the references it had while the formulas that read the cells follow them. In another
/// workbook the formulas of the cells read from the new place, the references to cells of the
/// block follow them, and nothing of the workbook the cells come from changes; the styles are not
/// written. Whatever was cut is a copy after its first paste. An empty clipboard pastes nothing.
///
/// # Errors
///
/// [`Error::PasteOutOfRange`] when the cells do not fit the sheet from the first cell of `target`,
/// [`Error::NoSuchSheet`] for the sheet of `target`,
/// [`Error::NoSuchName`] and [`Error::NotARange`] for a defined name, [`Error::SharedFormula`]
/// when a shared formula cannot be read, [`Error::ExternalReference`] when a formula pasted into another
/// workbook reads a sheet, or a defined name that the workbook lacks, outside the block, and
/// [`Error::Limit`] when a text does not fit the tables. The workbook holds what it held, except
/// that when a paste that makes no formula follow fails while writing, the sheet pasted into may
/// have its shared formulas written out as the text they stand for, which is the same content; a
/// paste that makes the formulas follow a cut puts back a copy of the workbook.
pub(crate) fn paste(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    target: &Reference,
) -> Result<bool, Error> {
    let done = arrays::ignore_array_cut(paste_cells(workbook, clipboard, target))?;
    Ok(done.is_some())
}

fn paste_cells(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    target: &Reference,
) -> Result<(), Error> {
    if let Some(held) = clipboard.held()
        && held.cut
        && held.origin.workbook == workbook.identity()
        && !(held.frame.is_empty() && held.notes.is_empty())
        && let Some((sheet, ..)) = located(workbook, target)?
        && unframed(workbook, index_of(workbook, &sheet)?)
    {
        return Err(Error::UnsupportedPaste);
    }
    let tiles = match clipboard.held() {
        Some(held) => tiles_over(workbook, &held, target)?,
        None => None,
    };
    // Read before the paste writes anything, which changes what it compares.
    let intact = pending_cut(workbook, clipboard);
    let held = clipboard.held();
    let mut changed = Some(Vec::new());
    let Some(tiles) = tiles else {
        paste_clipped(workbook, clipboard, target, (None, None), &mut changed)?;
        mark_changed(workbook, changed);
        place_frame(workbook, held.as_deref(), target, &[None], intact)?;
        return place_notes(workbook, held.as_deref(), &[target], &[None], None);
    };
    // A paste that fails in a tile leaves the tiles before it written, and a cut that the first one
    // made a copy, so the workbook and the clipboard are put back.
    let backup = workbook.clone();
    let before = clipboard.held();
    let mut places = Vec::with_capacity(tiles.len());
    for (corner, clip) in &tiles {
        if let Err(error) = paste_clipped(
            workbook,
            clipboard,
            corner,
            (None, Some(*clip)),
            &mut changed,
        ) {
            workbook.restore(backup);
            clipboard.reinstate(before);
            return Err(error);
        }
        places.push(Some(*clip));
    }
    mark_changed(workbook, changed);
    let corners: Vec<&Reference> = tiles.iter().map(|(corner, _)| corner).collect();
    place_frames(workbook, held.as_deref(), &corners, &places, intact)?;
    place_notes(workbook, held.as_deref(), &corners, &places, None)
}

/// The notes of the cells that `areas` of the sheet at `index` take, at the positions that they
/// have in the block that the areas make.
fn taken_notes(workbook: &Workbook, index: usize, areas: &[Rectangle], beside: bool) -> Vec<Note> {
    let (mut down, mut right) = (0_u32, 0_u32);
    let mut found = Vec::new();
    for &(first, last) in areas {
        for mut note in notes::taken(workbook, index, (first, last)) {
            note.offset = (note.offset.0 + down, note.offset.1 + right);
            found.push(note);
        }
        if beside {
            right += last.col - first.col + 1;
        } else {
            down += last.row - first.row + 1;
        }
    }
    found
}

/// Replaces the notes of the cells that each paste of the clipboard covered, up to the cell that
/// clips it, by those of the cells it held. With `skip_empty` the cells under empty ones keep
/// theirs.
fn place_notes(
    workbook: &mut Workbook,
    held: Option<&Held>,
    targets: &[&Reference],
    clips: &[Option<CellPos>],
    special: Option<PasteSpecial>,
) -> Result<(), Error> {
    let Some(held) = held else {
        return Ok(());
    };
    let transpose = special.is_some_and(|chosen| chosen.transpose);
    let skip_empty = special.is_some_and(|chosen| chosen.skip_empty);
    let turned = |(down, right): (u32, u32)| {
        if transpose {
            (right, down)
        } else {
            (down, right)
        }
    };
    let (rows, columns) = turned((
        held.last.row - held.first.row,
        held.last.col - held.first.col,
    ));
    let filled: HashSet<(u32, u32)> = if skip_empty {
        held.block
            .cells
            .iter()
            .map(|(pos, _)| turned((pos.row - held.first.row, pos.col - held.first.col)))
            .collect()
    } else {
        HashSet::new()
    };
    // The places of a repeated paste cover one rectangle, on one sheet, so the notes under all of
    // them go at once.
    let mut dest = None;
    let mut bounds: Option<(CellPos, CellPos)> = None;
    let mut corners = Vec::with_capacity(targets.len());
    for (target, clip) in targets.iter().zip(clips) {
        let Some((sheet, corner, _)) = located(workbook, target)? else {
            continue;
        };
        dest = Some(index_of(workbook, &sheet)?);
        let mut end = CellPos {
            row: (corner.row + rows).min(MAX_ROWS - 1),
            col: (corner.col + columns).min(MAX_COLS - 1),
        };
        if let Some(clip) = clip {
            end.row = end.row.min(clip.row);
            end.col = end.col.min(clip.col);
        }
        let (first, last) = bounds.get_or_insert((corner, end));
        first.row = first.row.min(corner.row);
        first.col = first.col.min(corner.col);
        last.row = last.row.max(end.row);
        last.col = last.col.max(end.col);
        corners.push((corner, end));
    }
    let (Some(dest), Some((first, last))) = (dest, bounds) else {
        return Ok(());
    };
    let taken = |offset| !skip_empty || filled.contains(&offset);
    notes::remove(workbook, dest, &|row, col| {
        (first.row..=last.row).contains(&row)
            && (first.col..=last.col).contains(&col)
            && taken((
                (row - first.row) % (rows + 1),
                (col - first.col) % (columns + 1),
            ))
    });
    let mut placed: Vec<(&Note, (u32, u32))> = Vec::new();
    for (corner, end) in corners {
        placed.extend(held.notes.iter().filter_map(|note| {
            let offset = turned(note.offset);
            let at = (corner.row + offset.0, corner.col + offset.1);
            (at.0 <= end.row && at.1 <= end.col && taken(offset)).then_some((note, at))
        }));
    }
    put_notes(workbook, dest, &placed)
}

/// Puts `notes` on the sheet at `index`, giving it a part and a drawing for them when it has none.
pub(crate) fn put_notes(
    workbook: &mut Workbook,
    index: usize,
    placed: &[(&Note, (u32, u32))],
) -> Result<(), Error> {
    if !notes::in_package(workbook) {
        for &(note, (row, col)) in placed {
            workbook.set_note(index, CellPos { row, col }, Some(note.to_model()));
        }
        return Ok(());
    }
    if placed.is_empty() {
        return Ok(());
    }
    frame_sheet(workbook, index)?;
    let Some(tail) = tail_of(workbook, index) else {
        return Ok(());
    };
    let drawing = tail
        .find("<legacyDrawing r:id=\"")
        .and_then(|at| sheetrs_core::markup::attribute(&tail[at..], "r:id"))
        .map(|(id, _)| id.to_owned());
    if let Some(id) = notes::place(workbook, index, drawing.as_deref(), placed) {
        declare_relationships(workbook, index)?;
        let after = frame_cells::with_notes_drawing(&tail, &id);
        set_tail(workbook, index, &tail, after)?;
    }
    Ok(())
}

/// The index that the sheet the cells were taken from has in `workbook`, the workbook they were
/// taken from.
fn source_sheet(held: &Held, workbook: &Workbook) -> Option<usize> {
    let name = held.origin.source.as_ref()?;
    workbook.find_sheet_position(name)
}

/// Whether the sheet at `index` has no part in the package of the workbook and cannot be given
/// one for what is around the cells (see [`frame_sheet`]).
fn unframed(workbook: &Workbook, index: usize) -> bool {
    workbook.opaque().is_some()
        && workbook.sheets().nth(index).is_some_and(|view| {
            view.opaque().is_none()
                && (!view.validations().is_empty() || view.autofilter().is_some())
        })
}

/// Places what the XML around the cells ties to the cells of the clipboard where one paste put them.
fn place_frame(
    workbook: &mut Workbook,
    held: Option<&Held>,
    target: &Reference,
    clips: &[Option<CellPos>],
    intact: bool,
) -> Result<(), Error> {
    place_frames(workbook, held, &[target], clips, intact)
}

/// How a cut moves its cells from the sheet at `from_sheet` to `corner` of the sheet at `dest`.
fn relocation(held: &Held, from_sheet: usize, dest: usize, corner: CellPos) -> Relocation {
    Relocation {
        from_sheet,
        rows: (held.first.row, held.last.row),
        columns: (held.first.col, held.last.col),
        to_sheet: dest,
        down: i64::from(corner.row) - i64::from(held.first.row),
        right: i64::from(corner.col) - i64::from(held.first.col),
    }
}

/// Places the validations and merged areas of the model that the clipboard holds in `places` of the
/// sheet at `dest`. Only cells of the same workbook carry them; what a paste covers loses its
/// validations in any case.
fn place_rules(
    workbook: &mut Workbook,
    held: &Held,
    (carried, intact): (bool, bool),
    dest: usize,
    places: &[(CellPos, CellPos)],
) -> Result<(), Error> {
    let cut = source_sheet(held, workbook)
        .filter(|_| carried && held.cut)
        .zip(places.first())
        .map(|(from_sheet, &(corner, _))| (relocation(held, from_sheet, dest, corner), intact));
    let rules = if carried {
        rules::put_merges(workbook, &held.merges, dest, places)?;
        held.rules.clone()
    } else {
        rules::Rules::default()
    };
    // The formulas of the formats of a cut within the sheet follow the cells it moves, the others
    // move with their cells.
    let moves_within = cut
        .as_ref()
        .is_some_and(|(moved, _)| moved.from_sheet == dest);
    let mut rules = rules;
    // First the validations, which move the carried formulas and those of the workbook.
    rules::put(workbook, &mut rules, dest, places, cut)?;
    let formats = with_shift(workbook, |shift| {
        let held = workbook.sheets().nth(dest)?.conditional_formats();
        let kept = |text: &str, _: i64, _: i64| text.to_owned();
        let carried: &frame_cells::Shift<'_> = if moves_within { &kept } else { shift };
        rules::formats_placed(
            held,
            &rules,
            (places, rules::bounds(places)?),
            shift,
            carried,
        )
    });
    if let Some(formats) = formats {
        workbook.set_conditional_formats(dest, formats)?;
    }
    Ok(())
}

/// Places what the XML around the cells ties to the cells of the clipboard in each place where they
/// were pasted: the corner of each target, up to the cell that clips it. Only a paste of one area in
/// the workbook the cells were taken from carries them, since the styles of conditional formats are
/// those of that package.
fn place_frames(
    workbook: &mut Workbook,
    held: Option<&Held>,
    targets: &[&Reference],
    clips: &[Option<CellPos>],
    intact: bool,
) -> Result<(), Error> {
    let Some(held) = held else {
        return Ok(());
    };
    // Cells of several areas or of another workbook carry nothing, but what they cover goes.
    let carried = !held.areas && held.origin.workbook == workbook.identity();
    let (rows, columns) = (
        held.last.row - held.first.row,
        held.last.col - held.first.col,
    );
    let source = source_sheet(held, workbook);
    let mut dest = None;
    let mut places = Vec::with_capacity(targets.len());
    for (target, clip) in targets.iter().zip(clips) {
        let Some((sheet, corner, _)) = located(workbook, target)? else {
            continue;
        };
        dest = Some(index_of(workbook, &sheet)?);
        let mut end = CellPos {
            row: (corner.row + rows).min(MAX_ROWS - 1),
            col: (corner.col + columns).min(MAX_COLS - 1),
        };
        if let Some(clip) = clip {
            end.row = end.row.min(clip.row);
            end.col = end.col.min(clip.col);
        }
        places.push((corner, end));
    }
    let Some(dest) = dest else {
        return Ok(());
    };
    frame::unfold_validations(workbook)?;
    // Framed before the validations are placed: a sheet without a part that already holds
    // validations of the model is refused one.
    if carried && !held.frame.is_empty() {
        frame_sheet(workbook, dest)?;
    }
    place_rules(workbook, held, (carried, intact), dest, &places)?;
    if let Some(from) = source.filter(|_| carried && held.cut && intact)
        && let Some(&(corner, _)) = places.first()
    {
        tables::move_with_cut(workbook, (from, (held.first, held.last)), (dest, corner));
    }
    let Some(tail) = tail_of(workbook, dest) else {
        return Ok(());
    };
    let Some(&(corner, _)) = places.first() else {
        return Ok(());
    };
    let dialect = dialect(workbook);
    let mut frame = if carried {
        held.frame.clone()
    } else {
        FrameCells::default()
    };
    let mut relationships = None;
    if source != Some(dest) {
        let empty = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships \
                     xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>";
        let held_here = relationships_of(workbook, dest).unwrap_or_else(|| empty.to_owned());
        relationships = frame.relate(&held_here);
    }
    // The references of a conditional format or a validation to the cells that a cut moves in the
    // same sheet go with them, and the others stay.
    let cut_from = source.filter(|source| carried && held.cut && *source == dest);
    if let Some(from_sheet) = cut_from {
        let names = name_texts(workbook);
        let name_refs: Vec<&str> = names.iter().map(String::as_str).collect();
        let sheet_refs: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
        let context = Context {
            names: &name_refs,
            sheets: Some(&sheet_refs),
        };
        let moved = relocation(held, from_sheet, dest, corner);
        frame.rewrite_rules(&|text| {
            parse_as_loaded(text, dialect, context).map_or_else(
                |_| text.to_owned(),
                |expression| {
                    let after = relocate(&expression, &sheet_refs, moved.from_sheet, dest, moved);
                    if after == expression {
                        text.to_owned()
                    } else {
                        print(&after, dialect)
                    }
                },
            )
        });
    }
    let after = with_shift(workbook, |shift| {
        let kept = |text: &str, _: i64, _: i64| text.to_owned();
        let formats: &frame_cells::Shift<'_> = if cut_from.is_some() { &kept } else { shift };
        frame.place(&tail, held.first, &places, (shift, formats))
    });
    if let Some(relationships) = relationships {
        set_relationships(workbook, dest, relationships);
    }
    if frame.names_relationships() {
        declare_relationships(workbook, dest)?;
    }
    set_tail(workbook, dest, &tail, after)
}

/// The places that a repeated paste takes: four whole columns of one cell.
const MAX_PLACES: u64 = 4 * MAX_ROWS as u64;

/// The places where the clipboard is pasted when the target is a range larger than it in a
/// direction, each as the reference of its first cell and the last cell that it may write: the
/// cells repeat over the range from its first cell, the last repeat is cut at the edge of the
/// range, and in a direction where the range is not larger the cells are pasted whole. A cut
/// goes in its first place and is a copy for the others. `None` when the cells are pasted once, at
/// the first cell of the target: cells of several areas, and a target that is not larger than the
/// cells in any direction. Whole rows are refused ([`Error::PasteOutOfRange`]) in a range of several
/// columns that is not whole, and whole columns in one of several rows.
fn tiles_over(
    workbook: &Workbook,
    held: &Held,
    target: &Reference,
) -> Result<Option<Vec<(Reference, CellPos)>>, Error> {
    if held.areas {
        return Ok(None);
    }
    let Some((sheet, first, last)) = located(workbook, target)? else {
        return Ok(None);
    };
    let whole_rows = held.first.col == 0 && held.last.col + 1 == MAX_COLS;
    let whole_columns = held.first.row == 0 && held.last.row + 1 == MAX_ROWS;
    // Whole rows go in a range of one column or of whole rows, and whole columns in a range of one
    // row or of whole columns.
    let in_one_line = |from: u32, to: u32, count: u32| from == to || to - from + 1 == count;
    if whole_rows != whole_columns
        && (whole_rows && !in_one_line(first.col, last.col, MAX_COLS)
            || whole_columns && !in_one_line(first.row, last.row, MAX_ROWS))
    {
        return Err(Error::PasteOutOfRange);
    }
    let (height, width) = (
        held.last.row - held.first.row + 1,
        held.last.col - held.first.col + 1,
    );
    let (taller, wider) = (
        last.row - first.row >= height,
        last.col - first.col >= width,
    );
    if !taller && !wider {
        return Ok(None);
    }
    let repeats = |from: u32, to: u32, size: u32, repeated: bool| -> u64 {
        if repeated {
            u64::from(to - from) / u64::from(size) + 1
        } else {
            1
        }
    };
    // Every repeat writes the cells that the clipboard holds, so what the repeats write stops at the
    // cells that the store takes.
    let written = repeats(first.row, last.row, height, taller)
        * repeats(first.col, last.col, width, wider)
        * (held.block.cells.len()
            + held.notes.len()
            // The XML around the cells and the model tell of the same merged areas and rules.
            + held.frame.len().max(held.merges.len() + held.rules.len()))
        .max(1) as u64;
    // Each repeat is also a paste of its own, which holds its place until the end.
    let places =
        repeats(first.row, last.row, height, taller) * repeats(first.col, last.col, width, wider);
    if written > max_array_cells() || places > MAX_PLACES {
        return Err(Error::UnsupportedPaste);
    }
    let starts = |from: u32, to: u32, size: u32, repeated: bool| -> Vec<u32> {
        if repeated {
            (from..=to).step_by(size as usize).collect()
        } else {
            vec![from]
        }
    };
    let mut tiles = Vec::new();
    for row in starts(first.row, last.row, height, taller) {
        for col in starts(first.col, last.col, width, wider) {
            let corner = CellPos { row, col };
            let clip = CellPos {
                row: if taller {
                    (row + height - 1).min(last.row)
                } else {
                    row + height - 1
                },
                col: if wider {
                    (col + width - 1).min(last.col)
                } else {
                    col + width - 1
                },
            };
            let at = CellsRef {
                sheet: sheet.clone(),
                first: corner,
                last: corner,
            };
            tiles.push((Reference::from(at), clip));
        }
    }
    Ok(Some(tiles))
}

/// What a special paste writes of the cells on the clipboard, as a set of the kinds of content it
/// takes: [`STRINGS`](Self::STRINGS), [`NUMBERS`](Self::NUMBERS), [`DATES`](Self::DATES),
/// [`FORMULAS`](Self::FORMULAS), [`FORMATS`](Self::FORMATS) and [`NOTES`](Self::NOTES), joined
/// with `|`.
///
/// The cells that the paste covers lose what is of a kind it takes, whatever the clipboard has
/// there, and their formulas when it takes any kind of content.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PasteWhat(u8);

impl PasteWhat {
    /// Nothing.
    pub const NOTHING: Self = Self(0);
    /// Cells whose value is a text, constant or the result of a formula.
    pub const STRINGS: Self = Self(1);
    /// Cells whose value is a number, a boolean or an error, constant or the result of a formula,
    /// without a number format of dates or times.
    pub const NUMBERS: Self = Self(2);
    /// The formulas of the cells that have one; without it they are written as their values.
    pub const FORMULAS: Self = Self(4);
    /// The styles of the cells.
    pub const FORMATS: Self = Self(8);
    /// Cells whose value is a number with a number format of dates or times.
    pub const DATES: Self = Self(16);
    /// The notes of the cells.
    pub const NOTES: Self = Self(32);
    /// Everything, as `Paste` writes it.
    pub const ALL: Self = Self(63);

    /// Whether every kind of `other` is taken.
    #[must_use]
    pub const fn contains(self, other: Self) -> bool {
        self.0 & other.0 == other.0
    }

    /// Whether it takes any kind of content of the cells, which the formats and the notes are not.
    fn takes_content(self) -> bool {
        self.0 & !(Self::FORMATS.0 | Self::NOTES.0) != 0
    }

    /// Whether it takes a value that is not a formula it takes: `dated` tells a number with a
    /// format of dates or times.
    fn takes(self, value: &Value, dated: bool) -> bool {
        self.contains(match value {
            Value::Text(_) => Self::STRINGS,
            _ if dated => Self::DATES,
            _ => Self::NUMBERS,
        })
    }
}

impl std::ops::BitOr for PasteWhat {
    type Output = Self;

    fn bitor(self, other: Self) -> Self {
        Self(self.0 | other.0)
    }
}

/// The operation of a special paste: what is pasted is combined with what the cell holds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PasteOperation {
    /// The cell plus what is pasted.
    Add,
    /// The cell minus what is pasted.
    Subtract,
    /// The cell times what is pasted.
    Multiply,
    /// The cell divided by what is pasted.
    Divide,
}

impl PasteOperation {
    fn symbol(self) -> char {
        match self {
            Self::Add => '+',
            Self::Subtract => '-',
            Self::Multiply => '*',
            Self::Divide => '/',
        }
    }

    /// The result of the operation over two numbers; `None` is the error `#VALUE!` that a
    /// division by zero gives.
    fn apply(self, cell: f64, pasted: f64) -> Option<f64> {
        match self {
            Self::Add => Some(cell + pasted),
            Self::Subtract => Some(cell - pasted),
            Self::Multiply => Some(cell * pasted),
            Self::Divide => (pasted != 0.0).then_some(cell / pasted),
        }
    }
}

/// Where the cells that a special paste covers go to make room for it: they are pushed away from
/// the first cell of the paste, and the cells that stay are only the ones that the paste does not
/// reach.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PasteShift {
    /// The cells below the paste, in its columns, move down by its height.
    Down,
    /// The cells to the right of the paste, in its rows, move right by its width.
    Right,
}

/// The options of a special paste, those of the Paste Special dialog. The default takes every
/// content, format and note, with no operation, transposition or shift; unlike `Paste`, a special
/// paste carries no column widths or row heights.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PasteSpecial {
    /// What is written.
    pub what: PasteWhat,
    /// How what is pasted combines with what the cell holds, when it does; with an operation
    /// `what` has to take strings, numbers and formulas.
    pub operation: Option<PasteOperation>,
    /// Whether the empty cells of the clipboard are skipped. An operation ignores it.
    pub skip_empty: bool,
    /// Whether rows and columns of what is pasted are exchanged.
    pub transpose: bool,
    /// Where the cells that the paste covers go, when they are pushed away instead of being
    /// replaced; the formulas of the workbook must not read the cells that move.
    pub shift: Option<PasteShift>,
}

impl Default for PasteSpecial {
    fn default() -> Self {
        Self {
            what: PasteWhat::ALL,
            operation: None,
            skip_empty: false,
            transpose: false,
            shift: None,
        }
    }
}

impl PasteSpecial {
    /// Whether it writes what a paste writes.
    fn is_plain(self) -> bool {
        self.what == PasteWhat::ALL && !self.skip_empty && !self.needs_own_copy()
    }

    /// Whether it needs the clipboard to come from a copy in the same workbook: what it does with
    /// the cells that stay, and with the formulas of another place, is measured only for that.
    fn needs_own_copy(self) -> bool {
        self.operation.is_some() || self.transpose || self.shift.is_some()
    }
}

/// A number as it is written in a formula, when it is written the same in every dialect: at most
/// fifteen significant digits and no exponent.
fn number_text(number: f64) -> Result<String, Error> {
    let text = format!("{number}");
    let digits = text
        .chars()
        .filter(char::is_ascii_digit)
        .skip_while(|digit| *digit == '0')
        .count();
    let plain = number == 0.0 || (1e-7..1e15).contains(&number.abs());
    if number.is_finite() && plain && digits <= 15 {
        Ok(text)
    } else {
        Err(Error::UnsupportedPaste)
    }
}

/// What a cell holds, as far as an operation tells apart.
enum Content<'a> {
    Empty,
    Number(f64),
    Text,
    Formula(&'a str),
}

fn content(dialect: Dialect, cell: Option<&Cell>) -> Result<Content<'_>, Error> {
    let Some(cell) = cell else {
        return Ok(Content::Empty);
    };
    match (&cell.formula, &cell.value) {
        (Some(Formula::Text(text)), _) => body(dialect, text)
            .map(Content::Formula)
            .ok_or(Error::UnsupportedPaste),
        (Some(_), _) | (None, Value::Bool(_) | Value::Error(_) | Value::EmptyResult) => {
            Err(Error::UnsupportedPaste)
        }
        (None, Value::Empty) => Ok(Content::Empty),
        (None, Value::Number(number)) => Ok(Content::Number(*number)),
        (None, Value::Text(_)) => Ok(Content::Text),
    }
}

/// The cell that an operation leaves where the clipboard has `pasted` and the sheet has `cell`;
/// `None` when it leaves the cell as it is.
fn operated(
    (operation, dialect): (PasteOperation, Dialect),
    cell: Option<&Cell>,
    pasted: Option<&Cell>,
) -> Result<Option<Cell>, Error> {
    let symbol = operation.symbol();
    let formula = |text: String| {
        Some(Cell {
            value: Value::Empty,
            formula: Some(Formula::Text(match dialect {
                Dialect::Ooxml => text,
                Dialect::OpenFormula => format!("of:={text}"),
            })),
            stale: true,
        })
    };
    let number = |value: Option<f64>| {
        let value = match value {
            Some(result) if result.is_finite() => Value::Number(result),
            Some(_) => return Err(Error::UnsupportedPaste),
            None => Value::Error(ErrorKind::Value),
        };
        Ok(Some(Cell {
            value,
            formula: None,
            stale: false,
        }))
    };
    match (content(dialect, pasted)?, content(dialect, cell)?) {
        (Content::Empty, Content::Empty | Content::Formula(_) | Content::Text)
        | (Content::Text, Content::Number(_) | Content::Formula(_) | Content::Text)
        | (Content::Number(_) | Content::Formula(_), Content::Text) => Ok(None),
        (Content::Empty, Content::Number(held)) => number(operation.apply(held, 0.0)),
        (Content::Text, Content::Empty) => Ok(pasted.cloned()),
        (Content::Number(value), Content::Empty) => number(operation.apply(0.0, value)),
        (Content::Number(value), Content::Number(held)) => number(operation.apply(held, value)),
        (Content::Number(value), Content::Formula(held)) => {
            Ok(formula(format!("({held}){symbol}{}", number_text(value)?)))
        }
        (Content::Formula(text), Content::Empty) => Ok(formula(format!("({text}){symbol}0"))),
        (Content::Formula(text), Content::Number(held)) => {
            Ok(formula(format!("{}{symbol}({text})", number_text(held)?)))
        }
        (Content::Formula(text), Content::Formula(held)) => {
            Ok(formula(format!("({held}){symbol}({text})")))
        }
    }
}

/// Which cells have a number format of dates or times, by their place in the sheet pasted into.
#[derive(Clone, Copy)]
struct Dated<'a> {
    /// The cells that the sheet holds.
    held: &'a dyn Fn(CellPos) -> bool,
    /// The cells that are pasted.
    pasted: &'a dyn Fn(CellPos) -> bool,
}

/// The block that a special paste writes: what the clipboard holds where `special` takes it,
/// combined with what the cells hold now where it has an operation, and what the cells hold now
/// everywhere else.
fn special_block(
    current: Block,
    block: Block,
    special: PasteSpecial,
    dialect: Dialect,
    dated: Dated<'_>,
) -> Result<Block, Error> {
    let PasteSpecial {
        what,
        skip_empty,
        operation,
        ..
    } = special;
    if !current.arrays.is_empty() || !block.arrays.is_empty() {
        return Err(Error::UnsupportedPaste);
    }
    let held: std::collections::BTreeMap<CellPos, Cell> = block.cells.iter().cloned().collect();
    let mut cells: std::collections::BTreeMap<CellPos, (Cell, bool)> = current
        .cells
        .iter()
        .cloned()
        .map(|(pos, cell)| (pos, (cell, false)))
        .collect();
    if let Some(operation) = operation {
        // Only the paste of everything that a cell can hold is measured with an operation.
        let values = PasteWhat::STRINGS | PasteWhat::NUMBERS | PasteWhat::FORMULAS;
        if !what.contains(values) {
            return Err(Error::UnsupportedPaste);
        }
        let positions: std::collections::BTreeSet<CellPos> =
            held.keys().chain(cells.keys()).copied().collect();
        for pos in positions {
            let result = operated(
                (operation, dialect),
                cells.get(&pos).map(|(cell, _)| cell),
                held.get(&pos),
            )?;
            if let Some(cell) = result {
                cells.insert(pos, (cell, true));
            }
        }
    } else {
        // What the cells hold of a kind that is taken goes first, and their formulas with any.
        if what.takes_content() {
            cells.retain(|pos, (cell, _)| {
                let lost = cell.formula.is_some() || what.takes(&cell.value, (dated.held)(*pos));
                !lost || (skip_empty && !held.contains_key(pos))
            });
        }
        for (pos, cell) in &held {
            let written = if cell.formula.is_some() && what.contains(PasteWhat::FORMULAS) {
                Some(cell.clone())
            } else if what.takes(&cell.value, (dated.pasted)(*pos)) {
                Some(Cell {
                    formula: None,
                    stale: false,
                    ..cell.clone()
                })
            } else {
                None
            };
            if let Some(written) = written {
                cells.insert(*pos, (written, true));
            }
        }
    }
    let kept = |pos: &CellPos| cells.get(pos).is_some_and(|(_, pasted)| !pasted);
    let pasted = |pos: &CellPos| cells.get(pos).is_some_and(|(_, pasted)| *pasted);
    let mut rich: Vec<(CellPos, String, String)> = current
        .rich
        .iter()
        .filter(|(pos, _, _)| kept(pos))
        .cloned()
        .collect();
    rich.extend(block.rich.iter().filter(|(pos, _, _)| pasted(pos)).cloned());
    Ok(Block {
        cells: cells
            .into_iter()
            .map(|(pos, (cell, _))| (pos, cell))
            .collect(),
        styles: match what.contains(PasteWhat::FORMATS) {
            // The cells under empty ones keep their format too, but with an operation.
            true if skip_empty && operation.is_none() => {
                merged_styles(&current.styles, &block.styles, &held)
            }
            true => block.styles,
            false => current.styles,
        },
        rich,
        arrays: Vec::new(),
    })
}

/// The styles of `under` outside the cells of `held` and those of `over` in them.
fn merged_styles(
    under: &[StyleRun],
    over: &[StyleRun],
    held: &std::collections::BTreeMap<CellPos, Cell>,
) -> Vec<StyleRun> {
    let mut rows: std::collections::BTreeMap<u32, std::collections::BTreeSet<u32>> =
        std::collections::BTreeMap::new();
    for pos in held.keys() {
        rows.entry(pos.col).or_default().insert(pos.row);
    }
    let mut merged = Vec::new();
    for run in under {
        let mut next = run.first;
        for &row in rows
            .get(&run.col)
            .into_iter()
            .flat_map(|found| found.range(run.first..=run.last))
        {
            if row > next {
                merged.push(StyleRun {
                    first: next,
                    last: row - 1,
                    ..*run
                });
            }
            next = row + 1;
        }
        if next <= run.last {
            merged.push(StyleRun {
                first: next,
                ..*run
            });
        }
    }
    for run in over {
        for &row in rows
            .get(&run.col)
            .into_iter()
            .flat_map(|found| found.range(run.first..=run.last))
        {
            merged.push(StyleRun {
                first: row,
                last: row,
                ..*run
            });
        }
    }
    merged
}

/// The formula text of a cell that moved from `from` to `to` in a transposed paste. A reference
/// with both coordinates relative keeps its distance from the cell with rows and columns
/// exchanged; one with a single relative coordinate keeps that distance on its own axis, and the
/// absolute ones stay. Measured only for references to one cell and ranges with every
/// coordinate relative, on the same sheet.
fn transposed_text(
    dialect: Dialect,
    context: Context<'_>,
    text: &str,
    from: CellPos,
    to: CellPos,
) -> Result<String, Error> {
    let expression = body(dialect, text)
        .and_then(|source| parse_as_loaded(source, dialect, context).ok())
        .ok_or(Error::UnsupportedPaste)?;
    let moved = |axis: sheetrs_core::AxisRef, limit: u32, index: i64| {
        u32::try_from(index)
            .ok()
            .filter(|moved| *moved < limit)
            .map(|moved| sheetrs_core::AxisRef {
                index: moved,
                absolute: axis.absolute,
            })
            .ok_or(Error::PasteOutOfRange)
    };
    let distance = |index: u32, base: u32| i64::from(index) - i64::from(base);
    let cell_at = |cell: &sheetrs_formula::ast::Cell| {
        let (col, row) = match (cell.col.absolute, cell.row.absolute) {
            (true, true) => (cell.col, cell.row),
            (false, false) => (
                moved(
                    cell.col,
                    MAX_COLS,
                    i64::from(to.col) + distance(cell.row.index, from.row),
                )?,
                moved(
                    cell.row,
                    MAX_ROWS,
                    i64::from(to.row) + distance(cell.col.index, from.col),
                )?,
            ),
            (true, false) => (
                cell.col,
                moved(
                    cell.row,
                    MAX_ROWS,
                    i64::from(to.row) + distance(cell.row.index, from.row),
                )?,
            ),
            (false, true) => (
                moved(
                    cell.col,
                    MAX_COLS,
                    i64::from(to.col) + distance(cell.col.index, from.col),
                )?,
                cell.row,
            ),
        };
        Ok::<_, Error>(sheetrs_formula::ast::Cell { col, row })
    };
    let rewritten = map_leaves(&expression, &mut |leaf| match leaf {
        Kind::Reference(Cells {
            sheets: None,
            area: Area::Cell(cell),
        }) => Ok(Some(Kind::Reference(Cells {
            sheets: None,
            area: Area::Cell(cell_at(cell)?),
        }))),
        // A range is measured only with every coordinate relative.
        Kind::Reference(Cells {
            sheets: None,
            area: Area::Range(a, b),
        }) if ![a, b]
            .iter()
            .any(|cell| cell.col.absolute || cell.row.absolute) =>
        {
            Ok(Some(Kind::Reference(Cells {
                sheets: None,
                area: Area::Range(cell_at(a)?, cell_at(b)?),
            })))
        }
        Kind::Reference(_) => Err(Error::UnsupportedPaste),
        _ => Ok(None),
    })?;
    Ok(text_of(dialect, &rewritten))
}

/// The block that the clipboard holds with rows and columns exchanged, its first cell at `corner`.
fn transposed_block(
    held: &Held,
    corner: CellPos,
    dialect: Dialect,
    context: Context<'_>,
) -> Result<Block, Error> {
    if !held.block.arrays.is_empty() {
        return Err(Error::UnsupportedPaste);
    }
    let to = |pos: CellPos| CellPos {
        row: corner.row + (pos.col - held.first.col),
        col: corner.col + (pos.row - held.first.row),
    };
    let mut block = Block::default();
    for (pos, cell) in &held.block.cells {
        let formula = match &cell.formula {
            Some(Formula::Text(text)) => Some(Formula::Text(transposed_text(
                dialect,
                context,
                text,
                *pos,
                to(*pos),
            )?)),
            other => other.clone(),
        };
        block.cells.push((
            to(*pos),
            Cell {
                value: cell.value.clone(),
                formula,
                stale: cell.stale || cell.formula.is_some(),
            },
        ));
    }
    for run in &held.block.styles {
        for row in run.first..=run.last {
            let at = to(CellPos { row, col: run.col });
            block.styles.push(StyleRun {
                col: at.col,
                first: at.row,
                last: at.row,
                style: run.style,
            });
        }
    }
    for (pos, plain, formatted) in &held.block.rich {
        block
            .rich
            .push((to(*pos), plain.clone(), formatted.clone()));
    }
    block.styles.sort_by_key(|run| (run.col, run.first));
    Ok(block)
}

/// Whether a shift of the cells of `region` in the sheet at index `dest` leaves every formula of
/// the workbook as it is: the workbook defines no name, no formula lies in the region, and none
/// reads a cell of it, so that nothing has to follow the cells that move.
fn shift_leaves_formulas(
    workbook: &Workbook,
    dialect: Dialect,
    context: Context<'_>,
    dest: usize,
    region: (CellPos, CellPos),
) -> bool {
    if !workbook.names().is_empty() {
        return false;
    }
    let (first, last) = region;
    let sheet_names: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let overlaps = |area: Area| {
        let (rows, cols) = match area {
            Area::Cell(cell) => (
                (cell.row.index, cell.row.index),
                (cell.col.index, cell.col.index),
            ),
            Area::Range(a, b) => (
                (a.row.index.min(b.row.index), a.row.index.max(b.row.index)),
                (a.col.index.min(b.col.index), a.col.index.max(b.col.index)),
            ),
            Area::Columns(a, b) => (
                (0, MAX_ROWS - 1),
                (a.index.min(b.index), a.index.max(b.index)),
            ),
            Area::Rows(a, b) => (
                (a.index.min(b.index), a.index.max(b.index)),
                (0, MAX_COLS - 1),
            ),
        };
        rows.0 <= last.row && first.row <= rows.1 && cols.0 <= last.col && first.col <= cols.1
    };
    for (index, view) in workbook.sheets().enumerate() {
        let mut reader = Reader::new(dialect, context);
        for (pos, cell) in view.cells_by_column() {
            let Some(formula) = cell.formula else {
                continue;
            };
            let inside = pos.row >= first.row
                && pos.row <= last.row
                && pos.col >= first.col
                && pos.col <= last.col;
            if index == dest && inside {
                return false;
            }
            let Some(expression) = reader.text(&view, pos, formula).and_then(|(text, _)| {
                parse_as_loaded(body(dialect, &text)?, dialect, context).ok()
            }) else {
                return false;
            };
            let mut reaches = false;
            sheetrs_formula::visit(&expression, &mut |kind| {
                let Kind::Reference(reference) = kind else {
                    return;
                };
                let on = match &reference.sheets {
                    None => Some(index),
                    Some(Sheets {
                        first, last: None, ..
                    }) => sheet_names
                        .iter()
                        .position(|name| is_same_name(name, first)),
                    Some(_) => Some(dest),
                };
                reaches |= on == Some(dest) && overlaps(reference.area);
            });
            if reaches {
                return false;
            }
        }
    }
    true
}

/// What the cells of the rectangle from `first` to `last` hold, `down` rows and `right` columns
/// further, as a block that makes room for a paste. A cell that would leave the sheet is
/// [`Error::PasteOutOfRange`]; the styles that reach the edge of the sheet are cut there.
fn pushed_block(
    view: &SheetView<'_>,
    (first, last): (CellPos, CellPos),
    (down, right): (u32, u32),
    reader: &mut Reader<'_>,
) -> Result<Block, Error> {
    let block = take_block(view, first, last, reader, false)?;
    let inside = |pos: CellPos| {
        let row = pos.row.checked_add(down).filter(|row| *row < MAX_ROWS);
        let col = pos.col.checked_add(right).filter(|col| *col < MAX_COLS);
        row.zip(col).map(|(row, col)| CellPos { row, col })
    };
    let mut pushed = Block::default();
    for (pos, cell) in block.cells {
        pushed
            .cells
            .push((inside(pos).ok_or(Error::PasteOutOfRange)?, cell));
    }
    for (pos, plain, formatted) in block.rich {
        pushed
            .rich
            .push((inside(pos).ok_or(Error::PasteOutOfRange)?, plain, formatted));
    }
    for run in block.styles {
        let col = run.col.checked_add(right).filter(|col| *col < MAX_COLS);
        let Some(col) = col else {
            continue;
        };
        let first = run.first.saturating_add(down);
        if first >= MAX_ROWS {
            continue;
        }
        pushed.styles.push(StyleRun {
            col,
            first,
            last: run.last.saturating_add(down).min(MAX_ROWS - 1),
            style: run.style,
        });
    }
    Ok(pushed)
}

/// The last cell of what the clipboard pastes with its first cell at `corner`, with rows and
/// columns exchanged when `transpose` is set.
fn pasted_end(
    held: &Held,
    corner: CellPos,
    transpose: bool,
    clip: Option<CellPos>,
) -> Result<CellPos, Error> {
    let (rows, cols) = (
        held.last.row - held.first.row,
        held.last.col - held.first.col,
    );
    let (rows, cols) = if transpose {
        (cols, rows)
    } else {
        (rows, cols)
    };
    let mut end_row = u64::from(corner.row) + u64::from(rows);
    let mut end_col = u64::from(corner.col) + u64::from(cols);
    if let Some(clip) = clip {
        end_row = end_row.min(u64::from(clip.row));
        end_col = end_col.min(u64::from(clip.col));
    }
    if end_row >= u64::from(MAX_ROWS) || end_col >= u64::from(MAX_COLS) {
        return Err(Error::PasteOutOfRange);
    }
    Ok(CellPos {
        row: u32::try_from(end_row).map_err(|_| Error::PasteOutOfRange)?,
        col: u32::try_from(end_col).map_err(|_| Error::PasteOutOfRange)?,
    })
}

/// Pastes as [`paste`] does, or, with `special`, only what it takes, and not the empty cells of
/// the clipboard when it says to skip them.
pub(crate) fn paste_with(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    target: &Reference,
    special: Option<PasteSpecial>,
) -> Result<bool, Error> {
    let done = arrays::ignore_array_cut(paste_special_cells(workbook, clipboard, target, special))?;
    Ok(done.is_some())
}

fn paste_special_cells(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    target: &Reference,
    special: Option<PasteSpecial>,
) -> Result<(), Error> {
    let held = clipboard.held();
    if special.is_some_and(|chosen| chosen.what.contains(PasteWhat::NOTES))
        && let Some(held) = &held
        && held.cut
        && !held.notes.is_empty()
        && held.origin.workbook == workbook.identity()
        && let Some((sheet, ..)) = located(workbook, target)?
        && unframed(workbook, index_of(workbook, &sheet)?)
    {
        return Err(Error::UnsupportedPaste);
    }
    let intact = pending_cut(workbook, clipboard);
    let mut changed = Some(Vec::new());
    paste_clipped(workbook, clipboard, target, (special, None), &mut changed)?;
    mark_changed(workbook, changed);
    // A special paste carries them only when it pastes everything as it is.
    if special.is_none_or(PasteSpecial::is_plain) {
        place_frame(workbook, held.as_deref(), target, &[None], intact)?;
    }
    // Cells that a shift moves keep their notes where they are, so a shifting paste places none.
    if special.is_none_or(|chosen| chosen.what.contains(PasteWhat::NOTES) && chosen.shift.is_none())
    {
        place_notes(workbook, held.as_deref(), &[target], &[None], special)?;
    }
    Ok(())
}

/// Pastes as [`paste_with`] does, and, with `clip`, only what falls on or before that cell of the
/// sheet: a cell of the block past it is not written and the rectangle that the paste replaces
/// ends there.
fn paste_clipped(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    target: &Reference,
    (special, clip): (Option<PasteSpecial>, Option<CellPos>),
    changed: &mut Changed,
) -> Result<(), Error> {
    let Some(held) = clipboard.held() else {
        return Ok(());
    };
    let Some((sheet, corner, _)) = located(workbook, target)? else {
        return Ok(());
    };
    let dest = index_of(workbook, &sheet)?;
    let transpose = special.is_some_and(|chosen| chosen.transpose);
    let end = pasted_end(&held, corner, transpose, clip)?;
    let rows = i64::from(corner.row) - i64::from(held.first.row);
    let columns = i64::from(corner.col) - i64::from(held.first.col);
    let view = workbook
        .sheets()
        .nth(dest)
        .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?;
    arrays::inside(&view, corner, end)?;
    let dest_name = view.name().to_owned();

    let dialect = dialect(workbook);
    let names = name_texts(workbook);
    let name_refs: Vec<&str> = names.iter().map(String::as_str).collect();
    let sheet_refs: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &name_refs,
        sheets: Some(&sheet_refs),
    };

    // The formulas of the workbook follow a cut only while the workbook is as the cut left it;
    // any other paste of a cut, and every paste in another workbook, writes a block that carries
    // what it reads.
    let same_workbook = held.origin.workbook == workbook.identity();
    // The sheet of the cells has its place now, which sheets added, moved or deleted change.
    let source = source_sheet(&held, workbook).filter(|_| same_workbook);
    let intact =
        source.is_some() && held.cut && held.fingerprint == Some(workbook.structure_fingerprint());
    refuse_unmeasured_special(&held, special, same_workbook)?;
    let (block, following) = if !same_workbook {
        (
            carried_block(&held, workbook, (dest, &dest_name), rows, columns, false)?,
            None,
        )
    } else if held.cut && !intact {
        (
            carried_block(&held, workbook, (dest, &dest_name), rows, columns, true)?,
            None,
        )
    } else if held.cut {
        let moved = Relocation {
            from_sheet: source.unwrap_or(dest),
            rows: (held.first.row, held.last.row),
            columns: (held.first.col, held.last.col),
            to_sheet: dest,
            down: rows,
            right: columns,
        };
        let following = find_followers(workbook, dialect, &name_refs, &sheet_refs, moved)?;
        let rewrite = |text: &str| {
            Ok(body(dialect, text)
                .and_then(|source| parse_as_loaded(source, dialect, context).ok())
                .map_or_else(
                    || text.to_owned(),
                    |expression| {
                        let after =
                            relocate(&expression, &sheet_refs, moved.from_sheet, dest, moved);
                        text_of(dialect, &after)
                    },
                ))
        };
        (
            moved_block(&held.block, rows, columns, &rewrite)?,
            Some(following),
        )
    } else {
        let copied = place_copy(
            &held,
            (dialect, &name_refs),
            (corner, transpose),
            (rows, columns),
        )?;
        (copied, None)
    };

    let block = match clip {
        Some(clip) => clipped_block(block, clip)?,
        None => block,
    };
    // What can fail from here on is a text that no longer fits the tables. A cut that makes the
    // formulas follow rewrites cells outside the destination first, so the workbook is put back
    // if a step fails. Any other paste only writes shared formulas out as the text they stand
    // for, which keeps the content, and then writes the block in one step that changes nothing
    // when it fails. The sizes of whole lines go last, and cannot fail.
    let (block, written_end) = match special {
        Some(chosen) => special_written(
            workbook,
            (dest, &sheet),
            (corner, end),
            (block, chosen),
            (dialect, context),
            &|pos| held.pastes_dated(pos, corner, chosen.transpose),
        )?,
        None => (block, end),
    };
    write_and_settle(
        workbook,
        clipboard,
        &held,
        following,
        (dest, corner, written_end),
        (&block, special, clip.is_none()),
        changed,
    )
}

/// The block of a copy of the same workbook placed with its first cell at `corner`, `rows` and
/// `columns` away from where it was taken, or with rows and columns exchanged when `transpose` is
/// set. Its formulas are read with `names` and the sheets they were copied with.
fn place_copy(
    held: &Held,
    (dialect, names): (Dialect, &[&str]),
    (corner, transpose): (CellPos, bool),
    (rows, columns): (i64, i64),
) -> Result<Block, Error> {
    let sheets: Vec<&str> = held.origin.sheets.iter().map(String::as_str).collect();
    let context = Context {
        names,
        sheets: Some(&sheets),
    };
    if transpose {
        return transposed_block(held, corner, dialect, context);
    }
    let rewrite = |text: &str| Ok(shifted_text(dialect, context, text, rows, columns));
    moved_block(&held.block, rows, columns, &rewrite)
}

/// Refuses the special pastes whose result in the oracle was measured only over a copy in the same
/// workbook, or over cells of one area: `LibreOffice` fills every cell with `#VALUE!` when it skips
/// the empty cells of several areas, and the cells that a shift moves were measured for one area.
fn refuse_unmeasured_special(
    held: &Held,
    special: Option<PasteSpecial>,
    same_workbook: bool,
) -> Result<(), Error> {
    let own_copy_only =
        (held.cut || !same_workbook) && special.is_some_and(PasteSpecial::needs_own_copy);
    let one_area_only =
        held.areas && special.is_some_and(|chosen| chosen.skip_empty || chosen.shift.is_some());
    if own_copy_only || one_area_only {
        return Err(Error::UnsupportedPaste);
    }
    Ok(())
}

/// The cells of `block` that are on or before `clip`, which is the last cell that a paste may
/// write: an array formula that `clip` would cut is [`Error::UnsupportedPaste`].
fn clipped_block(mut block: Block, clip: CellPos) -> Result<Block, Error> {
    let inside = |pos: &CellPos| pos.row <= clip.row && pos.col <= clip.col;
    if block.arrays.iter().any(|(_, last, _)| !inside(last)) {
        return Err(Error::UnsupportedPaste);
    }
    block.cells.retain(|(pos, _)| inside(pos));
    block.rich.retain(|(pos, _, _)| inside(pos));
    block
        .styles
        .retain(|run| run.col <= clip.col && run.first <= clip.row);
    for run in &mut block.styles {
        run.last = run.last.min(clip.row);
    }
    Ok(block)
}

/// Writes `block` at `corner` of the sheet `dest` with the rewrites that follow a cut, gives the
/// lines the sizes that the clipboard holds when `sizes` is set, and makes the cut a copy. A failure
/// of the write puts the workbook back as it was when a cut makes formulas follow; the sizes cannot
/// fail once the sheet is known.
fn write_and_settle(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    held: &Arc<Held>,
    following: Option<Following>,
    (dest, corner, written_end): (usize, CellPos, CellPos),
    (block, special, unclipped): (&Block, Option<PasteSpecial>, bool),
    changed: &mut Changed,
) -> Result<(), Error> {
    let sizes = special.is_none() && unclipped;
    let backup = following.is_some().then(|| workbook.clone());
    let written = write_pasted(workbook, following, dest, (corner, written_end), block);
    if let Err(error) = written {
        if let Some(backup) = backup {
            workbook.restore(backup);
        }
        return Err(error);
    }
    if takes_formats(special) && corner.col == 0 && written_end.col == MAX_COLS - 1 {
        replace_row_styles(workbook, dest, corner, written_end)?;
    }
    if sizes {
        let extent = (
            held.last.col - held.first.col + 1,
            held.last.row - held.first.row + 1,
        );
        line_sizes::put(workbook, dest, corner, extent, &held.sizes)?;
    }
    // A special paste may move or combine cells that were not measured, so it leaves every
    // formula to calculate again.
    if special.is_some() {
        *changed = None;
    } else if let Some(rectangles) = changed {
        rectangles.push((dest, corner, written_end));
        if let Some(source) = source_sheet(held, workbook)
            .filter(|_| held.cut && held.origin.workbook == workbook.identity())
        {
            rectangles.push((source, held.first, held.last));
        }
    }
    clipboard.settle(held);
    Ok(())
}

/// The block that a special paste writes over the rectangle from `corner` to `end` of the sheet
/// at index `dest`, called `sheet`, and the last cell of the rectangle that it replaces: the one
/// of a shift reaches the edge of the sheet.
fn special_written(
    workbook: &Workbook,
    (dest, sheet): (usize, &str),
    (corner, end): (CellPos, CellPos),
    (block, chosen): (Block, PasteSpecial),
    (dialect, context): (Dialect, Context<'_>),
    pasted: &dyn Fn(CellPos) -> bool,
) -> Result<(Block, CellPos), Error> {
    let view = workbook
        .sheets()
        .nth(dest)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let mut reader = Reader::new(dialect, context);
    let date_styles = DateStyles::of(workbook);
    let is_dated = |pos: CellPos| !date_styles.is_empty() && date_styles.has(view.style_at(pos));
    let dated = Dated {
        held: &is_dated,
        pasted,
    };
    let Some(shift) = chosen.shift else {
        let current = take_block(&view, corner, end, &mut reader, false)?;
        return Ok((special_block(current, block, chosen, dialect, dated)?, end));
    };
    let (reach, away) = match shift {
        PasteShift::Down => (
            CellPos {
                row: MAX_ROWS - 1,
                col: end.col,
            },
            (end.row - corner.row + 1, 0),
        ),
        PasteShift::Right => (
            CellPos {
                row: end.row,
                col: MAX_COLS - 1,
            },
            (0, end.col - corner.col + 1),
        ),
    };
    if !shift_leaves_formulas(workbook, dialect, context, dest, (corner, reach)) {
        return Err(Error::UnsupportedPaste);
    }
    arrays::inside(&view, corner, reach)?;
    let pushed = pushed_block(&view, (corner, reach), away, &mut reader)?;
    let mut whole = special_block(Block::default(), block, chosen, dialect, dated)?;
    whole.cells.extend(pushed.cells);
    whole.rich.extend(pushed.rich);
    whole.styles.extend(pushed.styles);
    whole.styles.sort_by_key(|run| (run.col, run.first));
    Ok((whole, reach))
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
    if let Some(Following {
        rewrites,
        names,
        frames,
    }) = following
    {
        for (index, head, tail) in frames {
            workbook.edit_sheet_opaque(index, |opaque| {
                opaque.frame.head = head;
                opaque.frame.tail = tail;
            })?;
        }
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
    cover_line_styles(workbook, dest, corner, end)?;
    Ok(())
}
