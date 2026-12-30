//! Streaming parser of a worksheet part.

use std::io::BufRead;
use std::sync::Arc;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use sheetrs_core::{
    CellPos, CellRef, DateSystem, ErrorKind, FormulaRef, Frame, MAX_COLS, MAX_ROWS, SharedMember,
    SheetBuilder, ValueRef,
};

use crate::Error;
use crate::capture::{Tee, without_start_tag};
use crate::columns;
use crate::lexical;
use crate::namespaces::Namespaces;
use crate::xml::{
    ROW_NAMES, attribute, element_text, has_forbidden_character, line_attributes, read_attributes,
    resolve_attribute_value, skip_element, unescape_xstring,
};

/// A `<c>` element while its children are read.
struct PendingCell {
    /// Where the cell goes; `None` when its position is outside the sheet.
    pos: Option<CellPos>,
    kind: Option<String>,
    value: Option<String>,
    inline_text: Option<String>,
    formula: Option<PendingFormula>,
    /// The `s` attribute: the style of the cell.
    style: Option<u32>,
    /// Whether the cell has a `cm` attribute, which declares the array formula it holds dynamic.
    dynamic: bool,
}

struct PendingFormula {
    text: String,
    kind: FormulaKind,
    /// The `ref` attribute, which marks the anchor of a shared group.
    reference: Option<String>,
    /// What a data table says: its `ref`, its dimensions and its input cells.
    table: Option<DataTable>,
}

/// The attributes of a data table (`<f t="dataTable">`).
struct DataTable {
    reference: String,
    /// `dt2D`: the table has an input cell for the row and one for the column.
    two_dimensions: bool,
    /// `dtr`: the input cell of a table of one dimension is for a row of values.
    row_input: bool,
    r1: Option<CellPos>,
    r2: Option<CellPos>,
    /// `del1`: the first input cell was deleted.
    deleted: bool,
}

/// What the `t` attribute of a formula makes of it.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum FormulaKind {
    /// An ordinary formula, written `normal` or without a type.
    Plain,
    /// A member of a shared group.
    Shared(u32),
    Array,
    /// A data table, which holds no cell of its own.
    DataTable,
    /// A type `LibreOffice` does not know, or a negative group: the formula is dropped and the
    /// cell is a constant.
    Ignored,
}

/// Where the next cell without an address goes.
struct Cursor {
    /// The row of the unaddressed cells; outside the sheet when the row attribute says so.
    row: i64,
    next_row: i64,
    next_col: u32,
}

/// How a worksheet part is read.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ReadMode {
    /// The whole part in one piece, which stops at what is not well-formed XML and keeps the cells
    /// before it.
    Whole,
    /// The first block of a part read in blocks: it opens the root, and what is not well-formed
    /// XML is an error, so that the part is read again in one piece.
    FirstBlock,
    /// A block after the first: it starts at a row inside `sheetData`, and what is not
    /// well-formed XML is an error.
    NextBlock,
}

/// Reads the cells of a worksheet part into `sheet`, and returns the part around its cells; the
/// start of the part is kept unless `mode` says the part begins after its start.
pub(crate) fn parse_worksheet<R: BufRead>(
    source: R,
    sheet: &mut SheetBuilder<'_>,
    context: &ValueContext<'_>,
    part: &str,
    mode: ReadMode,
) -> Result<Frame, Error> {
    let from_start = mode != ReadMode::NextBlock;
    let tolerant = mode == ReadMode::Whole;
    let mut reader = Reader::from_reader(Tee::new(source, from_start));
    let mut found = Found::default();
    // A block of rows is a fragment: its closing tags may have no opening tag in it, and it starts
    // inside the rows; the ones that do have one have to match it.
    reader.config_mut().check_end_names = true;
    reader.config_mut().allow_unmatched_ends = !from_start;
    match scan(&mut reader, sheet, context, part, from_start, &mut found) {
        Ok(()) => {}
        // `LibreOffice` reads a part up to the first thing that is not well-formed XML (an end tag
        // that closes another element, an unknown entity, a character that XML forbids) and keeps
        // the cells that were complete before it.
        Err(Error::Xml { .. } | Error::Malformed { .. }) if tolerant => {}
        Err(error) => return Err(error),
    }
    // A part that has no cells is all head, which is not kept.
    if from_start && !found.has_data {
        return Ok(Frame::default());
    }
    let tail = reader.get_mut().take();
    Ok(Frame {
        head: found.head,
        tail,
        prefixed: found.prefixed,
    })
}

/// What the scan of a worksheet part found around the cells.
#[derive(Default)]
struct Found {
    head: Vec<u8>,
    has_data: bool,
    prefixed: bool,
}

/// The text of the element just opened, which has to be text that XML allows.
fn allowed_text<R: BufRead>(
    reader: &mut Reader<R>,
    scratch: &mut Vec<u8>,
    part: &str,
) -> Result<String, Error> {
    let text = element_text(reader, scratch, part)?;
    if has_forbidden_character(&text) {
        return Err(Error::malformed(part, "a character that XML forbids"));
    }
    Ok(text)
}

/// Reads the child of the cell `cell` that `element` opens: its formula, its value or its inline
/// text.
fn read_child<R: BufRead>(
    reader: &mut Reader<R>,
    element: &BytesStart<'_>,
    cell: &mut PendingCell,
    (scratch, part, ns): (&mut Vec<u8>, &str, Option<&mut Namespaces>),
) -> Result<(), Error> {
    match element.local_name().as_ref() {
        "f" => {
            let (kind, reference, table) = formula_header(element, part)?;
            let text = allowed_text(reader, scratch, part)?;
            // A formula that is the error alone waits for `refquirk::settle`.
            let text = match sheetrs_formula::loaded_ooxml(&text) {
                std::borrow::Cow::Owned(loaded) if text != crate::refquirk::ALONE => loaded,
                _ => text,
            };
            cell.formula = Some(PendingFormula {
                text,
                kind,
                reference,
                table,
            });
        }
        // The last value that is not empty is the one kept.
        "v" => {
            let text = allowed_text(reader, scratch, part)?;
            if !text.is_empty() || cell.value.is_none() {
                cell.value = Some(text);
            }
        }
        "is" => cell.inline_text = Some(inline_string(reader, part, ns)?),
        _ => {}
    }
    Ok(())
}

/// Where the scan of a part is: the cursor of the cells, the cell being read and whether it is
/// inside the rows and inside `sheetData`.
struct Scan {
    cursor: Cursor,
    pending: Option<PendingCell>,
    in_data: bool,
    in_row: bool,
}

/// Handles an element with no content: a `sheetData`, a row, a cell or a formula of a cell.
fn empty_element<R: BufRead>(
    reader: &mut Reader<Tee<R>>,
    element: &BytesStart<'_>,
    state: &mut Scan,
    sheet: &mut SheetBuilder<'_>,
    found: &mut Found,
    part: &str,
) -> Result<(), Error> {
    match (element.local_name().as_ref(), state.pending.as_mut()) {
        ("sheetData", _) => {
            found.has_data = true;
            found.prefixed = element.name().as_ref().contains(':');
            found.head = without_start_tag(reader.get_mut().pause(), element.name().as_ref());
            reader.get_mut().resume();
        }
        ("row", _) if state.in_row || !state.in_data => {}
        ("c", cell) if cell.is_some() || !state.in_row => {}
        ("row", _) => start_row(element, &mut state.cursor, sheet, part)?,
        // A cell without children holds nothing, but it still advances the cursor.
        ("c", _) => {
            let cell = start_cell(element, &mut state.cursor, part)?;
            record_style(&cell, sheet);
        }
        ("f", Some(cell)) => {
            let (kind, reference, table) = formula_header(element, part)?;
            cell.formula = Some(PendingFormula {
                text: String::new(),
                kind,
                reference,
                table,
            });
        }
        _ => {}
    }
    Ok(())
}

/// Handles the end of an element: a cell is complete, a row or `sheetData` is over.
fn end_element<R: BufRead>(
    reader: &mut Reader<Tee<R>>,
    name: &str,
    state: &mut Scan,
    sheet: &mut SheetBuilder<'_>,
    context: &ValueContext<'_>,
) -> Result<(), Error> {
    match name {
        "c" => {
            if let Some(cell) = state.pending.take() {
                record_style(&cell, sheet);
                finish_cell(&cell, sheet, context)?;
            }
        }
        "row" => state.in_row = false,
        "sheetData" => {
            state.in_data = false;
            state.in_row = false;
            reader.get_mut().resume();
        }
        _ => {}
    }
    Ok(())
}

/// Handles the start of an element that is in the namespace of spreadsheets, and says whether it
/// read the element to its end.
fn start_element<R: BufRead>(
    reader: &mut Reader<Tee<R>>,
    element: &BytesStart<'_>,
    state: &mut Scan,
    sheet: &mut SheetBuilder<'_>,
    found: &mut Found,
    (scratch, part, ns): (&mut Vec<u8>, &str, Option<&mut Namespaces>),
) -> Result<bool, Error> {
    let consumed = match (element.local_name().as_ref(), state.pending.as_mut()) {
        ("sheetData", _) => {
            found.has_data = true;
            state.in_data = true;
            found.prefixed = element.name().as_ref().contains(':');
            found.head = without_start_tag(reader.get_mut().pause(), element.name().as_ref());
            let styled = columns::styled_columns(&String::from_utf8_lossy(&found.head));
            columns::expect_column_styles(sheet, &styled);
            false
        }
        // A row inside a row, a row outside `sheetData`, a cell outside a row and a cell inside a
        // cell are not read, nor is what they hold.
        ("row", _) if state.in_row || !state.in_data => {
            skip_element(reader, element, part)?;
            true
        }
        ("c", cell) if cell.is_some() || !state.in_row => {
            skip_element(reader, element, part)?;
            true
        }
        ("row", _) => {
            state.in_row = true;
            start_row(element, &mut state.cursor, sheet, part)?;
            false
        }
        ("c", _) => {
            state.pending = Some(start_cell(element, &mut state.cursor, part)?);
            false
        }
        (_, Some(cell)) => {
            read_child(reader, element, cell, (scratch, part, ns))?;
            true
        }
        _ => false,
    };
    Ok(consumed)
}

fn scan<R: BufRead>(
    reader: &mut Reader<Tee<R>>,
    sheet: &mut SheetBuilder<'_>,
    context: &ValueContext<'_>,
    part: &str,
    from_start: bool,
    found: &mut Found,
) -> Result<(), Error> {
    let mut buf = Vec::new();
    let mut scratch = Vec::new();
    // Rows are read where `sheetData` holds them; a block of rows starts inside it.
    let mut state = Scan {
        cursor: Cursor {
            row: 0,
            next_row: 0,
            next_col: 0,
        },
        pending: None,
        in_data: !from_start,
        in_row: false,
    };
    let mut ns = Namespaces::default();
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Start(element) => {
                ensure_well_formed(&element, part)?;
                if !from_start || ns.open(&element, part)? {
                    let args = (&mut scratch, part, from_start.then_some(&mut ns));
                    let consumed = start_element(reader, &element, &mut state, sheet, found, args)?;
                    if consumed && from_start {
                        ns.close();
                    }
                }
            }
            Event::Empty(element) => {
                ensure_well_formed(&element, part)?;
                let inside = !from_start || {
                    let inside = ns.open(&element, part)?;
                    ns.close();
                    inside
                };
                if inside {
                    empty_element(reader, &element, &mut state, sheet, found, part)?;
                }
            }
            Event::End(element) => {
                if !from_start || ns.close() {
                    end_element(
                        reader,
                        element.local_name().as_ref(),
                        &mut state,
                        sheet,
                        context,
                    )?;
                }
            }
            // A worksheet cut short keeps the cells read before the cut, as `LibreOffice` does.
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

/// A row attribute that is not a valid row makes the row `LibreOffice` reads as one outside
/// the sheet: its unaddressed cells are dropped and the next row follows it. The value -1 is
/// the exception: it stands for a row without the attribute.
fn start_row(
    element: &BytesStart<'_>,
    cursor: &mut Cursor,
    sheet: &mut SheetBuilder<'_>,
    part: &str,
) -> Result<(), Error> {
    // The value -1 stands for "no row", as `LibreOffice` reads it.
    cursor.row =
        match attribute(element, "r", part)?.map(|number| sheetrs_io::integer_prefix(&number)) {
            Some(number) if number != -1 => number - 1,
            _ => cursor.next_row,
        };
    cursor.next_row = cursor.row.saturating_add(1);
    cursor.next_col = 0;
    if let Some(row) = u32::try_from(cursor.row).ok().filter(|row| *row < MAX_ROWS) {
        let mut attrs = line_attributes(element, &["r", "spans"], &ROW_NAMES, part)?;
        // `LibreOffice` takes the height of a row whose `ht` is not marked as set from its contents.
        if !attrs.custom {
            attrs.size = None;
        }
        // A row takes the style 0 only to replace that of a column.
        if !sheet.expects_column_style() {
            attrs.style = attrs.style.filter(|style| *style != 0);
        }
        if !attrs.is_default() {
            sheet.set_row_attrs(row, &attrs);
        }
    }
    Ok(())
}

/// Fails when an element repeats an attribute, which is not well-formed XML. The elements that the
/// scan reads one by one are checked, not those inside the text of a formula, a value or an inline
/// string.
fn ensure_well_formed(element: &BytesStart<'_>, part: &str) -> Result<(), Error> {
    if has_distinct_attributes(element) {
        return Ok(());
    }
    for attribute in element.attributes() {
        attribute.map_err(|source| Error::xml(part, source.into()))?;
    }
    Ok(())
}

/// The most attributes that [`has_distinct_attributes`] accepts.
const COMPARED_ATTRIBUTES: usize = 8;

/// Whether `element` has at most [`COMPARED_ATTRIBUTES`] attributes, all well formed and with
/// different names: the cases in which [`ensure_well_formed`] needs no error. A name is its text with
/// the prefix, as `quick_xml` compares them.
fn has_distinct_attributes(element: &BytesStart<'_>) -> bool {
    let mut attributes = element.attributes();
    attributes.with_checks(false);
    let mut names = [""; COMPARED_ATTRIBUTES];
    for (count, attribute) in attributes.enumerate() {
        let Ok(attribute) = attribute else {
            return false;
        };
        if count == COMPARED_ATTRIBUTES || names[..count].contains(&attribute.key.into_inner()) {
            return false;
        }
        names[count] = attribute.key.into_inner();
    }
    true
}

/// Records the style of a cell that has one.
fn record_style(cell: &PendingCell, sheet: &mut SheetBuilder<'_>) {
    if let (Some(pos), Some(style)) = (cell.pos, cell.style) {
        // A cell without a style takes that of its line, so one with the style 0 says so; it
        // says so too when the style 0 is not the default one, which a cell without `s` takes.
        if style != 0
            || sheet.line_style_at(pos)
            || sheet
                .cell_style(0)
                .is_some_and(|zero| zero != sheet.default_cell_style())
        {
            sheet.set_cell_style(pos, style);
        }
    }
}

/// A cell whose address is not a cell of the sheet is placed like a cell without an address.
fn start_cell(
    element: &BytesStart<'_>,
    cursor: &mut Cursor,
    part: &str,
) -> Result<PendingCell, Error> {
    let [address, kind, style, dynamic] = read_attributes(element, ["r", "t", "s", "cm"], part)?;
    let addressed = resolve_attribute_value(address.as_ref(), part)?
        .and_then(|address| CellRef::from_a1(&address).ok())
        .map(|cell| CellPos {
            row: cell.row.index,
            col: cell.col.index,
        });
    let pos = addressed.or_else(|| {
        let row = u32::try_from(cursor.row)
            .ok()
            .filter(|row| *row < MAX_ROWS)?;
        (cursor.next_col < MAX_COLS).then_some(CellPos {
            row,
            col: cursor.next_col,
        })
    });
    cursor.next_col = match addressed {
        Some(pos) => pos.col + 1,
        None => cursor.next_col.saturating_add(1),
    };
    Ok(PendingCell {
        pos,
        kind: resolve_attribute_value(kind.as_ref(), part)?,
        style: resolve_attribute_value(style.as_ref(), part)?
            .and_then(|style| style.trim().parse().ok()),
        dynamic: resolve_attribute_value(dynamic.as_ref(), part)?.is_some(),
        value: None,
        inline_text: None,
        formula: None,
    })
}

/// The kind of a formula and its `ref` attribute.
fn formula_header(
    element: &BytesStart<'_>,
    part: &str,
) -> Result<(FormulaKind, Option<String>, Option<DataTable>), Error> {
    let [kind, group, reference] = read_attributes(element, ["t", "si", "ref"], part)?;
    let kind = resolve_attribute_value(kind.as_ref(), part)?;
    let group = match kind.as_deref() {
        Some("shared") => resolve_attribute_value(group.as_ref(), part)?,
        _ => None,
    };
    let kind = formula_kind(kind.as_deref(), group.as_deref());
    if kind == FormulaKind::DataTable {
        let flag = |name: &str| -> Result<bool, Error> {
            Ok(attribute(element, name, part)?.is_some_and(|text| lexical::workbook_flag(&text)))
        };
        let input = |name: &str| -> Result<Option<CellPos>, Error> {
            Ok(attribute(element, name, part)?
                .and_then(|address| CellRef::from_a1(&address).ok())
                .map(|cell| CellPos {
                    row: cell.row.index,
                    col: cell.col.index,
                }))
        };
        let table = DataTable {
            reference: attribute(element, "ref", part)?.unwrap_or_default(),
            two_dimensions: flag("dt2D")?,
            row_input: flag("dtr")?,
            r1: input("r1")?,
            r2: input("r2")?,
            deleted: flag("del1")?,
        };
        return Ok((kind, None, Some(table)));
    }
    // Only an anchor is told apart by its `ref`.
    let reference = match kind {
        FormulaKind::Shared(_) | FormulaKind::Array => {
            resolve_attribute_value(reference.as_ref(), part)?
        }
        _ => None,
    };
    Ok((kind, reference, None))
}

/// What the `t` and `si` attributes of a formula make of it.
fn formula_kind(kind: Option<&str>, group: Option<&str>) -> FormulaKind {
    match kind {
        None | Some("normal") => FormulaKind::Plain,
        Some("shared") => match group {
            None => FormulaKind::Plain,
            Some(group) => match u32::try_from(sheetrs_io::integer_prefix(group)) {
                Ok(group) => FormulaKind::Shared(group),
                Err(_) => FormulaKind::Ignored,
            },
        },
        Some("array") => FormulaKind::Array,
        Some("dataTable") => FormulaKind::DataTable,
        Some(_) => FormulaKind::Ignored,
    }
}

/// The text of an `<is>` element, with rich-text runs joined and phonetic runs dropped. The elements
/// that are not in the namespace of spreadsheets, with what they hold, are not read when `ns` is
/// given.
fn inline_string<R: BufRead>(
    reader: &mut Reader<R>,
    part: &str,
    mut ns: Option<&mut Namespaces>,
) -> Result<String, Error> {
    let mut text = String::new();
    let mut buf = Vec::new();
    let mut scratch = Vec::new();
    // The elements opened inside `<is>` that are not closed yet.
    let mut depth = 0_usize;
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Start(element) => {
                let inside = match ns.as_deref_mut() {
                    Some(ns) => ns.open(&element, part)?,
                    None => true,
                };
                let consumed = if inside {
                    match element.local_name().as_ref() {
                        "t" => {
                            let chunk = allowed_text(reader, &mut scratch, part)?;
                            text.push_str(&unescape_xstring(&chunk));
                            true
                        }
                        "rPh" => {
                            skip_element(reader, &element, part)?;
                            true
                        }
                        _ => false,
                    }
                } else {
                    skip_element(reader, &element, part)?;
                    true
                };
                if consumed {
                    if let Some(ns) = ns.as_deref_mut() {
                        ns.close();
                    }
                } else {
                    depth += 1;
                }
            }
            Event::End(_) if depth == 0 => {
                return Ok(lexical::normalize_line_breaks(&text).into_owned());
            }
            Event::End(_) => {
                depth -= 1;
                if let Some(ns) = ns.as_deref_mut() {
                    ns.close();
                }
            }
            Event::Eof => return Err(Error::malformed(part, "unexpected end of file")),
            _ => {}
        }
    }
}

/// Whether the cache of a formula of `kind` is kept on load: the number of a plain formula and the
/// text of a plain or shared one.
fn cache_is_trusted(kind: Option<FormulaKind>, cached_text: bool, cached_number: bool) -> bool {
    match kind {
        Some(FormulaKind::Plain) => cached_text || cached_number,
        Some(FormulaKind::Shared(_)) => cached_text,
        _ => false,
    }
}

/// The shared group that the cell is the first of, when it caches a text, an error or nothing:
/// `LibreOffice` calculates again, on load, the whole group whose first cell caches one that it
/// does not trust, and the readers of its cells.
fn group_without_a_number(cell: &PendingCell) -> Option<u32> {
    match &cell.formula {
        Some(PendingFormula {
            kind: FormulaKind::Shared(group),
            text,
            ..
        }) if !text.is_empty()
            && (matches!(cell.kind.as_deref(), Some("str" | "s" | "e"))
                || cell.value.as_deref().is_none_or(str::is_empty)) =>
        {
            Some(*group)
        }
        _ => None,
    }
}

/// Whether the cell makes `LibreOffice` calculate again, on load, the formulas of the workbook
/// that read an array formula: it calls one of the functions of
/// [`lexical::recalculates_array_readers`], or it is the first cell of a shared formula and
/// caches an error, an empty text or nothing.
fn recalculates_array_readers(cell: &PendingCell) -> bool {
    let Some(formula) = &cell.formula else {
        return false;
    };
    let uncached_anchor = matches!(formula.kind, FormulaKind::Shared(_))
        && !formula.text.is_empty()
        && (cell.kind.as_deref() == Some("e") || cell.value.as_deref().is_none_or(str::is_empty));
    uncached_anchor || lexical::recalculates_array_readers(&formula.text)
}

/// Loads the cell if it holds a formula that fills an area (an array formula or a data table),
/// and says whether it did.
fn load_filling_formula(
    cell: &PendingCell,
    pos: CellPos,
    kind: Option<FormulaKind>,
    sheet: &mut SheetBuilder<'_>,
) -> Result<bool, Error> {
    // A data table makes a formula of every cell of its area.
    if kind == Some(FormulaKind::DataTable) {
        if let Some(table) = cell
            .formula
            .as_ref()
            .and_then(|formula| formula.table.as_ref())
        {
            load_data_table(pos, table, sheet)?;
        }
        return Ok(true);
    }
    if let Some(PendingFormula {
        kind: FormulaKind::Array,
        text,
        reference,
        ..
    }) = &cell.formula
    {
        // The office reads a `cm` array as dynamic only when it caches `#VALUE!`, which is what
        // a spill that is blocked is saved as.
        let spills = cell.dynamic
            && cell.kind.as_deref() == Some("e")
            && cell.value.as_deref() == Some("#VALUE!");
        load_array(pos, text, reference.as_deref(), cell.dynamic, spills, sheet)?;
        return Ok(true);
    }
    Ok(false)
}

/// Whether the cached `value` of the cell is kept on load, noting what the cache of the workbook
/// shows.
fn trusts_cache(
    cell: &PendingCell,
    kind: Option<FormulaKind>,
    value: &ValueRef<'_>,
    context: &ValueContext<'_>,
) -> bool {
    // Only the number cached by a plain formula is trusted, and the text that is not empty of a
    // plain or shared formula when Excel or `LibreOffice` saved the package; everything else is
    // recalculated.
    let cached_text = context.known_generator
        && cell.kind.as_deref() == Some("str")
        && matches!(value, ValueRef::Text(text) if !text.is_empty());
    let cached_number =
        matches!(cell.kind.as_deref(), None | Some("n")) && matches!(value, ValueRef::Number(_));
    let trusted = cache_is_trusted(kind, cached_text, cached_number)
        && !cell.formula.as_ref().is_some_and(|formula| {
            lexical::recalculated_on_load(&formula.text)
                    // A member of a shared group that has no text of its own is not looked at.
                    || (!formula.text.is_empty() && !lexical::compiles(&formula.text))
        });
    if trusted {
        let zero = matches!(value, ValueRef::Number(number) if number.abs() == 0.0);
        let seen = if zero {
            &context.zero_cache_seen
        } else {
            &context.evidence_cache_seen
        };
        seen.store(true, std::sync::atomic::Ordering::Relaxed);
    }
    trusted
}

fn finish_cell(
    cell: &PendingCell,
    sheet: &mut SheetBuilder<'_>,
    context: &ValueContext<'_>,
) -> Result<(), Error> {
    let Some(pos) = cell.pos else {
        return Ok(());
    };
    let kind = cell.formula.as_ref().map(|formula| formula.kind);
    if !context
        .array_readers_recalculated
        .load(std::sync::atomic::Ordering::Relaxed)
        && recalculates_array_readers(cell)
    {
        context
            .array_readers_recalculated
            .store(true, std::sync::atomic::Ordering::Relaxed);
    }
    if load_filling_formula(cell, pos, kind, sheet)? {
        return Ok(());
    }
    // The text or the `ref` makes the cell an anchor; the group is only kept when an anchor's
    // `ref` covers the anchor itself.
    let member = match &cell.formula {
        Some(PendingFormula {
            kind: FormulaKind::Shared(group),
            text,
            reference,
            ..
        }) => Some(SharedMember {
            group: *group,
            anchor_covers_itself: (!text.is_empty() || reference.is_some()).then(|| {
                reference
                    .as_deref()
                    .and_then(lexical::area)
                    .is_some_and(|area| area.contains(pos.row, pos.col))
            }),
        }),
        _ => None,
    };
    let formula = match &cell.formula {
        Some(PendingFormula {
            kind: FormulaKind::Ignored,
            ..
        })
        | None => None,
        Some(PendingFormula { text, kind, .. }) if !text.is_empty() => {
            if let FormulaKind::Shared(group) = kind {
                sheet.set_shared_anchor(*group, pos);
            }
            Some(FormulaRef::Text(text))
        }
        Some(PendingFormula {
            kind: FormulaKind::Shared(group),
            ..
        }) => Some(FormulaRef::Shared { index: *group }),
        Some(_) => None,
    };
    let value = cell_value(
        cell.kind.as_deref(),
        cell.value.as_deref(),
        cell.inline_text.as_deref(),
        formula.is_some(),
        context,
    );
    let implied = if formula.is_none() {
        implied_formula(cell.kind.as_deref(), cell.value.as_deref(), &value)
    } else {
        None
    };
    let trusted = trusts_cache(cell, kind, &value, context);
    if let Some(group) = group_without_a_number(cell).filter(|_| !trusted) {
        sheet.recalculate_shared_group(group);
    }
    // An implied formula is recalculated on load like any formula that is not a plain
    // non-zero number.
    let stale = (formula.is_some() && !trusted) || implied.is_some();
    let formula = formula.or(implied.map(FormulaRef::Text));
    if value != ValueRef::Empty || formula.is_some() {
        sheet.load_view(pos, &value, formula, stale, member)?;
        if let (ValueRef::Text(plain), None, Some("s")) =
            (&value, cell.formula.as_ref(), cell.kind.as_deref())
        {
            let formatted = cell
                .value
                .as_deref()
                .and_then(lexical::shared_string_index)
                .and_then(|index| context.formatted_strings.get(&index));
            if let Some(formatted) = formatted {
                sheet.set_rich_text(pos, plain, formatted);
            }
        }
    }
    Ok(())
}

/// The formulas that `LibreOffice` makes of the cells of a data table: `TABLE`, which is the
/// function `MULTIPLE.OPERATIONS` of the office, with the cell of the formula, the input cells and
/// the cells that hold the values to try (`observe_datatable.py`). A table whose area does not start at
/// the cell that holds it, that has no input cell, or whose input cell is deleted or is not a cell,
/// makes no formula.
fn load_data_table(
    pos: CellPos,
    table: &DataTable,
    sheet: &mut SheetBuilder<'_>,
) -> Result<(), Error> {
    let Some(area) =
        lexical::area(&table.reference).filter(|area| area.starts_at(pos.row, pos.col))
    else {
        return Ok(());
    };
    let (_, last) = area.corners(MAX_ROWS, MAX_COLS);
    // The formulas are above the first row and to the left of the first column.
    let (Some(above), Some(left)) = (pos.row.checked_sub(1), pos.col.checked_sub(1)) else {
        return Ok(());
    };
    let Some(first_input) = table.r1.filter(|_| !table.deleted) else {
        return Ok(());
    };
    let absolute =
        |cell: CellPos| format!("${}${}", lexical::column_letters(cell.col), cell.row + 1);
    for row in pos.row..=last.row {
        for col in pos.col..=last.col {
            let letters = lexical::column_letters(col);
            let top = format!("{letters}${}", above + 1);
            let side = format!("${}{}", lexical::column_letters(left), row + 1);
            let text = if table.two_dimensions {
                let Some(second_input) = table.r2 else {
                    return Ok(());
                };
                format!(
                    "TABLE(${}${},{},{side},{},{top})",
                    lexical::column_letters(left),
                    above + 1,
                    absolute(second_input),
                    absolute(first_input)
                )
            } else if table.row_input {
                format!("TABLE({side},{},{top})", absolute(first_input))
            } else {
                format!("TABLE({top},{},{side})", absolute(first_input))
            };
            sheet.load_view(
                CellPos { row, col },
                &ValueRef::Number(0.0),
                Some(FormulaRef::Text(&text)),
                true,
                None,
            )?;
        }
    }
    Ok(())
}

/// An array formula fills the area of its `ref`, which has to start at the cell that holds
/// the formula; with any other `ref` the cell is dropped, and a range whose end is open fills
/// only its first row. An array that is `declared` dynamic by a `cm` and does not spill is
/// calculated as any other array.
fn load_array(
    pos: CellPos,
    text: &str,
    reference: Option<&str>,
    declared: bool,
    spills: bool,
    sheet: &mut SheetBuilder<'_>,
) -> Result<(), Error> {
    let Some(area) = reference
        .and_then(lexical::area)
        .filter(|area| area.starts_at(pos.row, pos.col))
    else {
        return Ok(());
    };
    // A spill takes its size from its result: the cells of the `ref` are cells as any other,
    // which block it when they hold a value.
    let (row, col) = if spills {
        (pos.row, pos.col)
    } else {
        area.end_within(MAX_ROWS, MAX_COLS)
    };
    let row = if area.open_ended { pos.row } else { row };
    sheet.fill_array(pos, CellPos { row, col }, text)?;
    if spills {
        sheet.mark_dynamic_array(pos);
    } else if declared {
        sheet.mark_declared_dynamic_array(pos);
    }
    Ok(())
}

/// The formula `LibreOffice` makes of a boolean or error cell that has none: the cell is
/// loaded as `=TRUE()`, `=FALSE()` or the formula that its error text is.
fn implied_formula<'a>(
    kind: Option<&str>,
    stored: Option<&'a str>,
    value: &ValueRef<'_>,
) -> Option<&'a str> {
    match (kind, value) {
        (Some("b"), ValueRef::Bool(true)) => Some("TRUE()"),
        (Some("b"), ValueRef::Bool(false)) => Some("FALSE()"),
        (Some("e"), ValueRef::Error(_)) => lexical::constant_error(stored?).1,
        _ => None,
    }
}

/// What reading a cell value needs to know about the workbook.
pub(crate) struct ValueContext<'a> {
    /// Whether the package was saved by Excel or by `LibreOffice`.
    pub known_generator: bool,
    /// Whether a trusted plain formula caches a non-zero number or a text, in any sheet read so
    /// far.
    pub evidence_cache_seen: std::sync::atomic::AtomicBool,
    /// Whether a trusted plain formula caches a zero, in any sheet read so far.
    pub zero_cache_seen: std::sync::atomic::AtomicBool,
    /// Whether some cell, in any sheet read so far, makes `LibreOffice` calculate again the
    /// formulas that read an array formula.
    pub array_readers_recalculated: std::sync::atomic::AtomicBool,
    pub shared_strings: &'a [Arc<str>],
    /// The shared strings that have formatting, by index.
    pub formatted_strings: &'a std::collections::HashMap<usize, String>,
    pub date_system: DateSystem,
}

/// The value of a cell as `LibreOffice` loads it. An unknown cell type holds nothing, and
/// text that does not fit the announced type is read as `LibreOffice` reads it.
fn cell_value<'a>(
    kind: Option<&str>,
    stored: Option<&'a str>,
    inline_text: Option<&'a str>,
    has_formula: bool,
    context: &'a ValueContext<'a>,
) -> ValueRef<'a> {
    // Inline text counts only for inline string cells, and an empty one holds nothing.
    if kind == Some("inlineStr") {
        if stored.is_some() {
            return ValueRef::Empty;
        }
        return inline_text
            .filter(|text| !text.is_empty())
            .map_or(ValueRef::Empty, ValueRef::Text);
    }
    let Some(stored) = stored.filter(|stored| !stored.is_empty()) else {
        return ValueRef::Empty;
    };
    match kind {
        None | Some("n") => ValueRef::Number(lexical::number(stored)),
        Some("s") => lexical::shared_string_index(stored)
            .and_then(|index| context.shared_strings.get(index))
            .filter(|string| !string.is_empty())
            .map_or(ValueRef::Empty, |string| ValueRef::Text(string)),
        Some("str") => ValueRef::Text(stored),
        Some("b") => ValueRef::Bool(lexical::boolean(stored)),
        // The cached error of a formula is kept as stored; it is recalculated on load.
        Some("e") if has_formula => ValueRef::Error(ErrorKind::from_text(stored)),
        Some("e") => ValueRef::Error(lexical::constant_error(stored).0),
        Some("d") => sheetrs_io::iso_date(stored, context.date_system, sheetrs_io::DateRules::XLSX)
            .map_or(ValueRef::Text(stored), ValueRef::Number),
        Some(_) => ValueRef::Empty,
    }
}

#[cfg(test)]
mod tests {
    use quick_xml::events::BytesStart;

    use super::{Error, FormulaKind, ensure_well_formed, formula_kind};

    fn element(attributes: &str) -> BytesStart<'_> {
        BytesStart::from_content(format!("c {attributes}"), 1)
    }

    #[test]
    fn distinct_attributes_are_well_formed() {
        assert!(ensure_well_formed(&element(r#"r="A1" s="1" t="n""#), "sheet").is_ok());
        assert!(ensure_well_formed(&element(""), "sheet").is_ok());
    }

    #[test]
    fn a_repeated_attribute_is_found_however_many_attributes_the_element_has() {
        for count in [1_usize, 2, 8, 9, 12, 20] {
            let names: Vec<String> = (0..count).map(|n| format!(r#"a{n}="1""#)).collect();
            let distinct = names.join(" ");
            assert!(ensure_well_formed(&element(&distinct), "sheet").is_ok());
            for repeated in 0..count {
                let element_text = format!(r#"{distinct} a{repeated}="2""#);
                assert!(
                    matches!(
                        ensure_well_formed(&element(&element_text), "sheet"),
                        Err(Error::Xml { part, .. }) if part == "sheet"
                    ),
                    "{count} attributes, a{repeated} repeated"
                );
            }
        }
    }

    #[test]
    fn the_same_name_with_the_same_prefix_is_a_repeated_attribute() {
        assert!(matches!(
            ensure_well_formed(&element(r#"x:a="1" x:a="2""#), "sheet"),
            Err(Error::Xml { .. })
        ));
    }

    #[test]
    fn a_prefix_is_part_of_the_name_of_an_attribute() {
        assert!(ensure_well_formed(&element(r#"x:a="1" y:a="2""#), "sheet").is_ok());
    }

    #[test]
    fn a_formula_without_a_type_is_plain() {
        assert_eq!(formula_kind(None, None), FormulaKind::Plain);
    }

    #[test]
    fn a_normal_formula_is_plain() {
        assert_eq!(formula_kind(Some("normal"), None), FormulaKind::Plain);
    }

    #[test]
    fn a_shared_formula_without_a_group_is_plain() {
        assert_eq!(formula_kind(Some("shared"), None), FormulaKind::Plain);
    }

    #[test]
    fn a_shared_formula_with_a_group_is_shared() {
        assert_eq!(
            formula_kind(Some("shared"), Some("4")),
            FormulaKind::Shared(4)
        );
    }

    #[test]
    fn a_shared_formula_with_a_negative_group_is_ignored() {
        assert_eq!(
            formula_kind(Some("shared"), Some("-1")),
            FormulaKind::Ignored
        );
    }

    #[test]
    fn a_group_beyond_32_bits_reads_as_zero() {
        // As `integer_prefix` gives it.
        assert_eq!(
            formula_kind(Some("shared"), Some("4294967296")),
            FormulaKind::Shared(0)
        );
    }

    #[test]
    fn an_array_formula_is_an_array() {
        assert_eq!(formula_kind(Some("array"), None), FormulaKind::Array);
    }

    #[test]
    fn a_data_table_formula_is_a_data_table() {
        assert_eq!(
            formula_kind(Some("dataTable"), None),
            FormulaKind::DataTable
        );
    }

    #[test]
    fn a_formula_of_another_type_is_ignored() {
        assert_eq!(formula_kind(Some("other"), None), FormulaKind::Ignored);
    }

    #[test]
    fn an_attribute_without_quotes_is_not_well_formed() {
        assert!(matches!(
            ensure_well_formed(&element(r#"r="A1" s=1"#), "sheet"),
            Err(Error::Xml { part, .. }) if part == "sheet"
        ));
    }
}
