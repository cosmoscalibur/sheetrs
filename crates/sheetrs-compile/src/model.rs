//! The compiled form of a workbook: its cells, formulas, names and settings in a compact binary
//! form. Numbers are stored whole when they are, texts and formulas once each in a table, and
//! the cells of a column as the distance between their rows.
//!
//! The form is not compressed here; the container compresses it (see `payload`).

use std::collections::{BTreeMap, HashMap};
use std::hash::{Hash, Hasher};

use sheetrs_core::{
    CachedValue, CellLineBreaks, CellPos, DateSystem, ErrorKind, ExternalCache, FormulaGrammar,
    FormulaRef, Iteration, LabelLookup, LineAttrs, LineVisibility, Locale, MacroKind, MacroModule,
    NamedExpression, Overrides, SearchMode, Settings, Size, Value, ValueRef, Visibility, Workbook,
};
use sheetrs_formula::{Context, Dialect, numbers, parse_as_loaded, print, shift};

use crate::Error;
use crate::cells::CellSet;

/// The version of the compiled form that this build writes and reads.
pub const VERSION: u8 = 1;

const NONE: u8 = 0;
const FLOAT: u8 = 1;
const WHOLE: u8 = 2;
const FALSE: u8 = 3;
const TRUE: u8 = 4;
const TEXT: u8 = 5;
const ERROR: u8 = 6;
const FORMULA: u8 = 8;
/// Marks a cell that has a number format, which an index of the table of formats follows.
const FORMAT: u8 = 16;
const KIND: u8 = 7;

/// The largest whole number that is stored as one, because an `f64` holds every whole number up
/// to it.
const WHOLE_LIMIT: f64 = 9_007_199_254_740_992.0;

fn put(out: &mut Vec<u8>, mut number: u64) {
    loop {
        let byte = u8::try_from(number & 0x7f).unwrap_or(0);
        number >>= 7;
        if number == 0 {
            out.push(byte);
            return;
        }
        out.push(byte | 0x80);
    }
}

fn zigzag(number: i64) -> u64 {
    u64::from_ne_bytes(((number << 1) ^ (number >> 63)).to_ne_bytes())
}

fn unzigzag(number: u64) -> i64 {
    i64::from_ne_bytes((number >> 1).to_ne_bytes())
        ^ -i64::from_ne_bytes((number & 1).to_ne_bytes())
}

fn put_text(out: &mut Vec<u8>, text: &str) {
    put(out, text.len() as u64);
    out.extend_from_slice(text.as_bytes());
}

/// Texts that are stored once: a text of a cell, an error, a formula.
#[derive(Default)]
struct Pool {
    bytes: Vec<u8>,
    spans: Vec<(usize, usize)>,
    by_hash: HashMap<u64, Vec<u32>>,
    /// The texts that are number formats, by the place they have in the table of formats.
    formats: Vec<u32>,
    /// The place in the table of formats of each text that is a number format.
    format_places: HashMap<u32, u32>,
}

impl Pool {
    fn id(&mut self, text: &str) -> u32 {
        let mut hasher = std::collections::hash_map::DefaultHasher::new();
        text.hash(&mut hasher);
        let hash = hasher.finish();
        if let Some(ids) = self.by_hash.get(&hash) {
            for id in ids {
                let (start, length) = self.spans[*id as usize];
                if &self.bytes[start..start + length] == text.as_bytes() {
                    return *id;
                }
            }
        }
        let id = u32::try_from(self.spans.len()).unwrap_or(u32::MAX);
        self.spans.push((self.bytes.len(), text.len()));
        self.bytes.extend_from_slice(text.as_bytes());
        self.by_hash.entry(hash).or_default().push(id);
        id
    }

    /// The place that the number format `code` has in the table of formats, which the first use gives it.
    fn place_format(&mut self, code: &str) -> u32 {
        let text = self.id(code);
        *self.format_places.entry(text).or_insert_with(|| {
            self.formats.push(text);
            u32::try_from(self.formats.len() - 1).unwrap_or(u32::MAX)
        })
    }
}

/// Reads the text of the formulas of a sheet cell by cell, the ones of a shared group written out.
struct Formulas<'a> {
    dialect: Dialect,
    names: &'a [&'a str],
    sheets: &'a [&'a str],
    groups: HashMap<u32, Option<sheetrs_formula::ast::Expr>>,
}

impl Formulas<'_> {
    fn text(
        &mut self,
        view: &sheetrs_core::SheetView<'_>,
        pos: CellPos,
        formula: FormulaRef<'_>,
    ) -> Option<String> {
        match formula {
            FormulaRef::Text(text) => Some(text.to_owned()),
            FormulaRef::Shared { index } => {
                let anchor = view.shared_anchor(index)?;
                let (dialect, names, sheets) = (self.dialect, self.names, self.sheets);
                let base = self.groups.entry(index).or_insert_with(|| {
                    let FormulaRef::Text(text) = view.get(anchor)?.formula? else {
                        return None;
                    };
                    let body = match dialect {
                        Dialect::Ooxml => text,
                        Dialect::OpenFormula => text.strip_prefix("of:=")?,
                    };
                    let context = Context {
                        names,
                        sheets: Some(sheets),
                    };
                    parse_as_loaded(body, dialect, context).ok()
                });
                let moved = shift(
                    base.as_ref()?,
                    i64::from(pos.row) - i64::from(anchor.row),
                    i64::from(pos.col) - i64::from(anchor.col),
                );
                let written = print(&moved, dialect);
                Some(match dialect {
                    Dialect::Ooxml => written,
                    Dialect::OpenFormula => format!("of:={written}"),
                })
            }
        }
    }
}

pub(crate) fn dialect_of(workbook: &Workbook) -> Dialect {
    match workbook.formula_grammar() {
        FormulaGrammar::OpenFormula => Dialect::OpenFormula,
        FormulaGrammar::Ooxml | FormulaGrammar::Native => Dialect::Ooxml,
    }
}

fn search_code(mode: SearchMode) -> u8 {
    match mode {
        SearchMode::Wildcards => 0,
        SearchMode::Regex => 1,
        SearchMode::Literal => 2,
    }
}

fn label_lookup_code(lookup: LabelLookup) -> u8 {
    match lookup {
        LabelLookup::Automatic => 0,
        LabelLookup::Off => 1,
    }
}

fn line_breaks_code(breaks: CellLineBreaks) -> u8 {
    match breaks {
        CellLineBreaks::Dropped => 0,
        CellLineBreaks::Kept => 1,
    }
}

fn grammar_code(grammar: FormulaGrammar) -> u8 {
    match grammar {
        FormulaGrammar::Ooxml => 0,
        FormulaGrammar::OpenFormula => 1,
        FormulaGrammar::Native => 2,
    }
}

fn visibility_code(visibility: Visibility) -> u8 {
    match visibility {
        Visibility::Visible => 0,
        Visibility::Hidden => 1,
        Visibility::VeryHidden => 2,
    }
}

/// How many cells of the workbook and of the compiled form.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct Counts {
    /// The cells of the workbook.
    pub cells: usize,
    /// The cells that the compiled form keeps.
    pub kept: usize,
    /// The formulas that it keeps, an array formula counted once.
    pub formulas: usize,
}

/// What encoding a sheet needs besides the sheet.
struct Encoding<'a> {
    workbook: &'a Workbook,
    keep: Option<&'a CellSet>,
    dialect: Dialect,
    names: &'a [&'a str],
    sheets: &'a [&'a str],
}

impl Encoding<'_> {
    /// The place in the table of formats of the number format of a cell that holds `value`, when the
    /// workbook calculates with precision as shown and the cell can hold a number: a calculation reads
    /// the number as the format shows it, and the compiled form holds no styles.
    fn place_cell_format(
        &self,
        pool: &mut Pool,
        sheet: usize,
        pos: CellPos,
        value: &ValueRef<'_>,
        has_formula: bool,
    ) -> Option<u32> {
        if !self.workbook.settings().precision_as_shown
            || !(has_formula || matches!(value, ValueRef::Number(_)))
        {
            return None;
        }
        let code = self.workbook.number_format_of(sheet, pos);
        (!code.is_empty() && code != "General").then(|| pool.place_format(code))
    }
}

/// The cells of one column, as they are written: the column, how many, the row of the last one and
/// the bytes of the cells.
struct Column {
    col: u32,
    cells: u64,
    last_row: u32,
    bytes: Vec<u8>,
}

fn put_value(out: &mut Vec<u8>, pool: &mut Pool, value: &ValueRef<'_>, has_formula: u8) {
    match value {
        ValueRef::Empty => out.push(NONE | has_formula),
        ValueRef::Number(number) => {
            let whole = number.fract() == 0.0
                && number.abs() < WHOLE_LIMIT
                && !(*number == 0.0 && number.is_sign_negative());
            if whole {
                out.push(WHOLE | has_formula);
                put(out, zigzag(numbers::whole(*number).unwrap_or(0)));
            } else {
                out.push(FLOAT | has_formula);
                out.extend_from_slice(&number.to_le_bytes());
            }
        }
        ValueRef::Bool(flag) => out.push(if *flag { TRUE } else { FALSE } | has_formula),
        ValueRef::Text(text) => {
            out.push(TEXT | has_formula);
            put(out, u64::from(pool.id(text)));
        }
        ValueRef::Error(kind) => {
            out.push(ERROR | has_formula);
            put(out, u64::from(pool.id(kind.as_text())));
        }
    }
}

/// Writes the hidden rows of a sheet as runs.
fn put_hidden_rows(body: &mut Vec<u8>, view: &sheetrs_core::SheetView<'_>) {
    let hidden: Vec<(u32, u32, LineVisibility)> = view
        .row_attrs()
        .filter(|(_, _, attrs)| attrs.visibility.is_hidden())
        .map(|(first, last, attrs)| (first, last, attrs.visibility))
        .collect();
    put(body, hidden.len() as u64);
    for (first, last, visibility) in hidden {
        put(body, u64::from(first));
        put(body, u64::from(last - first));
        body.push(u8::from(visibility == LineVisibility::Filtered));
    }
}

/// Writes the default width of the columns of a sheet and the columns that are hidden or have a
/// width of their own, which `CELL("width")` reads, as runs.
fn put_columns(body: &mut Vec<u8>, view: &sheetrs_core::SheetView<'_>) {
    put_size(body, view.default_column_width());
    let columns: Vec<(u32, u32, &LineAttrs)> = view
        .column_attrs()
        .filter(|(_, _, attrs)| attrs.visibility.is_hidden() || attrs.size.is_some())
        .collect();
    put(body, columns.len() as u64);
    for (first, last, attrs) in columns {
        put(body, u64::from(first));
        put(body, u64::from(last - first));
        body.push(u8::from(attrs.visibility.is_hidden()));
        put_size(body, attrs.size);
    }
}

/// Writes a width as its unit (0 none, 1 points, 2 characters) and its number.
fn put_size(body: &mut Vec<u8>, size: Option<Size>) {
    match size {
        None => body.push(0),
        Some(Size::Points(points)) => {
            body.push(1);
            body.extend_from_slice(&points.to_le_bytes());
        }
        Some(Size::Characters(characters)) => {
            body.push(2);
            body.extend_from_slice(&characters.to_le_bytes());
        }
    }
}

/// The array formulas of a sheet that stay, as first and last cell, text and whether the file
/// marks them dynamic, and the cells that the arrays cover.
type Arrays<'a> = (
    Vec<(CellPos, CellPos, &'a str, bool)>,
    std::collections::HashSet<CellPos>,
);

fn arrays_of<'a>(
    view: &sheetrs_core::SheetView<'a>,
    index: usize,
    keep: Option<&CellSet>,
) -> Arrays<'a> {
    let mut covered = view.array_members();
    let mut arrays = Vec::new();
    for (first, last) in view.array_areas() {
        let Some(FormulaRef::Text(text)) = view.get(*first).and_then(|cell| cell.formula) else {
            continue;
        };
        if keep.is_some_and(|set| !set.touches(index, *first, *last)) {
            continue;
        }
        covered.insert(*first);
        arrays.push((*first, *last, text, view.dynamic_arrays().contains(first)));
    }
    (arrays, covered)
}

/// What the workbook keeps of the documents its formulas refer to by number.
fn put_external_caches(out: &mut Vec<u8>, workbook: &Workbook) {
    put(out, workbook.external_links().len() as u64);
    for link in workbook.external_links() {
        put_text(out, &link.target);
    }
    let numbers = workbook.external_link_numbers();
    put(out, numbers.len() as u64);
    for (number, place) in numbers {
        put(out, number as u64);
        put(out, place as u64);
    }
    put(out, workbook.external_caches().count() as u64);
    for (number, cache) in workbook.external_caches() {
        put(out, number as u64);
        put(out, cache.sheets.len() as u64);
        for (name, cells) in &cache.sheets {
            put_text(out, name);
            put(out, cells.len() as u64);
            for (pos, value) in cells {
                put(out, u64::from(pos.row));
                put(out, u64::from(pos.col));
                match value {
                    CachedValue::Number(number) => {
                        out.push(0);
                        out.extend_from_slice(&number.to_bits().to_le_bytes());
                    }
                    CachedValue::Text(text) => {
                        out.push(1);
                        put_text(out, text);
                    }
                }
            }
        }
    }
}

fn get_external_caches(reader: &mut Reader<'_>, workbook: &mut Workbook) -> Result<(), Error> {
    let mut targets = Vec::new();
    for _ in 0..reader.count()? {
        let target = reader.text()?.to_owned();
        workbook.add_external_link(&target);
        targets.push(target);
    }
    for _ in 0..reader.count()? {
        let number = reader.count()?;
        let target = targets
            .get(reader.count()?)
            .ok_or(Error::Corrupt("a link that does not exist"))?;
        workbook.add_numbered_external_link(number, target);
    }
    for _ in 0..reader.count()? {
        let number = reader.count()?;
        let mut cache = ExternalCache::default();
        for _ in 0..reader.count()? {
            let name = reader.text()?.to_owned();
            let mut cells = BTreeMap::new();
            for _ in 0..reader.count()? {
                let pos = CellPos {
                    row: reader.small()?,
                    col: reader.small()?,
                };
                let value = if reader.byte()? == 0 {
                    let bits = <[u8; 8]>::try_from(reader.take(8)?)
                        .map_err(|_| Error::Corrupt("a number is short"))?;
                    CachedValue::Number(f64::from_bits(u64::from_le_bytes(bits)))
                } else {
                    CachedValue::Text(reader.text()?.to_owned())
                };
                cells.insert(pos, value);
            }
            cache.sheets.push((name, cells));
        }
        workbook.set_external_cache(number, cache);
    }
    Ok(())
}

/// The tables of the sheet, which structured references read.
fn put_tables(out: &mut Vec<u8>, view: &sheetrs_core::SheetView<'_>) {
    let tables = view.named_tables();
    put(out, tables.len() as u64);
    for table in tables {
        put_text(out, &table.name);
        let (first, last) = table.area;
        for number in [first.row, first.col, last.row, last.col] {
            put(out, u64::from(number));
        }
        out.push(u8::from(table.header));
        out.push(u8::from(table.totals));
        put(out, table.columns.len() as u64);
        for column in &table.columns {
            put_text(out, column);
        }
    }
}

fn encode_sheet(
    body: &mut Vec<u8>,
    pool: &mut Pool,
    counts: &mut Counts,
    context: &Encoding<'_>,
    index: usize,
    view: &sheetrs_core::SheetView<'_>,
) -> Result<(), Error> {
    put_text(body, view.name());
    body.push(visibility_code(view.visibility()));
    put_hidden_rows(body, view);
    put_columns(body, view);
    put_tables(body, view);

    let (arrays, covered) = arrays_of(view, index, context.keep);
    put(body, arrays.len() as u64);
    for (first, last, text, dynamic) in &arrays {
        for number in [first.row, first.col, last.row, last.col] {
            put(body, u64::from(number));
        }
        body.push(u8::from(*dynamic));
        put(body, u64::from(pool.id(text)));
        // The values the cells of the array hold, which the formula gave when it was calculated.
        for col in first.col..=last.col {
            for row in first.row..=last.row {
                let pos = CellPos { row, col };
                let value = view.get(pos).map_or(ValueRef::Empty, |cell| cell.value);
                let format = context.place_cell_format(pool, index, pos, &value, true);
                put_value(
                    body,
                    pool,
                    &value,
                    if format.is_some() { FORMAT } else { 0 },
                );
                if let Some(format) = format {
                    put(body, u64::from(format));
                }
            }
        }
        counts.formulas += 1;
        counts.kept += usize::try_from(
            u64::from(last.row - first.row + 1) * u64::from(last.col - first.col + 1),
        )
        .unwrap_or(usize::MAX);
    }

    let mut formulas = Formulas {
        dialect: context.dialect,
        names: context.names,
        sheets: context.sheets,
        groups: HashMap::new(),
    };
    let mut columns: Vec<u8> = Vec::new();
    let mut column_count = 0_u64;
    let mut current: Option<Column> = None;
    let mut flush = |current: &mut Option<Column>| {
        if let Some(column) = current.take() {
            put(&mut columns, u64::from(column.col));
            put(&mut columns, column.cells);
            columns.extend_from_slice(&column.bytes);
            column_count += 1;
        }
    };
    for (pos, cell) in view.cells_by_column() {
        counts.cells += 1;
        if covered.contains(&pos) || !context.keep.is_none_or(|set| set.contains(index, pos)) {
            continue;
        }
        counts.kept += 1;
        if current.as_ref().is_some_and(|column| column.col != pos.col) {
            flush(&mut current);
        }
        let column = current.get_or_insert_with(|| Column {
            col: pos.col,
            cells: 0,
            last_row: 0,
            bytes: Vec::new(),
        });
        let before = if column.cells == 0 {
            0
        } else {
            column.last_row + 1
        };
        put(&mut column.bytes, u64::from(pos.row - before));
        column.cells += 1;
        column.last_row = pos.row;
        let format =
            context.place_cell_format(pool, index, pos, &cell.value, cell.formula.is_some());
        let flags = if cell.formula.is_some() { FORMULA } else { 0 }
            | if format.is_some() { FORMAT } else { 0 };
        put_value(&mut column.bytes, pool, &cell.value, flags);
        if let Some(formula) = cell.formula {
            counts.formulas += 1;
            let text = formulas
                .text(view, pos, formula)
                .ok_or_else(|| Error::SharedFormula(view.name().to_owned()))?;
            put(&mut column.bytes, u64::from(pool.id(&text)));
        }
        if let Some(format) = format {
            put(&mut column.bytes, u64::from(format));
        }
    }
    flush(&mut current);
    put(body, column_count);
    body.extend_from_slice(&columns);
    Ok(())
}

fn put_settings(out: &mut Vec<u8>, workbook: &Workbook) {
    let settings = workbook.settings();
    match workbook.date_system() {
        DateSystem::Date1900 => out.push(0),
        DateSystem::Date1904 => out.push(1),
        DateSystem::Custom { zero } => {
            out.push(2);
            put(out, zigzag(zero));
        }
    }
    out.push(grammar_code(workbook.formula_grammar()));
    out.push(u8::from(settings.case_sensitive));
    out.push(u8::from(settings.whole_cell));
    out.push(search_code(settings.search));
    out.push(u8::from(settings.precision_as_shown));
    out.push(label_lookup_code(settings.label_lookup));
    out.push(line_breaks_code(settings.cell_line_breaks));
    out.push(u8::from(settings.iteration.enabled));
    put(out, u64::from(settings.iteration.steps));
    out.extend_from_slice(&settings.iteration.minimum_change.to_bits().to_le_bytes());
    put_text(
        out,
        &settings
            .locale
            .as_ref()
            .map(Locale::tag)
            .unwrap_or_default(),
    );
    put_text(out, &workbook.locale().tag());
    out.extend_from_slice(&workbook.digit_twips().to_le_bytes());
    out.extend_from_slice(&workbook.cell_style_digit_twips().to_le_bytes());
}

/// Which sheets of a workbook of `count` sheets the compiled form keeps: those that have a
/// rectangle in `keep`, all of them when it is `None`, and the first one when none has, so that
/// the compiled workbook is never empty.
pub(crate) fn sheets_kept(count: usize, keep: Option<&CellSet>) -> Vec<bool> {
    let mut kept: Vec<bool> = (0..count)
        .map(|sheet| keep.is_none_or(|set| set.uses(sheet)))
        .collect();
    if !kept.iter().any(|stays| *stays)
        && let Some(first) = kept.first_mut()
    {
        *first = true;
    }
    kept
}

/// Writes `workbook` as its compiled form, with the cells of `keep` only (all of them when it is
/// `None`) and the sheets that have some, in their order.
///
/// # Errors
///
/// [`Error::SharedFormula`] when a formula of a shared group cannot be written out.
pub fn encode(workbook: &Workbook, keep: Option<&CellSet>) -> Result<(Vec<u8>, Counts), Error> {
    let mut counts = Counts::default();
    let names: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Encoding {
        workbook,
        keep,
        dialect: dialect_of(workbook),
        names: &names,
        sheets: &sheets,
    };
    let mut pool = Pool::default();
    let mut body: Vec<u8> = Vec::new();

    let stays = sheets_kept(workbook.sheets().len(), keep);
    // The place that each sheet that stays has among those that stay.
    let places: Vec<Option<usize>> = stays
        .iter()
        .scan(0_usize, |next, stays| {
            Some(stays.then(|| {
                *next += 1;
                *next - 1
            }))
        })
        .collect();
    // A name of a sheet that goes can be reached from no cell that stays.
    let names_kept: Vec<_> = workbook
        .names()
        .iter()
        .filter_map(|name| match name.scope {
            None => Some((name, 0)),
            Some(scope) => places
                .get(scope)
                .copied()
                .flatten()
                .map(|place| (name, place + 1)),
        })
        .collect();
    put(&mut body, names_kept.len() as u64);
    for (name, scope) in names_kept {
        put_text(&mut body, &name.name);
        put(&mut body, scope as u64);
        put_text(&mut body, &name.expression);
        body.push(u8::from(name.hidden));
        put(&mut body, u64::from(name.base.row));
        put(&mut body, u64::from(name.base.col));
        let base_sheet = places.get(name.base_sheet).copied().flatten();
        put(&mut body, base_sheet.unwrap_or(0) as u64);
    }
    put_external_caches(&mut body, workbook);
    put(
        &mut body,
        stays.iter().filter(|stays| **stays).count() as u64,
    );
    for (index, view) in workbook.sheets().enumerate() {
        if stays[index] {
            encode_sheet(&mut body, &mut pool, &mut counts, &context, index, &view)?;
        } else {
            counts.cells += view.cells_by_column().count();
        }
    }

    // The modules of macro code are listed whatever the pruning keeps: the warning of the workbook
    // follows the formulas that stay.
    put(&mut body, workbook.macro_modules().len() as u64);
    for module in workbook.macro_modules() {
        body.push(match module.kind {
            MacroKind::Basic => 0,
            MacroKind::Vba => 1,
        });
        put_text(&mut body, &module.library);
        put_text(&mut body, &module.name);
    }

    let mut out = vec![VERSION];
    put_settings(&mut out, workbook);
    put(&mut out, pool.spans.len() as u64);
    for (start, length) in &pool.spans {
        put(&mut out, *length as u64);
        out.extend_from_slice(&pool.bytes[*start..*start + *length]);
    }
    put(&mut out, pool.formats.len() as u64);
    for text in &pool.formats {
        put(&mut out, u64::from(*text));
    }
    out.extend_from_slice(&body);
    Ok((out, counts))
}

struct Reader<'a> {
    bytes: &'a [u8],
    at: usize,
}

impl<'a> Reader<'a> {
    fn byte(&mut self) -> Result<u8, Error> {
        let byte = *self.bytes.get(self.at).ok_or(Error::Corrupt("cut short"))?;
        self.at += 1;
        Ok(byte)
    }

    fn number(&mut self) -> Result<u64, Error> {
        let mut number = 0_u64;
        let mut shift = 0;
        loop {
            let byte = self.byte()?;
            number |= u64::from(byte & 0x7f)
                .checked_shl(shift)
                .ok_or(Error::Corrupt("a number is too long"))?;
            if byte & 0x80 == 0 {
                return Ok(number);
            }
            shift += 7;
            if shift > 63 {
                return Err(Error::Corrupt("a number is too long"));
            }
        }
    }

    fn small(&mut self) -> Result<u32, Error> {
        u32::try_from(self.number()?).map_err(|_| Error::Corrupt("a number is out of range"))
    }

    fn count(&mut self) -> Result<usize, Error> {
        let count = usize::try_from(self.number()?)
            .map_err(|_| Error::Corrupt("a count is out of range"))?;
        if count > self.bytes.len() {
            return Err(Error::Corrupt("a count is larger than the data"));
        }
        Ok(count)
    }

    fn take(&mut self, length: usize) -> Result<&'a [u8], Error> {
        let end = self
            .at
            .checked_add(length)
            .filter(|end| *end <= self.bytes.len())
            .ok_or(Error::Corrupt("cut short"))?;
        let part = &self.bytes[self.at..end];
        self.at = end;
        Ok(part)
    }

    fn text(&mut self) -> Result<&'a str, Error> {
        let length = self.count()?;
        std::str::from_utf8(self.take(length)?).map_err(|_| Error::Corrupt("a text is not UTF-8"))
    }

    fn float(&mut self) -> Result<f64, Error> {
        let bytes: [u8; 8] = self
            .take(8)?
            .try_into()
            .map_err(|_| Error::Corrupt("cut short"))?;
        Ok(f64::from_le_bytes(bytes))
    }
}

fn get_settings(reader: &mut Reader<'_>, workbook: &mut Workbook) -> Result<(), Error> {
    let date_system = match reader.byte()? {
        0 => DateSystem::Date1900,
        1 => DateSystem::Date1904,
        2 => DateSystem::Custom {
            zero: unzigzag(reader.number()?),
        },
        _ => return Err(Error::Corrupt("a date system is unknown")),
    };
    workbook.set_date_system(date_system);
    workbook.set_formula_grammar(match reader.byte()? {
        0 => FormulaGrammar::Ooxml,
        1 => FormulaGrammar::OpenFormula,
        2 => FormulaGrammar::Native,
        _ => return Err(Error::Corrupt("a grammar is unknown")),
    });
    let mut settings = Settings {
        case_sensitive: reader.byte()? != 0,
        whole_cell: reader.byte()? != 0,
        search: match reader.byte()? {
            0 => SearchMode::Wildcards,
            1 => SearchMode::Regex,
            2 => SearchMode::Literal,
            _ => return Err(Error::Corrupt("a search mode is unknown")),
        },
        precision_as_shown: reader.byte()? != 0,
        label_lookup: match reader.byte()? {
            0 => LabelLookup::Automatic,
            1 => LabelLookup::Off,
            _ => return Err(Error::Corrupt("a label lookup is unknown")),
        },
        cell_line_breaks: match reader.byte()? {
            0 => CellLineBreaks::Dropped,
            1 => CellLineBreaks::Kept,
            _ => return Err(Error::Corrupt("a line break setting is unknown")),
        },
        iteration: Iteration {
            enabled: reader.byte()? != 0,
            steps: u16::try_from(reader.number()?).map_err(|_| Error::Corrupt("steps"))?,
            minimum_change: 0.0,
        },
        ..Settings::default()
    };
    settings.iteration.minimum_change = reader.float()?;
    let tag = reader.text()?;
    if !tag.is_empty() {
        settings.locale =
            Some(Locale::from_tag(tag).map_err(|_| Error::Corrupt("a locale is unknown"))?);
    }
    workbook.set_settings(settings);
    let calculation = reader.text()?;
    workbook.set_overrides(Overrides {
        locale: Some(
            Locale::from_tag(calculation).map_err(|_| Error::Corrupt("a locale is unknown"))?,
        ),
        ..Overrides::default()
    });
    workbook.set_digit_twips(reader.float()?);
    workbook.set_cell_style_digit_twips(reader.float()?);
    Ok(())
}

fn get_names(reader: &mut Reader<'_>) -> Result<Vec<NamedExpression>, Error> {
    let names = reader.count()?;
    let mut declared = Vec::with_capacity(names);
    for _ in 0..names {
        let name = reader.text()?.to_owned();
        let scope = match reader.number()? {
            0 => None,
            scope => Some(usize::try_from(scope - 1).map_err(|_| Error::Corrupt("a scope"))?),
        };
        let expression = reader.text()?.to_owned();
        let hidden = reader.byte()? != 0;
        let base = CellPos {
            row: reader.small()?,
            col: reader.small()?,
        };
        let base_sheet =
            usize::try_from(reader.number()?).map_err(|_| Error::Corrupt("a base sheet"))?;
        declared.push(NamedExpression {
            name,
            scope,
            expression,
            base,
            base_sheet,
            hidden,
        });
    }
    Ok(declared)
}

/// Reads the value that a tag says follows.
fn get_value<'a>(
    reader: &mut Reader<'_>,
    tag: u8,
    string: &impl Fn(u32) -> Result<&'a str, Error>,
) -> Result<ValueRef<'a>, Error> {
    Ok(match tag & KIND {
        NONE => ValueRef::Empty,
        FLOAT => ValueRef::Number(reader.float()?),
        WHOLE => ValueRef::Number(numbers::float(unzigzag(reader.number()?))),
        FALSE => ValueRef::Bool(false),
        TRUE => ValueRef::Bool(true),
        TEXT => ValueRef::Text(string(reader.small()?)?),
        ERROR => ValueRef::Error(ErrorKind::from_text(string(reader.small()?)?)),
        _ => return Err(Error::Corrupt("a value kind is unknown")),
    })
}

/// The value that a borrowed one holds, as the workbook gives it back.
fn owned(value: &ValueRef<'_>) -> Value {
    match value {
        ValueRef::Empty => Value::Empty,
        ValueRef::Number(number) => Value::Number(*number),
        ValueRef::Bool(flag) => Value::Bool(*flag),
        ValueRef::Text(text) => Value::Text((*text).into()),
        ValueRef::Error(kind) => Value::Error(kind.clone()),
    }
}

/// Reads a width that `put_size` wrote.
fn get_size(reader: &mut Reader<'_>) -> Result<Option<Size>, Error> {
    Ok(match reader.byte()? {
        0 => None,
        1 => Some(Size::Points(reader.float()?)),
        2 => Some(Size::Characters(reader.float()?)),
        _ => return Err(Error::Corrupt("a unit of width is unknown")),
    })
}

/// Reads the tables of the sheet.
fn get_tables(
    reader: &mut Reader<'_>,
    builder: &mut sheetrs_core::SheetBuilder<'_>,
) -> Result<(), Error> {
    for _ in 0..reader.count()? {
        let name = reader.text()?.to_owned();
        let area = (
            CellPos {
                row: reader.small()?,
                col: reader.small()?,
            },
            CellPos {
                row: reader.small()?,
                col: reader.small()?,
            },
        );
        let header = reader.byte()? != 0;
        let totals = reader.byte()? != 0;
        let columns = (0..reader.count()?)
            .map(|_| reader.text().map(str::to_owned))
            .collect::<Result<_, _>>()?;
        builder.add_table(sheetrs_core::Table {
            name,
            area,
            header,
            totals,
            columns,
        });
    }
    Ok(())
}

/// Reads the default width and the runs of columns that `put_columns` wrote into the sheet that
/// `builder` builds.
fn get_columns(
    reader: &mut Reader<'_>,
    builder: &mut sheetrs_core::SheetBuilder<'_>,
) -> Result<(), Error> {
    builder.set_default_column_width(get_size(reader)?);
    for _ in 0..reader.count()? {
        let first = reader.small()?;
        let last = first
            .checked_add(reader.small()?)
            .ok_or(Error::Corrupt("a run of columns"))?;
        let hidden = reader.byte()? != 0;
        let size = get_size(reader)?;
        builder.set_column_attrs(
            first,
            last,
            &LineAttrs {
                visibility: if hidden {
                    LineVisibility::Hidden
                } else {
                    LineVisibility::Shown
                },
                size,
                custom: size.is_some(),
                ..LineAttrs::default()
            },
        );
    }
    Ok(())
}

/// Reads the runs of hidden rows that `put_hidden_rows` wrote into the sheet that `builder` builds.
fn get_hidden_rows(
    reader: &mut Reader<'_>,
    builder: &mut sheetrs_core::SheetBuilder<'_>,
) -> Result<(), Error> {
    for _ in 0..reader.count()? {
        let first = reader.small()?;
        let last = first
            .checked_add(reader.small()?)
            .ok_or(Error::Corrupt("a run of rows"))?;
        let filtered = reader.byte()? != 0;
        builder.set_row_run(
            first,
            last,
            &LineAttrs {
                visibility: if filtered {
                    LineVisibility::Filtered
                } else {
                    LineVisibility::Hidden
                },
                ..LineAttrs::default()
            },
        );
    }
    Ok(())
}

fn get_sheet(
    reader: &mut Reader<'_>,
    workbook: &mut Workbook,
    table: &[&str],
    styles: &[u32],
) -> Result<Vec<(CellPos, Value)>, Error> {
    let mut pending = Vec::new();
    let style = |reader: &mut Reader<'_>| -> Result<u32, Error> {
        styles
            .get(usize::try_from(reader.number()?).unwrap_or(usize::MAX))
            .copied()
            .ok_or(Error::Corrupt("a format is not in the table"))
    };
    let string = |id: u32| {
        table
            .get(usize::try_from(id).unwrap_or(usize::MAX))
            .copied()
            .ok_or(Error::Corrupt("a text is not in the table"))
    };
    let mut builder = workbook.sheet_builder(reader.text()?);
    builder.set_visibility(match reader.byte()? {
        0 => Visibility::Visible,
        1 => Visibility::Hidden,
        2 => Visibility::VeryHidden,
        _ => return Err(Error::Corrupt("a visibility is unknown")),
    });
    get_hidden_rows(reader, &mut builder)?;
    get_columns(reader, &mut builder)?;
    get_tables(reader, &mut builder)?;
    for _ in 0..reader.count()? {
        let first = CellPos {
            row: reader.small()?,
            col: reader.small()?,
        };
        let last = CellPos {
            row: reader.small()?,
            col: reader.small()?,
        };
        let dynamic = reader.byte()? != 0;
        let text = string(reader.small()?)?;
        if last.row < first.row || last.col < first.col {
            return Err(Error::Corrupt("an array is upside down"));
        }
        // Every cell of the area has a value after it, so an area larger than what is left of the
        // bytes is not one.
        let cells = u64::from(last.row - first.row + 1) * u64::from(last.col - first.col + 1);
        if cells > u64::try_from(reader.bytes.len() - reader.at).unwrap_or(0) {
            return Err(Error::Corrupt("an array is larger than the data"));
        }
        builder.fill_array(first, last, text)?;
        if dynamic {
            builder.mark_dynamic_array(first);
        }
        for col in first.col..=last.col {
            for row in first.row..=last.row {
                let tag = reader.byte()?;
                let value = get_value(reader, tag, &string)?;
                if tag & FORMAT != 0 {
                    builder.set_cell_style(CellPos { row, col }, style(reader)?);
                }
                pending.push((CellPos { row, col }, owned(&value)));
            }
        }
    }
    for _ in 0..reader.count()? {
        let col = reader.small()?;
        let cells = reader.count()?;
        let mut row = 0_u32;
        for index in 0..cells {
            let step = reader.small()?;
            row = if index == 0 {
                step
            } else {
                row.checked_add(1)
                    .and_then(|next| next.checked_add(step))
                    .ok_or(Error::Corrupt("a row"))?
            };
            let tag = reader.byte()?;
            let value = get_value(reader, tag, &string)?;
            let formula = if tag & FORMULA != 0 {
                Some(FormulaRef::Text(string(reader.small()?)?))
            } else {
                None
            };
            if tag & FORMAT != 0 {
                builder.set_cell_style(CellPos { row, col }, style(reader)?);
            }
            builder.set_view(CellPos { row, col }, &value, formula, false)?;
        }
    }
    builder.finish();
    Ok(pending)
}

/// Builds the workbook that a compiled form holds.
///
/// # Errors
///
/// [`Error::Corrupt`] when the bytes are not a compiled form of this version and [`Error::Limit`]
/// when the workbook does not fit the store of cells.
pub fn decode(bytes: &[u8]) -> Result<Workbook, Error> {
    let mut reader = Reader { bytes, at: 0 };
    if reader.byte()? != VERSION {
        return Err(Error::Corrupt("another version"));
    }
    let mut workbook = Workbook::new();
    get_settings(&mut reader, &mut workbook)?;
    let strings = reader.count()?;
    let mut table: Vec<&str> = Vec::with_capacity(strings);
    for _ in 0..strings {
        table.push(reader.text()?);
    }
    let mut styles = Vec::new();
    for _ in 0..reader.count()? {
        let code = table
            .get(usize::try_from(reader.number()?).unwrap_or(usize::MAX))
            .copied()
            .ok_or(Error::Corrupt("a text is not in the table"))?;
        styles.push(workbook.style_for_format(code));
    }
    let declared = get_names(&mut reader)?;
    get_external_caches(&mut reader, &mut workbook)?;
    for _ in 0..reader.count()? {
        let pending = get_sheet(&mut reader, &mut workbook, &table, &styles)?;
        // A filled array starts with no results; the ones the form holds are put back, which also
        // leaves its cells as calculated and not as waiting to be.
        let sheet = workbook.sheets().len() - 1;
        for (pos, value) in pending {
            workbook.set_result(sheet, pos, &value)?;
        }
    }
    for _ in 0..reader.count()? {
        let kind = match reader.byte()? {
            0 => MacroKind::Basic,
            1 => MacroKind::Vba,
            _ => return Err(Error::Corrupt("a kind of macro module that does not exist")),
        };
        let library = reader.text()?.to_owned();
        let name = reader.text()?.to_owned();
        workbook.add_macro_module(MacroModule {
            kind,
            library,
            name,
        });
    }
    for name in declared {
        workbook.define_name(name);
    }
    Ok(workbook)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn unsigned_numbers_are_decoded_as_they_were_encoded() {
        for number in [0_u64, 1, 127, 128, 300, u64::from(u32::MAX), u64::MAX] {
            let mut out = Vec::new();
            put(&mut out, number);
            let mut reader = Reader { bytes: &out, at: 0 };
            assert_eq!(reader.number().ok(), Some(number));
        }
    }

    #[test]
    fn signed_numbers_are_decoded_as_they_were_encoded() {
        for number in [0_i64, 1, -1, 2, -2, i64::MAX, i64::MIN] {
            assert_eq!(unzigzag(zigzag(number)), number);
        }
    }

    /// A workbook of the Arial font of 12 points with hidden, sized and default-sized columns, and the one that
    /// decoding its encoding gives.
    fn encoded_widths() -> Result<(Workbook, Workbook), Error> {
        let mut workbook = Workbook::new();
        workbook.set_default_font("Arial", 12.0);
        workbook.set_cell_style_digit_twips(111.0);
        let mut sheet = workbook.sheet_builder("S1");
        let line = |visibility, size| LineAttrs {
            visibility,
            size,
            custom: size.is_some(),
            ..LineAttrs::default()
        };
        sheet.set_column_attrs(0, 1, &line(LineVisibility::Hidden, None));
        sheet.set_column_attrs(3, 3, &line(LineVisibility::Shown, Some(Size::Points(40.5))));
        sheet.set_column_attrs(
            5,
            6,
            &line(LineVisibility::Hidden, Some(Size::Characters(12.25))),
        );
        sheet.set_default_column_width(Some(Size::Points(48.2)));
        sheet.finish();
        let (bytes, _) = encode(&workbook, None)?;
        let decoded = decode(&bytes)?;
        Ok((workbook, decoded))
    }

    #[test]
    fn the_digit_width_of_the_font_survives_encoding() -> Result<(), Error> {
        let (_, decoded) = encoded_widths()?;
        assert_eq!(decoded.digit_twips().to_bits(), 133.0_f64.to_bits());
        Ok(())
    }

    #[test]
    fn the_digit_width_of_the_cell_style_survives_encoding() -> Result<(), Error> {
        let (_, decoded) = encoded_widths()?;
        assert_eq!(
            decoded.cell_style_digit_twips().to_bits(),
            111.0_f64.to_bits()
        );
        Ok(())
    }

    #[test]
    fn column_widths_survive_encoding() -> Result<(), Error> {
        let (workbook, decoded) = encoded_widths()?;
        let columns = |workbook: &Workbook| -> Vec<(u32, u32, LineAttrs)> {
            workbook
                .sheets()
                .flat_map(|view| {
                    view.column_attrs()
                        .map(|(first, last, attrs)| (first, last, attrs.clone()))
                        .collect::<Vec<_>>()
                })
                .collect()
        };
        assert_eq!(columns(&decoded), columns(&workbook));
        Ok(())
    }

    #[test]
    fn default_column_widths_survive_encoding() -> Result<(), Error> {
        let (workbook, decoded) = encoded_widths()?;
        let defaults = |workbook: &Workbook| -> Vec<Option<Size>> {
            workbook
                .sheets()
                .map(|view| view.default_column_width())
                .collect()
        };
        assert_eq!(defaults(&decoded), defaults(&workbook));
        Ok(())
    }

    #[test]
    fn a_model_cut_short_is_corrupt() {
        assert!(matches!(decode(&[VERSION, 0]), Err(Error::Corrupt(_))));
    }

    #[test]
    fn an_empty_model_is_corrupt() {
        assert!(matches!(decode(&[]), Err(Error::Corrupt(_))));
    }
}
