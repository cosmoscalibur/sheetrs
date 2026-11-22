//! The structure of `content.xml`: tables, rows, cells and the paragraphs of their text.

use std::collections::{HashMap, HashSet};
use std::io::BufRead;

use sheetrs_core::{
    CellPos, DateSystem, FormulaRef, LineAttrs, LineVisibility, MAX_COLS, MAX_ROWS,
    NamedExpression, Settings, SheetBuilder, Size, ValueRef, Visibility, Workbook,
};
use sheetrs_io::{DateRules, integer_prefix, iso_day};

use crate::Error;
use crate::calculation;
use crate::tokens::{Attrs, Tag, Token, Tokens};
use crate::value::{Scalar, scalar};

/// The most bytes the text of one paragraph may hold when it holds `text:s` elements.
const MAX_TEXT_BYTES: usize = 1 << 24;
/// The most elements one paragraph may nest, beyond which the reader stops.
const MAX_NESTING: usize = 256;
/// The functions whose cells `LibreOffice` calculates again on load even when they cache a text.
const RECALCULATED_FUNCTIONS: [&str; 11] = [
    "NOW",
    "TODAY",
    "RAND",
    "RANDBETWEEN",
    "OFFSET",
    "INDIRECT",
    "INFO",
    "CELL",
    "HYPERLINK",
    "FORMULA",
    "DDE",
];
/// The error that a dynamic array caches when its spill is blocked.
const SPILL_ERROR: &str = "#SPILL!";
/// The most columns an array formula may span; a greater count drops the cell.
const MAX_MATRIX_COLUMNS: u32 = 32_767;
/// The most cells that a table may hold, repeated ones included.
pub(crate) const MAX_TABLE_CELLS: u64 = 1 << 26;

/// What the reader knows of the document while it reads the tables.
struct Document {
    system: DateSystem,
    /// Whether each table style shows its sheet, as its first definition says.
    shown_styles: HashMap<String, bool>,
    /// The size that each row style gives, as its first definition says.
    row_styles: HashMap<String, Extent>,
    /// The size that each column style gives, as its first definition says.
    column_styles: HashMap<String, Extent>,
}

/// The size that a row or column style gives.
#[derive(Clone, Copy)]
struct Extent {
    /// The height or width, in points.
    points: Option<f64>,
    /// Whether `LibreOffice` fits the size to the contents instead of keeping this one.
    optimal: bool,
}

/// A length such as `0.452cm`, `5mm`, `12pt`, `0.2in`, `1pc` or `16px`, in points.
fn length_points(text: &str) -> Option<f64> {
    let text = text.trim();
    let split = text.find(|c: char| c.is_ascii_alphabetic())?;
    let number: f64 = text[..split].trim().parse().ok()?;
    let factor = match &text[split..] {
        "cm" => 72.0 / 2.54,
        "mm" => 72.0 / 25.4,
        "in" => 72.0,
        "pt" => 1.0,
        "pc" => 12.0,
        "px" => 0.75,
        _ => return None,
    };
    Some(number * factor).filter(|points| points.is_finite() && *points >= 0.0)
}

impl Extent {
    fn of(size: Option<&str>, optimal: Option<&str>) -> Self {
        Self {
            points: size.and_then(length_points),
            optimal: optimal == Some("true"),
        }
    }
}

/// What the `table:visibility` of a row or a column makes of it; a column that a filter hides is
/// hidden, since only a row is filtered.
fn line_visibility(visibility: Option<&str>, row: bool) -> LineVisibility {
    match visibility {
        Some("filter") if row => LineVisibility::Filtered,
        Some("collapse" | "filter") => LineVisibility::Hidden,
        _ => LineVisibility::Shown,
    }
}

/// The attributes of a row or column from its `table:visibility` and the style it names.
fn line_attrs(visibility: LineVisibility, extent: Option<&Extent>) -> LineAttrs {
    let size = extent
        .filter(|extent| !extent.optimal)
        .and_then(|extent| extent.points);
    LineAttrs {
        visibility,
        size: size.map(Size::Points),
        custom: size.is_some(),
        extra: String::new(),
    }
}

/// The documents that formulas refer to, each once, in the order they were found.
#[derive(Default)]
struct Links {
    seen: HashSet<String>,
    found: Vec<String>,
}

impl Links {
    fn add(&mut self, target: String) {
        if self.seen.insert(target.clone()) {
            self.found.push(target);
        }
    }
}

/// How an array formula marks the cells it fills.
enum Matrix {
    /// The cell is not an array formula.
    Absent,
    /// The size is not one the sheet holds: the cell is dropped.
    Dropped,
    Area {
        columns: u32,
        rows: u32,
    },
}

/// A cell of the row being read.
struct CellData {
    scalar: Scalar,
    formula: Option<String>,
    stale: bool,
    matrix: Matrix,
    /// Whether the cell caches `#SPILL!`, which is how a dynamic array that is blocked is saved.
    spill_cached: bool,
    /// The columns the cell stands for.
    repeat: u64,
}

/// Adds to `links` the documents that the references of `formula` name: a quoted address
/// followed by `#`, outside the text of the formula.
fn external_documents(formula: &str, links: &mut Links) {
    if !formula.contains('\'') {
        return;
    }
    let mut rest = formula;
    while let Some(at) = rest.find(['\'', '"']) {
        let quote = rest.as_bytes().get(at).copied().unwrap_or(b'"');
        let quote_char = char::from(quote);
        let inside = rest.get(at + 1..).unwrap_or_default();
        // The quote closes at the first one that is not doubled.
        let mut end = 0;
        let mut doubled = false;
        let closed = loop {
            let Some(close) = inside.get(end..).and_then(|tail| tail.find(quote_char)) else {
                break None;
            };
            let close = end + close;
            if inside
                .get(close + 1..)
                .is_some_and(|tail| tail.starts_with(quote_char))
            {
                doubled = true;
                end = close + 2;
            } else {
                break Some(close);
            }
        };
        let Some(close) = closed else { return };
        let tail = inside.get(close + 1..).unwrap_or_default();
        if quote == b'\'' && tail.starts_with('#') {
            let name = inside.get(..close).unwrap_or_default();
            links.add(if doubled {
                name.replace("''", "'")
            } else {
                name.to_owned()
            });
        }
        rest = tail;
    }
}

pub(crate) fn parse<R: BufRead>(source: R, workbook: &mut Workbook) -> Result<(), Error> {
    let mut tokens = Tokens::new(source, crate::CONTENT_PART);
    let mut document = Document {
        system: DateSystem::Date1900,
        shown_styles: HashMap::new(),
        row_styles: HashMap::new(),
        column_styles: HashMap::new(),
    };
    let mut style: Option<(String, String)> = None;
    let mut links = Links::default();
    let mut settings = Settings::ods_absent();
    workbook.set_settings(settings.clone());
    loop {
        match tokens.next()? {
            Token::Eof => {
                for target in &links.found {
                    workbook.add_external_link(target);
                }
                return Ok(());
            }
            Token::Start(Tag::Style, attrs) => {
                style = attrs
                    .name
                    .map(|name| (name, attrs.family.unwrap_or_default()));
            }
            Token::End(Tag::Style) => style = None,
            Token::Start(Tag::TableProperties, attrs)
            | Token::Empty(Tag::TableProperties, attrs) => {
                if let Some((name, family)) = &style
                    && family == "table"
                {
                    document
                        .shown_styles
                        .entry(name.clone())
                        .or_insert(attrs.display.as_deref() != Some("false"));
                }
            }
            Token::Start(Tag::RowProperties, attrs) | Token::Empty(Tag::RowProperties, attrs) => {
                if let Some((name, family)) = &style
                    && family == "table-row"
                {
                    document.row_styles.entry(name.clone()).or_insert_with(|| {
                        Extent::of(
                            attrs.row_height.as_deref(),
                            attrs.optimal_row_height.as_deref(),
                        )
                    });
                }
            }
            Token::Start(Tag::ColumnProperties, attrs)
            | Token::Empty(Tag::ColumnProperties, attrs) => {
                if let Some((name, family)) = &style
                    && family == "table-column"
                {
                    document
                        .column_styles
                        .entry(name.clone())
                        .or_insert_with(|| {
                            Extent::of(
                                attrs.column_width.as_deref(),
                                attrs.optimal_column_width.as_deref(),
                            )
                        });
                }
            }
            Token::Start(Tag::CalculationSettings, attrs)
            | Token::Empty(Tag::CalculationSettings, attrs) => {
                calculation::read_settings(&mut settings, &attrs.calculation);
                workbook.set_settings(settings.clone());
            }
            Token::Start(Tag::Iteration, attrs) | Token::Empty(Tag::Iteration, attrs) => {
                calculation::read_iteration(&mut settings, &attrs.calculation);
                workbook.set_settings(settings.clone());
            }
            Token::Start(Tag::NullDate, attrs) | Token::Empty(Tag::NullDate, attrs) => {
                document.system = null_date(attrs.null_date.as_deref());
                workbook.set_date_system(document.system);
            }
            Token::Start(Tag::NamedExpressions, _) => {
                for (name, expression) in read_names(&mut tokens)? {
                    workbook.define_name_replacing(NamedExpression {
                        name,
                        scope: None,
                        expression,
                        hidden: false,
                    });
                }
            }
            Token::Start(Tag::Table, attrs) => {
                parse_table(&mut tokens, workbook, &document, &attrs, false, &mut links)?;
            }
            Token::Empty(Tag::Table, attrs) => {
                parse_table(&mut tokens, workbook, &document, &attrs, true, &mut links)?;
            }
            _ => {}
        }
    }
}

/// The date system of a `table:null-date`: the date it holds, or the 1900 system when the text
/// is not a date.
fn null_date(text: Option<&str>) -> DateSystem {
    let days_from_epoch =
        text.and_then(|text| iso_day(text, DateSystem::Custom { zero: 0 }, DateRules::ODS));
    match days_from_epoch {
        Some(-25_569) | None => DateSystem::Date1900,
        Some(-24_107) => DateSystem::Date1904,
        Some(zero) => DateSystem::Custom { zero },
    }
}

fn parse_table<R: BufRead>(
    tokens: &mut Tokens<R>,
    workbook: &mut Workbook,
    document: &Document,
    attrs: &Attrs,
    empty: bool,
    links: &mut Links,
) -> Result<(), Error> {
    let mut sheet = workbook.sheet_builder(attrs.name.clone().unwrap_or_default());
    if attrs
        .style_name
        .as_ref()
        .is_some_and(|style| document.shown_styles.get(style) == Some(&false))
    {
        sheet.set_visibility(Visibility::Hidden);
    }
    let mut names = Vec::new();
    if !empty {
        parse_rows(tokens, document, &mut sheet, links, &mut names)?;
    }
    sheet.finish();
    let scope = workbook.sheets().len().checked_sub(1);
    for (name, expression) in names {
        workbook.define_name_replacing(NamedExpression {
            name,
            scope,
            expression,
            hidden: false,
        });
    }
    Ok(())
}

/// The names of the list just opened, as (name, expression), up to the end of the list: the
/// address of a range, or the expression of the name.
fn read_names<R: BufRead>(tokens: &mut Tokens<R>) -> Result<Vec<(String, String)>, Error> {
    let mut names = Vec::new();
    loop {
        match tokens.next()? {
            Token::Start(tag @ (Tag::NamedRange | Tag::NamedExpression), attrs) => {
                names.push(named(tag, attrs));
                tokens.skip()?;
            }
            Token::Empty(tag @ (Tag::NamedRange | Tag::NamedExpression), attrs) => {
                names.push(named(tag, attrs));
            }
            Token::Start(..) => tokens.skip()?,
            Token::End(Tag::NamedExpressions) | Token::Eof => return Ok(names),
            _ => {}
        }
    }
}

fn named(tag: Tag, attrs: Attrs) -> (String, String) {
    let expression = if tag == Tag::NamedRange {
        attrs.range_address
    } else {
        attrs.expression
    };
    (
        attrs.name.unwrap_or_default(),
        expression.unwrap_or_default(),
    )
}

/// Reads the rows of the table just opened into `sheet`, up to the end of the table.
fn parse_rows<R: BufRead>(
    tokens: &mut Tokens<R>,
    document: &Document,
    sheet: &mut SheetBuilder<'_>,
    links: &mut Links,
    names: &mut Vec<(String, String)>,
) -> Result<(), Error> {
    let mut next_row: u64 = 0;
    let mut next_column: u64 = 0;
    let mut written: u64 = 0;
    loop {
        match tokens.next()? {
            Token::Start(Tag::Row, attrs) => {
                let repeat = repeated(attrs.rows_repeated.as_deref());
                record_rows(sheet, document, next_row, repeat, &attrs);
                let cells = parse_row(tokens, document, links)?;
                emit_row(sheet, next_row, repeat, &cells, &mut written)?;
                next_row += repeat;
            }
            Token::Empty(Tag::Row, attrs) => {
                let repeat = repeated(attrs.rows_repeated.as_deref());
                record_rows(sheet, document, next_row, repeat, &attrs);
                next_row += repeat;
            }
            Token::Start(Tag::Column, attrs) => {
                next_column += record_columns(sheet, document, next_column, &attrs);
                tokens.skip()?;
            }
            Token::Empty(Tag::Column, attrs) => {
                next_column += record_columns(sheet, document, next_column, &attrs);
            }
            Token::Start(Tag::RowContainer | Tag::ColumnContainer, _)
            | Token::End(Tag::RowContainer | Tag::ColumnContainer) => {}
            Token::Start(Tag::NamedExpressions, _) => names.extend(read_names(tokens)?),
            Token::Start(..) => tokens.skip()?,
            Token::End(Tag::Table) | Token::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

/// Records the attributes of the `repeat` rows that start at `first`.
fn record_rows(
    sheet: &mut SheetBuilder<'_>,
    document: &Document,
    first: u64,
    repeat: u64,
    attrs: &Attrs,
) {
    let found = line_attrs(
        line_visibility(attrs.visibility.as_deref(), true),
        attrs
            .style_name
            .as_ref()
            .and_then(|name| document.row_styles.get(name)),
    );
    if let Some(range) = clamp(first, repeat, MAX_ROWS)
        && !found.is_default()
    {
        sheet.set_row_run(range.0, range.1, &found);
    }
}

/// Records the attributes of the columns of a `table:table-column` that starts at `first`, and
/// returns how many columns it stands for.
fn record_columns(
    sheet: &mut SheetBuilder<'_>,
    document: &Document,
    first: u64,
    attrs: &Attrs,
) -> u64 {
    let repeat = repeated(attrs.columns_repeated.as_deref());
    let found = line_attrs(
        line_visibility(attrs.visibility.as_deref(), false),
        attrs
            .style_name
            .as_ref()
            .and_then(|name| document.column_styles.get(name)),
    );
    if let Some(range) = clamp(first, repeat, MAX_COLS)
        && !found.is_default()
    {
        sheet.set_column_attrs(range.0, range.1, &found);
    }
    repeat
}

/// The first and last line of the `repeat` lines that start at `first`, cut at the `limit` lines
/// of the sheet; `None` when none is inside it.
fn clamp(first: u64, repeat: u64, limit: u32) -> Option<(u32, u32)> {
    let last = first
        .saturating_add(repeat)
        .saturating_sub(1)
        .min(u64::from(limit) - 1);
    Some((u32::try_from(first).ok()?, u32::try_from(last).ok()?))
        .filter(|(first, last)| first <= last)
}

/// The cells of the row just opened, each with the column it starts at.
fn parse_row<R: BufRead>(
    tokens: &mut Tokens<R>,
    document: &Document,
    links: &mut Links,
) -> Result<Vec<(u64, CellData)>, Error> {
    let mut cells = Vec::new();
    let mut column: u64 = 0;
    loop {
        let (attrs, paragraphs) = match tokens.next()? {
            Token::Start(Tag::Cell | Tag::CoveredCell, attrs) => {
                let paragraphs = cell_paragraphs(tokens)?;
                (attrs, paragraphs)
            }
            Token::Empty(Tag::Cell | Tag::CoveredCell, attrs) => (attrs, Vec::new()),
            Token::Start(..) => {
                tokens.skip()?;
                continue;
            }
            Token::End(Tag::Row) | Token::Eof => return Ok(cells),
            _ => continue,
        };
        let cell = cell_data(&attrs, &paragraphs, document);
        if let Some(text) = &cell.formula {
            external_documents(text, links);
        }
        let repeat = cell.repeat;
        if cell.scalar != Scalar::Empty || cell.formula.is_some() {
            cells.push((column, cell));
        }
        column += repeat;
    }
}

/// The paragraphs of the cell just opened, read up to its end.
fn cell_paragraphs<R: BufRead>(tokens: &mut Tokens<R>) -> Result<Vec<String>, Error> {
    let mut paragraphs = Vec::new();
    loop {
        match tokens.next()? {
            Token::Start(Tag::Paragraph, _) => paragraphs.push(paragraph(tokens)?),
            Token::Empty(Tag::Paragraph, _) => paragraphs.push(String::new()),
            Token::Start(..) => tokens.skip()?,
            Token::End(_) | Token::Eof => return Ok(paragraphs),
            _ => {}
        }
    }
}

/// Where in a paragraph the text being read is: `LibreOffice` takes tabs and line breaks only
/// from the paragraph itself, and drops the content of a span or link inside either.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Inline {
    Paragraph,
    Span,
    Link,
}

/// The text of the paragraph just opened: its characters, with each `text:s`, `text:tab` and
/// `text:line-break` as the characters they stand for.
fn paragraph<R: BufRead>(tokens: &mut Tokens<R>) -> Result<String, Error> {
    let mut text = String::new();
    inline(tokens, Inline::Paragraph, &mut text, 0)?;
    Ok(normalize_line_breaks(&text))
}

/// Appends the text of the element just opened, read up to its end, to `text`.
fn inline<R: BufRead>(
    tokens: &mut Tokens<R>,
    place: Inline,
    text: &mut String,
    depth: usize,
) -> Result<(), Error> {
    if depth > MAX_NESTING {
        return Err(Error::malformed(
            tokens.part(),
            "elements nested too deeply",
        ));
    }
    let start = text.len();
    loop {
        match tokens.next()? {
            Token::Text(content) => text.push_str(&content),
            Token::Start(Tag::Space, attrs) | Token::Empty(Tag::Space, attrs) => {
                let count = integer_prefix(attrs.count.as_deref().unwrap_or("1")).max(1);
                let count = usize::try_from(count).unwrap_or(1);
                if text.len().saturating_add(count) > MAX_TEXT_BYTES {
                    return Err(Error::malformed(
                        tokens.part(),
                        "the text of a paragraph is too long",
                    ));
                }
                text.extend(std::iter::repeat_n(' ', count));
            }
            Token::Start(Tag::Tab, _) | Token::Empty(Tag::Tab, _) if place == Inline::Paragraph => {
                text.push('\t');
            }
            Token::Start(Tag::LineBreak, _) | Token::Empty(Tag::LineBreak, _)
                if place == Inline::Paragraph =>
            {
                text.push('\n');
            }
            Token::Start(Tag::Span, _) if place == Inline::Paragraph => {
                inline(tokens, Inline::Span, text, depth + 1)?;
            }
            Token::Start(Tag::Link, _) if place != Inline::Link => {
                inline(tokens, Inline::Link, text, depth + 1)?;
            }
            Token::Start(Tag::Aside | Tag::Span | Tag::Link, _) => tokens.skip()?,
            Token::Start(..) => inline(tokens, place, text, depth + 1)?,
            Token::End(_) | Token::Eof => break,
            Token::Empty(..) => {}
        }
    }
    // A link without text still takes the place of one character.
    if place == Inline::Link && text.len() == start {
        text.push(' ');
    }
    Ok(())
}

/// A carriage return and a carriage return with a line feed are line feeds, as XML 1.0 says.
fn normalize_line_breaks(text: &str) -> String {
    if text.contains('\r') {
        text.replace("\r\n", "\n").replace('\r', "\n")
    } else {
        text.to_owned()
    }
}

/// The count of a `number-*-repeated` attribute: the integer it starts with, or one when that
/// is not a positive number.
fn repeated(attribute: Option<&str>) -> u64 {
    u64::try_from(integer_prefix(attribute.unwrap_or("1")).max(1)).unwrap_or(1)
}

fn cell_data(attrs: &Attrs, paragraphs: &[String], document: &Document) -> CellData {
    // A formula that is only the prefix of a grammar leaves the cell empty, whatever it caches.
    let prefix_only = attrs
        .grammar
        .as_ref()
        .zip(attrs.formula.as_deref())
        .is_some_and(|((prefix, _), text)| text.strip_prefix(prefix.as_str()) == Some(":"));
    let (scalar, cached) = if prefix_only {
        (Scalar::Empty, false)
    } else {
        scalar(attrs, paragraphs, document.system)
    };
    // A number is kept only when the cell names a style of its own, whether that style exists or
    // not; one without it is calculated again.
    let cached = cached && (attrs.style_name.is_some() || !matches!(scalar, Scalar::Number(_)));
    let formula = attrs.formula.clone().filter(|_| !prefix_only);
    let matrix = match (&formula, &attrs.matrix_columns, &attrs.matrix_rows) {
        (Some(_), None, None) | (None, ..) => Matrix::Absent,
        (Some(_), columns, rows) => {
            let size = |text: &Option<String>| {
                u32::try_from(integer_prefix(text.as_deref().unwrap_or(""))).ok()
            };
            match (size(columns), size(rows)) {
                (Some(columns @ 1..=MAX_MATRIX_COLUMNS), Some(rows @ 1..)) => {
                    Matrix::Area { columns, rows }
                }
                _ => Matrix::Dropped,
            }
        }
    };
    CellData {
        // A formula cell is read once, whatever the repeat count says.
        repeat: if formula.is_some() {
            1
        } else {
            repeated(attrs.columns_repeated.as_deref())
        },
        // Only a text or a number cached with its cell is kept, and only when the formula
        // compiles; every other result is recalculated.
        stale: formula.as_deref().is_some_and(|text| {
            !cached
                || sheetrs_io::calls_any(text, &RECALCULATED_FUNCTIONS)
                || !sheetrs_formula::keeps_cached_result(
                    text,
                    attrs
                        .grammar
                        .as_ref()
                        .map(|(prefix, grammar)| (prefix.as_str(), *grammar))
                        .as_slice(),
                )
        }),
        scalar,
        formula,
        matrix,
        spill_cached: attrs.calcext_type.as_deref() == Some("error")
            && paragraphs.iter().map(String::as_str).eq([SPILL_ERROR]),
    }
}

/// How many cells `cell`, which starts at column `start`, stands for in one row.
fn cell_count(start: u64, cell: &CellData) -> u64 {
    let columns = u64::from(MAX_COLS).saturating_sub(start);
    match &cell.matrix {
        Matrix::Dropped => 0,
        Matrix::Area {
            columns: width,
            rows,
        } => u64::from(*width).min(columns) * u64::from((*rows).min(MAX_ROWS)),
        Matrix::Absent => cell.repeat.min(columns),
    }
}

/// Writes the cells of a row, repeated `repeat` times, into `sheet`.
fn emit_row(
    sheet: &mut SheetBuilder<'_>,
    first_row: u64,
    repeat: u64,
    cells: &[(u64, CellData)],
    written: &mut u64,
) -> Result<(), Error> {
    if cells.is_empty() {
        return Ok(());
    }
    // The cells are counted before any is written, so that a file that stands for far more cells
    // than it has bytes is refused at once.
    let rows = repeat.min(u64::from(MAX_ROWS).saturating_sub(first_row));
    let per_row: u64 = cells
        .iter()
        .map(|(start, cell)| cell_count(*start, cell))
        .sum();
    *written = written.saturating_add(rows.saturating_mul(per_row));
    if *written > MAX_TABLE_CELLS {
        return Err(Error::TooManyCells(MAX_TABLE_CELLS));
    }
    for row in first_row..first_row.saturating_add(repeat) {
        let Ok(row) = u32::try_from(row) else { break };
        if row >= MAX_ROWS {
            break;
        }
        for (start, cell) in cells {
            for column in *start..start.saturating_add(cell.repeat) {
                let Ok(col) = u32::try_from(column) else {
                    break;
                };
                if col >= MAX_COLS {
                    break;
                }
                emit_cell(sheet, CellPos { row, col }, cell)?;
            }
        }
    }
    Ok(())
}

fn emit_cell(sheet: &mut SheetBuilder<'_>, pos: CellPos, cell: &CellData) -> Result<(), Error> {
    match (&cell.matrix, &cell.formula) {
        (Matrix::Dropped, _) => {}
        (Matrix::Area { columns, rows }, Some(text)) => {
            // An area that starts inside the sheet and reaches past its edge is cut there.
            let last = CellPos {
                row: pos.row.saturating_add(rows - 1).min(MAX_ROWS - 1),
                col: pos.col.saturating_add(columns - 1).min(MAX_COLS - 1),
            };
            sheet.fill_array(pos, last, text)?;
            if cell.spill_cached && last == pos {
                sheet.mark_dynamic_array(pos);
            }
        }
        _ => {
            let value = match &cell.scalar {
                Scalar::Empty => ValueRef::Empty,
                Scalar::Number(number) => ValueRef::Number(*number),
                Scalar::Bool(flag) => ValueRef::Bool(*flag),
                Scalar::Text(text) => ValueRef::Text(text),
            };
            let formula = cell.formula.as_deref().map(FormulaRef::Text);
            sheet.load_view(pos, &value, formula, cell.stale, None)?;
        }
    }
    Ok(())
}
