//! The structure of `content.xml`: tables, rows, cells and the paragraphs of their text.

use crate::numstyle::DEFAULT_STYLE;
use std::collections::{HashMap, HashSet};
use std::io::BufRead;

use sheetrs_core::{
    CachedValue, CellNote, CellPos, CellStyle, ConditionalEntry, ConditionalFormat, DateSystem,
    ExternalCache, FormulaRef, LineAttrs, LineVisibility, MAX_COLS, MAX_ROWS, NamedExpression,
    Settings, SheetBuilder, Size, ValueRef, Visibility, Workbook,
};
use sheetrs_io::{DateRules, integer_prefix, iso_day};

use crate::Error;
use crate::calculation;
use crate::numstyle::NumberStyles;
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

/// What the reader knows of the document while it reads the tables.
struct Document<'a> {
    number_styles: &'a NumberStyles,
    system: DateSystem,
    /// Whether each table style shows its sheet, as its first definition says.
    shown_styles: HashMap<String, bool>,
    /// The size that each row style gives, as its first definition says.
    row_styles: HashMap<String, Extent>,
    /// The size that each column style gives, as its first definition says.
    column_styles: HashMap<String, Extent>,
    /// The data validations the document defines, by name.
    validations: HashMap<String, crate::validation::Definition>,
    /// The cell style of each cell style name: the style of its number format, 0 for `General`.
    formats: HashMap<String, u32>,
    /// The conditions of each automatic cell style that has `style:map`, in their order.
    /// Each with the cell its formulas are written from.
    maps: HashMap<String, Vec<(ConditionalEntry, Option<CellPos>)>>,
    /// Set while a table that keeps another document is read: there a cell without a value nor
    /// text is empty, whatever its type.
    reading_kept: std::cell::Cell<bool>,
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
fn line_attrs(
    visibility: LineVisibility,
    extent: Option<&Extent>,
    style: Option<u32>,
) -> LineAttrs {
    let size = extent
        .filter(|extent| !extent.optimal)
        .and_then(|extent| extent.points);
    LineAttrs {
        visibility,
        size: size.map(Size::Points),
        custom: size.is_some(),
        style: style.filter(|style| *style != 0),
        extra: String::new(),
    }
}

/// The documents that formulas refer to, each once, in the order they were found.
#[derive(Default)]
struct Links {
    /// The names read, with their scope.
    names: Vec<(Option<usize>, Named)>,
    seen: HashSet<String>,
    found: Vec<String>,
    /// What the document keeps of the cells of each address.
    caches: HashMap<String, ExternalCache>,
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
    /// The cell style of the cell: the number of the style of its number format.
    style: Option<u32>,
}

/// Adds to `links` the documents that the references of `formula` name (see
/// [`sheetrs_core::external_addresses`]).
fn external_documents(formula: &str, links: &mut Links) {
    for address in sheetrs_core::external_addresses(formula) {
        links.add(address);
    }
}

impl Document<'_> {
    /// Records what a `table-properties`, `row-properties` or `column-properties` element says
    /// about the style `name` of `family`, where the first definition of a name is the one that
    /// counts, and each condition that a `style:map` of a cell style adds to it.
    fn note_properties(&mut self, tag: Tag, name: &str, family: &str, attrs: &Attrs) {
        match (tag, family) {
            (Tag::Map, "table-cell") => {
                let mut entry = crate::conditional::parse_map_condition(
                    attrs.map_condition.as_deref().unwrap_or_default(),
                );
                if let ConditionalEntry::Condition { style, .. } = &mut entry {
                    let name = attrs.rule.as_deref().and_then(|rule| rule.style.as_deref());
                    *style = crate::conditional::parse_style(
                        name.map(crate::conditional::display_name).as_deref(),
                        self.number_styles,
                    );
                }
                let base = attrs
                    .base_cell
                    .as_deref()
                    .and_then(crate::filter::end_of)
                    .map(|(_, cell)| cell);
                self.maps
                    .entry(name.to_owned())
                    .or_default()
                    .push((entry, base));
            }
            (Tag::TableProperties, "table") => {
                self.shown_styles
                    .entry(name.to_owned())
                    .or_insert(attrs.display.as_deref() != Some("false"));
            }
            (Tag::RowProperties, "table-row") => {
                self.row_styles.entry(name.to_owned()).or_insert_with(|| {
                    Extent::of(
                        attrs.row_height.as_deref(),
                        attrs.optimal_row_height.as_deref(),
                    )
                });
            }
            (Tag::ColumnProperties, "table-column") => {
                self.column_styles
                    .entry(name.to_owned())
                    .or_insert_with(|| {
                        Extent::of(
                            attrs.column_width.as_deref(),
                            attrs.optimal_column_width.as_deref(),
                        )
                    });
            }
            _ => {}
        }
    }
}

/// Gives the workbook the style of the cells that name none and the number of each cell style of
/// `number_styles`, which `formats` keeps by its name.
fn read_cell_styles(
    workbook: &mut Workbook,
    number_styles: &NumberStyles,
    formats: &mut HashMap<String, u32>,
) {
    // A cell without a style has the number format, protection and colors of the style `Default`.
    let default = CellStyle {
        number_format: number_styles
            .format_of(DEFAULT_STYLE)
            .map_or_else(|| "General".into(), Into::into),
        protection: number_styles.protection_of(DEFAULT_STYLE),
        font_color: number_styles.font_color_of(None),
        background: number_styles.background_of(None),
    };
    workbook.set_default_cell_style(default.clone());
    // The number 0 stands for no style, so under a `Default` with a format, protection or colors of
    // its own a style that says it has none needs another number.
    let mut plain = None;
    for name in number_styles.cell_style_names() {
        let style = CellStyle {
            number_format: number_styles
                .format_of(name)
                .map_or_else(|| "General".into(), Into::into),
            protection: number_styles.protection_of(name),
            font_color: number_styles.font_color_of(Some(name)),
            background: number_styles.background_of(Some(name)),
        };
        let mut number = workbook.style_for(style.clone());
        if number == 0 && default != style {
            number = *plain.get_or_insert_with(|| workbook.add_cell_style(style));
        }
        formats.insert(name.to_owned(), number);
    }
}

pub(crate) fn parse<R: BufRead>(
    source: R,
    workbook: &mut Workbook,
    number_styles: &NumberStyles,
) -> Result<(), Error> {
    let mut tokens = Tokens::new(source, crate::CONTENT_PART);
    let mut document = Document {
        number_styles,
        system: DateSystem::Date1900,
        shown_styles: HashMap::new(),
        row_styles: HashMap::new(),
        column_styles: HashMap::new(),
        validations: HashMap::new(),
        formats: HashMap::new(),
        maps: HashMap::new(),
        reading_kept: std::cell::Cell::new(false),
    };
    read_cell_styles(workbook, number_styles, &mut document.formats);
    let mut style: Option<(String, String)> = None;
    let mut links = Links::default();
    let mut settings = Settings::ods_absent();
    workbook.set_settings(settings.clone());
    loop {
        match tokens.next()? {
            Token::Eof => {
                add_links(workbook, links);
                return Ok(());
            }
            Token::Start(Tag::Style, attrs) => {
                style = attrs
                    .name
                    .map(|name| (name, attrs.family.unwrap_or_default()));
            }
            Token::End(Tag::Style) => style = None,
            Token::Start(
                tag
                @ (Tag::TableProperties | Tag::RowProperties | Tag::ColumnProperties | Tag::Map),
                attrs,
            )
            | Token::Empty(
                tag
                @ (Tag::TableProperties | Tag::RowProperties | Tag::ColumnProperties | Tag::Map),
                attrs,
            ) => {
                if let Some((name, family)) = &style {
                    document.note_properties(tag, name, family, &attrs);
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
            Token::Start(Tag::ContentValidations, _) => {
                document.validations = crate::validation::read_definitions(&mut tokens)?;
            }
            Token::Start(Tag::DatabaseRange, attrs) => {
                crate::filter::read(&mut tokens, &attrs, false, workbook)?;
            }
            Token::Empty(Tag::DatabaseRange, attrs) => {
                crate::filter::read(&mut tokens, &attrs, true, workbook)?;
            }
            Token::Start(Tag::NamedExpressions, _) => {
                let read = read_names(&mut tokens)?;
                links
                    .names
                    .extend(read.into_iter().map(|named| (None, named)));
            }
            Token::Start(Tag::Table, attrs) => {
                read_table(&mut tokens, workbook, &document, &attrs, &mut links)?;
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

/// Reads the table that keeps the cells of the sheet `sheet` of the document at `address`,
/// which is no sheet of the workbook.
fn read_linked_table<R: BufRead>(
    tokens: &mut Tokens<R>,
    document: &Document<'_>,
    attrs: &Attrs,
    (address, sheet): (String, String),
    links: &mut Links,
) -> Result<(), Error> {
    let mut kept = Workbook::new();
    let mut unused = Links::default();
    document.reading_kept.set(true);
    let read = parse_table(tokens, &mut kept, document, attrs, false, &mut unused);
    document.reading_kept.set(false);
    read?;
    let cells = kept
        .sheets()
        .flat_map(|view| view.cells_by_column())
        .filter_map(|(pos, cell)| {
            let value = match cell.value {
                ValueRef::Number(number) => CachedValue::Number(number),
                ValueRef::Bool(flag) => CachedValue::Number(f64::from(u8::from(flag))),
                // An empty text is no value here; the office writes an error so.
                ValueRef::Text("") | ValueRef::Empty | ValueRef::Error(_) => return None,
                ValueRef::Text(text) => CachedValue::Text(text.to_owned()),
            };
            Some((pos, value))
        })
        .collect();
    links
        .caches
        .entry(address)
        .or_default()
        .sheets
        .push((sheet, cells));
    Ok(())
}

/// Lists the documents that the formulas name, numbered as they are found, with what the
/// package keeps of their cells.
fn add_links(workbook: &mut Workbook, mut links: Links) {
    // A name is defined once every sheet is there, which its base cell may name.
    for (scope, named) in std::mem::take(&mut links.names) {
        define(workbook, scope, named);
    }
    // A document that only a name or a rule reads is kept too.
    let mut unread: Vec<String> = links.caches.keys().cloned().collect();
    unread.sort_unstable();
    for target in unread {
        links.add(target);
    }
    let mut caches = links.caches;
    for (place, target) in links.found.iter().enumerate() {
        workbook.add_numbered_external_link(place + 1, target);
        if let Some(cache) = caches.remove(target) {
            workbook.set_external_cache(place + 1, cache);
        }
    }
}

/// The address and the sheet of the cells that the table of `attrs` keeps, when it keeps those
/// of another document.
fn linked_table(attrs: &Attrs) -> Option<(String, String)> {
    let (address, sheet) = sheetrs_core::linked_sheet(attrs.name.as_deref()?)?;
    Some((address.to_owned(), sheet.to_owned()))
}

/// Reads the table just opened: a sheet, or the cells of another document that are kept.
fn read_table<R: BufRead>(
    tokens: &mut Tokens<R>,
    workbook: &mut Workbook,
    document: &Document<'_>,
    attrs: &Attrs,
    links: &mut Links,
) -> Result<(), Error> {
    match linked_table(attrs) {
        Some(linked) => read_linked_table(tokens, document, attrs, linked, links),
        None => parse_table(tokens, workbook, document, attrs, false, links),
    }
}

fn parse_table<R: BufRead>(
    tokens: &mut Tokens<R>,
    workbook: &mut Workbook,
    document: &Document<'_>,
    attrs: &Attrs,
    empty: bool,
    links: &mut Links,
) -> Result<(), Error> {
    let name = sheetrs_io::sheet_name(
        &workbook
            .sheets()
            .map(|sheet| sheet.name())
            .collect::<Vec<_>>(),
        attrs.name.as_deref().unwrap_or_default(),
        sheetrs_io::SheetNaming::Ods,
    );
    let mut sheet = workbook.sheet_builder(name);
    if attrs
        .style_name
        .as_ref()
        .is_some_and(|style| document.shown_styles.get(style) == Some(&false))
    {
        sheet.set_visibility(Visibility::Hidden);
    }
    sheet.set_protected(attrs.protected.as_deref() == Some("true"));
    let mut names = Vec::new();
    let mut marks = TableMarks::default();
    if !empty {
        parse_rows(tokens, document, &mut sheet, links, &mut names, &mut marks)?;
    }
    for validation in marks.validations.validations(&document.validations) {
        sheet.add_validation(validation);
    }
    // The office reads the `style:map` of the styles of a table only when the table has no
    // `calcext:conditional-formats`, which it writes beside them with the same conditions.
    if !marks.conditional_formats {
        for (name, areas) in marks.styles.areas() {
            if let Some(maps) = document.maps.get(&name) {
                let entries = maps
                    .iter()
                    .map(|(entry, base)| {
                        let mut entry = entry.clone();
                        crate::conditional::anchor(&mut entry, *base, &areas);
                        entry
                    })
                    .collect();
                sheet.add_conditional_format(ConditionalFormat { areas, entries });
            }
        }
    }
    marks.print.areas = attrs
        .print_ranges
        .as_deref()
        .map_or_else(Vec::new, crate::print_ranges::areas);
    sheet.set_print_setup(std::mem::take(&mut marks.print));
    sheet.finish();
    let scope = workbook.sheets().len().checked_sub(1);
    links
        .names
        .extend(names.into_iter().map(|named| (scope, named)));
    Ok(())
}

/// A name of a list: the name, its expression and the cell that its relative references are
/// written from.
/// The name, the expression and the base cell of a name, with the sheet of that cell.
type Named = (String, String, (Option<String>, CellPos));

/// Defines in `scope` the name read. A base cell on a sheet that is not there counts as one of
/// the sheet of the name, or of the first sheet.
fn define(workbook: &mut Workbook, scope: Option<usize>, named: Named) {
    let (name, expression, (sheet, base)) = named;
    let base_sheet = sheet
        .and_then(|sheet| workbook.find_sheet_position(&sheet))
        .or(scope)
        .unwrap_or(0);
    workbook.define_name_replacing(NamedExpression {
        name,
        scope,
        expression,
        base,
        base_sheet,
        hidden: false,
    });
}

/// The names of the list just opened, up to the end of the list: the expression is the address of
/// a range, or the expression of the name.
fn read_names<R: BufRead>(tokens: &mut Tokens<R>) -> Result<Vec<Named>, Error> {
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

fn named(tag: Tag, attrs: Attrs) -> Named {
    let expression = if tag == Tag::NamedRange {
        attrs.range_address
    } else {
        attrs.expression
    };
    // A name without a base cell is written from `A1`.
    let base = attrs
        .base_cell
        .as_deref()
        .and_then(crate::filter::end_of)
        .map_or((None, CellPos { row: 0, col: 0 }), |(sheet, cell)| {
            (Some(sheet), cell)
        });
    (
        attrs.name.unwrap_or_default(),
        expression.unwrap_or_default(),
        base,
    )
}

/// Reads the rows of the table just opened into `sheet`, up to the end of the table.
fn parse_rows<R: BufRead>(
    tokens: &mut Tokens<R>,
    document: &Document<'_>,
    sheet: &mut SheetBuilder<'_>,
    links: &mut Links,
    names: &mut Vec<Named>,
    marks: &mut TableMarks,
) -> Result<(), Error> {
    let mut next_row: u64 = 0;
    let mut header_start: (u64, u64) = (0, 0);
    let mut next_column: u64 = 0;
    let mut written: u64 = 0;
    loop {
        match tokens.next()? {
            Token::Start(Tag::Row, attrs) => {
                let repeat = repeated(attrs.rows_repeated.as_deref());
                // A cell without a style of its own takes the conditions of the default style of
                // its column, unless its row names a default style.
                let columns = match attrs.default_cell_style {
                    Some(_) => &[][..],
                    None => &marks.column_maps[..],
                };
                let (mut cells, marked, styled, spans, notes, width) =
                    parse_row(tokens, document, columns, links)?;
                let row_style = take_row_style(&mut cells);
                let found = record_rows(sheet, document, next_row, repeat, &attrs, row_style);
                if width == 0 {
                    keep_bare_rows(marks, &attrs, found);
                } else {
                    let default = document.formats.get(DEFAULT_STYLE).copied();
                    give_default_style(sheet, &mut marks.bare_rows, default.unwrap_or(0));
                }
                for (column, columns, name) in &marked {
                    marks
                        .validations
                        .add(name, next_row, repeat, *column, *columns);
                }
                for (column, columns, name) in &styled {
                    marks.styles.add(name, next_row, repeat, *column, *columns);
                }
                // The office merges the spans of the first copy of a repeated row only.
                for (column, columns, rows) in spans {
                    merge(sheet, next_row, column, columns, rows);
                }
                emit_row(sheet, next_row, repeat, &cells, &mut written)?;
                add_notes(sheet, next_row, notes);
                next_row += repeat;
            }
            Token::Empty(Tag::Row, attrs) => {
                let repeat = repeated(attrs.rows_repeated.as_deref());
                let found = record_rows(sheet, document, next_row, repeat, &attrs, None);
                keep_bare_rows(marks, &attrs, found);
                next_row += repeat;
            }
            Token::Start(Tag::Column, attrs) => {
                next_column += record_columns(sheet, document, next_column, &attrs, marks);
                tokens.skip()?;
            }
            Token::Empty(Tag::Column, attrs) => {
                next_column += record_columns(sheet, document, next_column, &attrs, marks);
            }
            Token::Start(Tag::RowContainer | Tag::ColumnContainer, _)
            | Token::End(Tag::RowContainer | Tag::ColumnContainer) => {}
            Token::Start(Tag::HeaderRows, _) => header_start.0 = next_row,
            Token::Start(Tag::HeaderColumns, _) => header_start.1 = next_column,
            Token::End(Tag::HeaderRows) => {
                marks.print.title_rows = crate::print_ranges::joined(
                    marks.print.title_rows,
                    header_start.0,
                    next_row,
                    sheetrs_core::MAX_ROWS,
                );
            }
            Token::End(Tag::HeaderColumns) => {
                marks.print.title_columns = crate::print_ranges::joined(
                    marks.print.title_columns,
                    header_start.1,
                    next_column,
                    sheetrs_core::MAX_COLS,
                );
            }
            Token::Start(Tag::NamedExpressions, _) => names.extend(read_names(tokens)?),
            Token::Start(Tag::ConditionalFormats, _) => {
                marks.conditional_formats = true;
                crate::conditional::read(tokens, sheet, document.number_styles)?;
            }
            Token::Start(..) => tokens.skip()?,
            Token::End(Tag::Table) | Token::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

/// The cell style that the row or column of `attrs` gives its cells.
fn line_format(attrs: &Attrs, document: &Document<'_>) -> Option<u32> {
    attrs
        .default_cell_style
        .as_ref()
        .and_then(|name| document.formats.get(name).copied())
}

/// Keeps the rows that have no cell elements, which the office shows with the default style where
/// their columns have another, unless they name a style of their own.
fn keep_bare_rows(marks: &mut TableMarks, attrs: &Attrs, found: Option<((u32, u32), LineAttrs)>) {
    if marks.styled_columns
        && attrs.default_cell_style.is_none()
        && let Some(found) = found
    {
        marks.bare_rows.push(found);
    }
}

/// Gives the rows kept the default style, now that a row with content follows them. Those that
/// none follows keep the style of their columns.
fn give_default_style(
    sheet: &mut SheetBuilder<'_>,
    rows: &mut Vec<((u32, u32), LineAttrs)>,
    default: u32,
) {
    for ((first, last), mut attrs) in rows.drain(..) {
        attrs.style = Some(default);
        sheet.set_row_run(first, last, &attrs);
    }
}

/// Records the attributes of the `repeat` rows that start at `first`, and returns them with the
/// rows of the sheet that they are of.
fn record_rows(
    sheet: &mut SheetBuilder<'_>,
    document: &Document<'_>,
    first: u64,
    repeat: u64,
    attrs: &Attrs,
    cell_style: Option<u32>,
) -> Option<((u32, u32), LineAttrs)> {
    let found = line_attrs(
        line_visibility(attrs.visibility.as_deref(), true),
        attrs
            .style_name
            .as_ref()
            .and_then(|name| document.row_styles.get(name)),
        cell_style.or_else(|| line_format(attrs, document)),
    );
    let range = clamp(first, repeat, MAX_ROWS)?;
    if !found.is_default() {
        sheet.set_row_run(range.0, range.1, &found);
    }
    Some((range, found))
}

/// Records the attributes of the columns of a `table:table-column` that starts at `first`, and
/// returns how many columns it stands for.
fn record_columns(
    sheet: &mut SheetBuilder<'_>,
    document: &Document<'_>,
    first: u64,
    attrs: &Attrs,
    marks: &mut TableMarks,
) -> u64 {
    let repeat = repeated(attrs.columns_repeated.as_deref());
    if first < u64::from(MAX_COLS)
        && let Some(name) = attrs
            .default_cell_style
            .as_ref()
            .filter(|name| document.maps.contains_key(*name))
    {
        marks.column_maps.push((first, repeat, name.clone()));
    }
    let found = line_attrs(
        line_visibility(attrs.visibility.as_deref(), false),
        attrs
            .style_name
            .as_ref()
            .and_then(|name| document.column_styles.get(name)),
        line_format(attrs, document),
    );
    marks.styled_columns |= found.style.is_some();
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

/// What a row holds: its cells, each with the column it starts at, its notes with theirs, the runs of cells that
/// name a validation and those that name a style with `style:map`, as the column they start at,
/// their number and the name, and the cells that span others, as their column and the columns
/// and rows they span.
type RowRead = (
    Vec<(u64, CellData)>,
    Vec<(u64, u64, String)>,
    Vec<(u64, u64, String)>,
    Vec<(u64, u64, u64)>,
    Vec<(u64, CellNote)>,
    // The columns that the cell elements of the row stand for.
    u64,
);

/// What the cells of a table name, gathered while its rows are read.
#[derive(Default)]
struct TableMarks {
    /// The print ranges and the repeated rows and columns of the table.
    print: sheetrs_core::PrintSetup,
    validations: crate::validation::Marks,
    /// The cells of the styles that have `style:map`.
    styles: crate::validation::Marks,
    /// The columns whose default cell style has `style:map`, as the column they start at, their
    /// number and the name.
    column_maps: Vec<(u64, u64, String)>,
    /// Whether some column has a cell style.
    styled_columns: bool,
    /// The rows without cell elements that no row with content followed yet, and what the row
    /// attributes of each run are.
    bare_rows: Vec<((u32, u32), LineAttrs)>,
    /// Whether the table has a `calcext:conditional-formats`.
    conditional_formats: bool,
}

/// Merges the area of `columns` columns and `rows` rows whose first cell is at `row` and `column`,
/// cut at the end of the sheet.
fn merge(sheet: &mut SheetBuilder<'_>, row: u64, column: u64, columns: u64, rows: u64) {
    let (Some(down), Some(across)) = (clamp(row, rows, MAX_ROWS), clamp(column, columns, MAX_COLS))
    else {
        return;
    };
    sheet.add_merged_area(
        CellPos {
            row: down.0,
            col: across.0,
        },
        CellPos {
            row: down.1,
            col: across.1,
        },
    );
}

/// The entries of `column_maps`, which are in the order of their columns, from the first one that
/// reaches the column `column`.
fn overlapping(column_maps: &[(u64, u64, String)], column: u64) -> &[(u64, u64, String)] {
    let from =
        column_maps.partition_point(|(first, count, _)| first.saturating_add(*count) <= column);
    column_maps.get(from..).unwrap_or_default()
}

/// The cells of the row just opened, each with the column it starts at.
fn parse_row<R: BufRead>(
    tokens: &mut Tokens<R>,
    document: &Document<'_>,
    column_maps: &[(u64, u64, String)],
    links: &mut Links,
) -> Result<RowRead, Error> {
    let mut cells = Vec::new();
    let mut marked = Vec::new();
    let mut styled = Vec::new();
    let mut spans = Vec::new();
    let mut notes = Vec::new();
    let mut column: u64 = 0;
    loop {
        let (attrs, paragraphs) = match tokens.next()? {
            Token::Start(Tag::Cell | Tag::CoveredCell, attrs) => {
                let (paragraphs, note) = cell_paragraphs(tokens)?;
                notes.extend(note.map(|note| (column, note)));
                (attrs, paragraphs)
            }
            Token::Empty(Tag::Cell | Tag::CoveredCell, attrs) => (attrs, Vec::new()),
            Token::Start(..) => {
                tokens.skip()?;
                continue;
            }
            Token::End(Tag::Row) | Token::Eof => {
                return Ok((cells, marked, styled, spans, notes, column));
            }
            _ => continue,
        };
        let cells_here = repeated(attrs.columns_repeated.as_deref());
        match &attrs.style_name {
            Some(name) if document.maps.contains_key(name) => {
                styled.push((column, cells_here, name.clone()));
            }
            Some(_) => {}
            None => styled.extend(overlapping(column_maps, column).iter().map_while(
                |(first, count, name)| {
                    if *first >= column.saturating_add(cells_here) {
                        return None;
                    }
                    let start = column.max(*first);
                    let end = column
                        .saturating_add(cells_here)
                        .min(first.saturating_add(*count));
                    Some((start, end.saturating_sub(start), name.clone()))
                },
            )),
        }
        if let Some(name) = &attrs.validation_name {
            marked.push((
                column,
                repeated(attrs.columns_repeated.as_deref()),
                name.clone(),
            ));
        }
        let spanned = |count: Option<&str>| count.map_or(1, |text| repeated(Some(text)));
        let (columns, rows) = (
            spanned(attrs.columns_spanned.as_deref()),
            spanned(attrs.rows_spanned.as_deref()),
        );
        if columns > 1 || rows > 1 {
            spans.push((column, columns, rows));
        }
        let cell = cell_data(&attrs, &paragraphs, document);
        if let Some(text) = &cell.formula {
            external_documents(text, links);
        }
        let repeat = cell.repeat;
        if cell.scalar != Scalar::Empty || cell.formula.is_some() || cell.style.is_some() {
            cells.push((column, cell));
        }
        column += repeat;
    }
}

/// The paragraphs of the cell just opened and its note, read up to its end.
fn cell_paragraphs<R: BufRead>(
    tokens: &mut Tokens<R>,
) -> Result<(Vec<String>, Option<CellNote>), Error> {
    let mut paragraphs = Vec::new();
    let mut note = None;
    loop {
        match tokens.next()? {
            Token::Start(Tag::Paragraph, _) => paragraphs.push(paragraph(tokens)?),
            Token::Empty(Tag::Paragraph, _) => paragraphs.push(String::new()),
            Token::Start(Tag::Annotation, attrs) => {
                note = Some(annotation(
                    tokens,
                    attrs.display.as_deref() == Some("true"),
                )?);
            }
            Token::Start(..) => tokens.skip()?,
            Token::End(_) | Token::Eof => return Ok((paragraphs, note)),
            _ => {}
        }
    }
}

/// The note just opened, read up to its end. The paragraphs of its lists are read too.
fn annotation<R: BufRead>(tokens: &mut Tokens<R>, shown: bool) -> Result<CellNote, Error> {
    let mut note = CellNote {
        shown,
        ..CellNote::default()
    };
    let mut depth = 0_usize;
    loop {
        match tokens.next()? {
            Token::Start(Tag::Paragraph, _) => note.paragraphs.push(paragraph(tokens)?),
            Token::Empty(Tag::Paragraph, _) => note.paragraphs.push(String::new()),
            Token::Start(Tag::Creator, _) => note.author = paragraph(tokens)?,
            Token::Start(Tag::Date, _) => note.date = paragraph(tokens)?,
            Token::Start(..) => depth += 1,
            Token::End(_) if depth > 0 => depth -= 1,
            Token::End(_) | Token::Eof => return Ok(note),
            _ => {}
        }
    }
}

/// Gives the cells of the row `row` the notes `notes`, each with its column.
fn add_notes(sheet: &mut SheetBuilder<'_>, row: u64, notes: Vec<(u64, CellNote)>) {
    for (column, note) in notes {
        if let (Ok(row), Ok(col)) = (u32::try_from(row), u32::try_from(column))
            && row < MAX_ROWS
            && col < MAX_COLS
        {
            sheet.set_note(CellPos { row, col }, note);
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
    inline(tokens, Inline::Paragraph, &mut text)?;
    Ok(normalize_line_breaks(&text))
}

/// Appends the text of the element just opened, read up to its end, to `text`.
fn inline<R: BufRead>(
    tokens: &mut Tokens<R>,
    place: Inline,
    text: &mut String,
) -> Result<(), Error> {
    // The elements around the one being read, each with where its text starts. They are kept here
    // and not on the call stack, which a thread may not have enough of for the deepest ones.
    let mut around: Vec<(Inline, usize)> = Vec::new();
    let mut place = place;
    let mut start = text.len();
    loop {
        let inner = match tokens.next()? {
            Token::Text(content) => {
                text.push_str(&content);
                continue;
            }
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
                continue;
            }
            Token::Start(Tag::Tab, _) | Token::Empty(Tag::Tab, _) if place == Inline::Paragraph => {
                text.push('\t');
                continue;
            }
            Token::Start(Tag::LineBreak, _) | Token::Empty(Tag::LineBreak, _)
                if place == Inline::Paragraph =>
            {
                text.push('\n');
                continue;
            }
            Token::Start(Tag::Span, _) if place == Inline::Paragraph => Inline::Span,
            Token::Start(Tag::Link, _) if place != Inline::Link => Inline::Link,
            Token::Start(Tag::Aside | Tag::Annotation | Tag::Span | Tag::Link, _) => {
                tokens.skip()?;
                continue;
            }
            Token::Start(..) => place,
            Token::End(_) | Token::Eof => {
                // A link without text still takes the place of one character.
                if place == Inline::Link && text.len() == start {
                    text.push(' ');
                }
                let Some(outer) = around.pop() else {
                    return Ok(());
                };
                (place, start) = outer;
                continue;
            }
            Token::Empty(..) => continue,
        };
        if around.len() == MAX_NESTING {
            return Err(Error::malformed(
                tokens.part(),
                "elements nested too deeply",
            ));
        }
        around.push((place, start));
        (place, start) = (inner, text.len());
    }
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

fn cell_data(attrs: &Attrs, paragraphs: &[String], document: &Document<'_>) -> CellData {
    // A formula that is only the prefix of a grammar leaves the cell empty, whatever it caches.
    let prefix_only = attrs
        .grammar
        .as_ref()
        .zip(attrs.formula.as_deref())
        .is_some_and(|((prefix, _), text)| text.strip_prefix(prefix.as_str()) == Some(":"));
    let valueless = document.reading_kept.get()
        && [
            &attrs.value,
            &attrs.string_value,
            &attrs.boolean_value,
            &attrs.date_value,
            &attrs.time_value,
        ]
        .iter()
        .all(|value| value.is_none())
        && paragraphs.iter().all(String::is_empty);
    let (scalar, cached) = if prefix_only || valueless {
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
        style: attrs
            .style_name
            .as_ref()
            .and_then(|name| document.formats.get(name).copied()),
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

/// Whether the cell holds neither a value nor a formula.
fn is_blank(cell: &CellData) -> bool {
    cell.scalar == Scalar::Empty && cell.formula.is_none()
}

/// The style of a row whose cells all name one, the blank ones up to the last column the same: the
/// office writes so the rows that have a cell style, which it does not keep apart. The blank cells
/// of that style are taken out of `cells`.
fn take_row_style(cells: &mut Vec<(u64, CellData)>) -> Option<u32> {
    let mut next = 0;
    for (column, cell) in cells.iter() {
        if *column != next || cell.style.is_none() {
            return None;
        }
        next = next.saturating_add(cell.repeat);
    }
    let (_, last) = cells.last()?;
    let style = last.style.filter(|style| *style != 0)?;
    if next < u64::from(MAX_COLS) || !is_blank(last) {
        return None;
    }
    cells.retain(|(_, cell)| !is_blank(cell) || cell.style != Some(style));
    Some(style)
}

/// Records the style of the cell at `pos`; the style 0 is recorded only where the row or the
/// column gives its cells a style it replaces.
fn style_cell(sheet: &mut SheetBuilder<'_>, pos: CellPos, style: Option<u32>) {
    if let Some(style) = style
        && (style != 0 || sheet.line_style_at(pos))
    {
        sheet.set_cell_style(pos, style);
    }
}

/// Records the styles of the blank cells of a row repeated `repeat` times.
fn style_blank_cells(
    sheet: &mut SheetBuilder<'_>,
    first_row: u64,
    repeat: u64,
    cells: &[(u64, CellData)],
) {
    let Some((first, last)) = clamp(first_row, repeat, MAX_ROWS) else {
        return;
    };
    for (start, cell) in cells.iter().filter(|(_, cell)| is_blank(cell)) {
        let Some(style) = cell.style else { continue };
        let Some((from, to)) = clamp(*start, cell.repeat, MAX_COLS) else {
            continue;
        };
        for col in from..=to {
            if style != 0 || sheet.line_style_at(CellPos { row: first, col }) {
                sheet.set_style_run(col, first, last, style);
            }
        }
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
    style_blank_cells(sheet, first_row, repeat, cells);
    // The cells are counted before any is written, so that a file that stands for far more cells
    // than it has bytes is refused at once.
    let rows = repeat.min(u64::from(MAX_ROWS).saturating_sub(first_row));
    let per_row: u64 = cells
        .iter()
        .filter(|(_, cell)| !is_blank(cell))
        .map(|(start, cell)| cell_count(*start, cell))
        .sum();
    *written = written.saturating_add(rows.saturating_mul(per_row));
    // The repeated cells of a table count against the limit of the store.
    let limit = sheetrs_core::max_array_cells();
    if *written > limit {
        return Err(Error::TooManyCells(limit));
    }
    for row in first_row..first_row.saturating_add(repeat) {
        let Ok(row) = u32::try_from(row) else { break };
        if row >= MAX_ROWS {
            break;
        }
        for (start, cell) in cells.iter().filter(|(_, cell)| !is_blank(cell)) {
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
    style_cell(sheet, pos, cell.style);
    Ok(())
}
