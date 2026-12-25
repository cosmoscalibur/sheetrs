//! A stream of the elements of `content.xml`, with names resolved to their namespaces.

use std::io::BufRead;

use quick_xml::NsReader;
use quick_xml::XmlVersion;
use quick_xml::escape::resolve_xml_entity;
use quick_xml::events::{BytesRef, BytesStart, Event};
use quick_xml::name::{QName, ResolveResult};

use sheetrs_formula::Grammar;

use crate::Error;

const OFFICE: &str = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const DUBLIN_CORE: &str = "http://purl.org/dc/elements/1.1/";
const TABLE: &str = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const TEXT: &str = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const STYLE: &str = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
const CALCEXT: &str = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
/// The namespaces that name a grammar of formulas: `OpenFormula`, the one of `LibreOffice` itself
/// and the one of Excel.
const FORMULA_GRAMMARS: [(&str, Grammar); 3] = [
    (
        "urn:oasis:names:tc:opendocument:xmlns:of:1.2",
        Grammar::OpenFormula,
    ),
    ("http://openoffice.org/2004/calc", Grammar::Calc),
    (
        "http://schemas.microsoft.com/office/excel/formula",
        Grammar::Excel,
    ),
];

/// The attributes of `table:calculation-settings` and `table:iteration` that the reader keeps.
const CALCULATION_ATTRIBUTES: &[&str] = &[
    "case-sensitive",
    "precision-as-shown",
    "search-criteria-must-apply-to-whole-cell",
    "automatic-find-labels",
    "use-regular-expressions",
    "use-wildcards",
    "null-year",
    "status",
    "steps",
    "maximum-difference",
];

/// The elements the reader tells apart; every other element is [`Tag::Other`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Tag {
    /// `office:annotation`, the note of a cell.
    Annotation,
    /// `dc:creator` and `dc:date`, of a note.
    Creator,
    Date,
    Table,
    Row,
    /// A group of rows that adds nothing to the cells: `table-row-group` and `table-rows`.
    RowContainer,
    /// The `table:table-header-rows`, which each printed page repeats.
    HeaderRows,
    Cell,
    CoveredCell,
    Paragraph,
    Space,
    Tab,
    LineBreak,
    /// An element whose text is not part of the paragraph around it.
    Aside,
    Span,
    Link,
    Style,
    TableProperties,
    /// The `style:table-row-properties` of a style.
    RowProperties,
    /// The `style:table-column-properties` of a style.
    ColumnProperties,
    /// A `table:table-column`.
    Column,
    /// A group of columns that adds nothing to them: `table-column-group` and `table-columns`.
    ColumnContainer,
    /// The `table:table-header-columns`, which each printed page repeats.
    HeaderColumns,
    NullDate,
    /// The `table:calculation-settings` of the document.
    CalculationSettings,
    /// The `table:iteration` of the calculation settings.
    Iteration,
    /// The list of the names of a document or of a table.
    NamedExpressions,
    /// A name that stands for a range.
    NamedRange,
    /// A name that stands for an expression.
    NamedExpression,
    /// The list of the data validations of the document.
    ContentValidations,
    /// A data validation.
    ContentValidation,
    /// The database range of a filter.
    DatabaseRange,
    /// The conditions of a filter that a row has to meet all of.
    FilterAnd,
    /// The conditions of a filter that a row has to meet one of.
    FilterOr,
    /// A condition of a filter.
    FilterCondition,
    /// One of the values that a condition lets through.
    FilterSetItem,
    /// The message a validation shows when a cell is selected.
    HelpMessage,
    /// The alert a validation gives for a value that does not meet it.
    ErrorMessage,
    /// The list of the conditional formats of a table.
    ConditionalFormats,
    /// A conditional format.
    ConditionalFormat,
    /// A condition of a conditional format.
    Condition,
    /// The scale of colors of a conditional format.
    ColorScale,
    /// The bars of a conditional format.
    DataBar,
    /// The icons of a conditional format.
    IconSet,
    /// The test of a date of a conditional format.
    DateIs,
    /// A threshold of a color scale, a data bar or an icon set.
    ScaleEntry,
    /// A `style:map`: a condition of a style.
    Map,
    Other,
}

/// The values of the attributes the reader uses, by the element they were read from.
#[derive(Debug, Default)]
pub(crate) struct Attrs {
    pub value_type: Option<String>,
    pub value: Option<String>,
    pub string_value: Option<String>,
    pub boolean_value: Option<String>,
    pub date_value: Option<String>,
    pub time_value: Option<String>,
    pub calcext_type: Option<String>,
    pub formula: Option<String>,
    /// The prefix that starts `formula` when the document binds it to a grammar of formulas, and
    /// the grammar.
    pub grammar: Option<(String, Grammar)>,
    pub columns_repeated: Option<String>,
    pub rows_repeated: Option<String>,
    pub matrix_columns: Option<String>,
    pub matrix_rows: Option<String>,
    pub name: Option<String>,
    pub style_name: Option<String>,
    /// The `table:default-cell-style-name` of a row or a column.
    pub default_cell_style: Option<String>,
    pub display: Option<String>,
    /// The `table:visibility` of a row or a column.
    pub visibility: Option<String>,
    /// The `style:row-height` of a row style.
    pub row_height: Option<String>,
    /// The `style:column-width` of a column style.
    pub column_width: Option<String>,
    /// The `style:use-optimal-row-height` of a row style.
    pub optimal_row_height: Option<String>,
    /// The `style:use-optimal-column-width` of a column style.
    pub optimal_column_width: Option<String>,
    pub family: Option<String>,
    pub count: Option<String>,
    /// The `table:date-value` of a `table:null-date`.
    pub null_date: Option<String>,
    /// The attributes of the calculation settings and of their iteration, by local name.
    pub calculation: Vec<(String, String)>,
    /// The `table:cell-range-address` of a named range.
    pub range_address: Option<String>,
    /// The `table:expression` of a named expression.
    pub expression: Option<String>,
    /// The `table:print-ranges` of a table.
    pub print_ranges: Option<String>,
    /// The `base-cell-address` of a name, a validation or a condition.
    pub base_cell: Option<String>,
    /// The `table:condition` of a data validation.
    pub condition: Option<String>,
    /// The `table:allow-empty-cell` of a data validation.
    pub allow_empty: Option<String>,
    /// The `table:display-list` of a data validation.
    pub display_list: Option<String>,
    /// The `table:message-type` of an error message.
    pub message_type: Option<String>,
    /// The `table:title` of a help or error message.
    pub title: Option<String>,
    /// The `table:content-validation-name` of a cell.
    pub validation_name: Option<String>,
    /// The `table:target-range-address` of a database range.
    pub target_range: Option<String>,
    /// The `table:display-filter-buttons` of a database range.
    pub filter_buttons: Option<String>,
    /// The `table:contains-header` of a database range.
    pub contains_header: Option<String>,
    /// The `calcext:contains-footer` of a database range, which its row of totals sets.
    pub contains_footer: Option<String>,
    /// The `table:operator` of a condition of a filter.
    pub operator: Option<String>,
    /// The `table:field-number` of a condition of a filter.
    pub field_number: Option<String>,
    /// The `table:value` of a condition of a filter or of one of its items.
    pub filter_value: Option<String>,
    /// The `table:data-type` of a condition of a filter.
    pub data_type: Option<String>,
    /// The `table:protected` of a table.
    pub protected: Option<String>,
    /// The `table:number-columns-spanned` of a cell.
    pub columns_spanned: Option<String>,
    /// The `table:number-rows-spanned` of a cell.
    pub rows_spanned: Option<String>,
    /// The `calcext:target-range-address` of a conditional format.
    pub format_range: Option<String>,
    /// The `calcext:value` of a condition of a conditional format.
    pub format_value: Option<String>,
    /// The `style:condition` of a `style:map`.
    pub map_condition: Option<String>,
    /// What else the elements of conditional formats say, apart as few elements have it.
    pub rule: Option<Box<RuleAttrs>>,
}

/// The attributes of the elements of conditional formats that give their styles and scales.
#[derive(Debug, Default, Clone)]
pub(crate) struct RuleAttrs {
    /// The style that a condition, a date test or a `style:map` gives.
    pub style: Option<String>,
    pub date: Option<String>,
    /// The `calcext:type` of an entry of a scale.
    pub entry_type: Option<String>,
    pub color: Option<String>,
    pub positive_color: Option<String>,
    pub icon_set: Option<String>,
    pub show_value: Option<String>,
    pub greater_equal: Option<String>,
}

/// The slot of the attribute of conditional formats named `name` in `namespace`.
fn rule_slot<'a>(
    attrs: &'a mut Attrs,
    namespace: &str,
    name: &str,
) -> Option<&'a mut Option<String>> {
    let pick: fn(&mut RuleAttrs) -> &mut Option<String> = match (namespace, name) {
        (CALCEXT, "apply-style-name" | "style") | (STYLE, "apply-style-name") => {
            |rule| &mut rule.style
        }
        (CALCEXT, "date") => |rule| &mut rule.date,
        (CALCEXT, "type") => |rule| &mut rule.entry_type,
        (CALCEXT, "color") => |rule| &mut rule.color,
        (CALCEXT, "positive-color") => |rule| &mut rule.positive_color,
        (CALCEXT, "icon-set-type") => |rule| &mut rule.icon_set,
        (CALCEXT, "show-value") => |rule| &mut rule.show_value,
        (CALCEXT, "greater_equal") => |rule| &mut rule.greater_equal,
        _ => return None,
    };
    Some(pick(attrs.rule.get_or_insert_default()))
}

pub(crate) enum Token {
    Start(Tag, Attrs),
    Empty(Tag, Attrs),
    End(Tag),
    Text(String),
    Eof,
}

pub(crate) struct Tokens<R: BufRead> {
    reader: NsReader<R>,
    buf: Vec<u8>,
    part: String,
    /// The elements that are open.
    depth: usize,
    /// Whether the root element has ended, after which nothing but whitespace may follow.
    root_closed: bool,
}

impl<R: BufRead> Tokens<R> {
    pub(crate) fn new(source: R, part: &str) -> Self {
        let reader = NsReader::from_reader(source);
        Self {
            reader,
            buf: Vec::new(),
            part: part.to_owned(),
            depth: 0,
            root_closed: false,
        }
    }

    pub(crate) fn part(&self) -> &str {
        &self.part
    }

    pub(crate) fn next(&mut self) -> Result<Token, Error> {
        self.buf.clear();
        let (resolved, event) = self
            .reader
            .read_resolved_event_into(&mut self.buf)
            .map_err(|source| Error::xml(&self.part, source))?;
        let tag = match &event {
            Event::Start(element) | Event::Empty(element) => {
                classify(&resolved, element.local_name().as_ref())
            }
            Event::End(element) => classify(&resolved, element.local_name().as_ref()),
            _ => Tag::Other,
        };
        // `LibreOffice` rejects a document that is cut short, one with end tags that do not match
        // and one with anything but whitespace after the root element.
        let after_root = || Error::malformed(&self.part, "content after the root element");
        Ok(match event {
            Event::Start(element) => {
                if self.root_closed {
                    return Err(after_root());
                }
                self.depth += 1;
                Token::Start(tag, attributes(&self.reader, &self.part, &element)?)
            }
            Event::Empty(element) => {
                if self.root_closed {
                    return Err(after_root());
                }
                self.root_closed = self.depth == 0;
                Token::Empty(tag, attributes(&self.reader, &self.part, &element)?)
            }
            Event::End(_) => {
                self.depth = self.depth.saturating_sub(1);
                self.root_closed = self.depth == 0;
                Token::End(tag)
            }
            Event::Text(content) => {
                let text = content.xml10_content().into_owned();
                if self.root_closed && !text.trim().is_empty() {
                    return Err(after_root());
                }
                Token::Text(text)
            }
            Event::CData(content) => Token::Text(content.xml10_content().into_owned()),
            Event::GeneralRef(reference) => Token::Text(reference_text(&reference, &self.part)?),
            Event::Eof if self.depth > 0 => {
                return Err(Error::malformed(&self.part, "unexpected end of file"));
            }
            Event::Eof => Token::Eof,
            _ => Token::Text(String::new()),
        })
    }

    /// Skips what is left of the element whose start was just read.
    pub(crate) fn skip(&mut self) -> Result<(), Error> {
        let mut depth = 0_usize;
        loop {
            match self.next()? {
                Token::Start(..) => depth += 1,
                Token::End(_) => {
                    if depth == 0 {
                        return Ok(());
                    }
                    depth -= 1;
                }
                Token::Eof => return Ok(()),
                _ => {}
            }
        }
    }
}

/// The values of the attributes of `element` that the reader uses.
fn attributes<R: BufRead>(
    reader: &NsReader<R>,
    part: &str,
    element: &BytesStart<'_>,
) -> Result<Attrs, Error> {
    let mut attrs = Attrs::default();
    let mut iterator = element.attributes();
    // A repeated attribute is not an error: `LibreOffice` reads it too.
    iterator.with_checks(false);
    for attribute in iterator {
        let attribute = attribute.map_err(|error| Error::malformed(part, error.to_string()))?;
        let (resolved, local) = reader.resolver().resolve_attribute(attribute.key);
        let ResolveResult::Bound(namespace) = resolved else {
            continue;
        };
        let value = attribute
            .normalized_value(XmlVersion::Implicit1_0)
            .map_err(|source| Error::xml(part, source))?
            .into_owned();
        if namespace.0 == TABLE && CALCULATION_ATTRIBUTES.contains(&local.as_ref()) {
            attrs
                .calculation
                .push((local.as_ref().to_owned(), value.clone()));
        }
        if let Some(slot) = rule_slot(&mut attrs, namespace.0, local.as_ref()) {
            *slot = Some(value);
            continue;
        }
        let slot = match (namespace.0, local.as_ref()) {
            (OFFICE, "value-type") => &mut attrs.value_type,
            (OFFICE, "value") => &mut attrs.value,
            (OFFICE, "string-value") => &mut attrs.string_value,
            (OFFICE, "boolean-value") => &mut attrs.boolean_value,
            (OFFICE, "date-value") => &mut attrs.date_value,
            (TABLE, "date-value") => &mut attrs.null_date,
            (OFFICE, "time-value") => &mut attrs.time_value,
            (CALCEXT, "value-type") => &mut attrs.calcext_type,
            (CALCEXT, "contains-footer") => &mut attrs.contains_footer,
            (TABLE, "formula") => &mut attrs.formula,
            (TABLE, "cell-range-address") => &mut attrs.range_address,
            (TABLE, "expression") => &mut attrs.expression,
            (TABLE | CALCEXT | STYLE, "base-cell-address") => &mut attrs.base_cell,
            (TABLE, "print-ranges") => &mut attrs.print_ranges,
            (TABLE, "condition") => &mut attrs.condition,
            (TABLE, "allow-empty-cell") => &mut attrs.allow_empty,
            (TABLE, "display-list") => &mut attrs.display_list,
            (TABLE, "message-type") => &mut attrs.message_type,
            (TABLE, "title") => &mut attrs.title,
            (TABLE, "content-validation-name") => &mut attrs.validation_name,
            (TABLE, "target-range-address") => &mut attrs.target_range,
            (TABLE, "display-filter-buttons") => &mut attrs.filter_buttons,
            (TABLE, "contains-header") => &mut attrs.contains_header,
            (TABLE, "operator") => &mut attrs.operator,
            (TABLE, "field-number") => &mut attrs.field_number,
            (TABLE, "value") => &mut attrs.filter_value,
            (TABLE, "data-type") => &mut attrs.data_type,
            (TABLE, "protected") => &mut attrs.protected,
            (TABLE, "number-columns-spanned") => &mut attrs.columns_spanned,
            (TABLE, "number-rows-spanned") => &mut attrs.rows_spanned,
            (CALCEXT, "target-range-address") => &mut attrs.format_range,
            (CALCEXT, "value") => &mut attrs.format_value,
            (STYLE, "condition") => &mut attrs.map_condition,
            (TABLE, "number-columns-repeated") => &mut attrs.columns_repeated,
            (TABLE, "number-rows-repeated") => &mut attrs.rows_repeated,
            (TABLE, "number-matrix-columns-spanned") => &mut attrs.matrix_columns,
            (TABLE, "number-matrix-rows-spanned") => &mut attrs.matrix_rows,
            (TABLE | STYLE, "name") => &mut attrs.name,
            (TABLE, "style-name") => &mut attrs.style_name,
            (TABLE, "default-cell-style-name") => &mut attrs.default_cell_style,
            (TABLE | OFFICE, "display") => &mut attrs.display,
            (TABLE, "visibility") => &mut attrs.visibility,
            (STYLE, "row-height") => &mut attrs.row_height,
            (STYLE, "column-width") => &mut attrs.column_width,
            (STYLE, "use-optimal-row-height") => &mut attrs.optimal_row_height,
            (STYLE, "use-optimal-column-width") => &mut attrs.optimal_column_width,
            (STYLE, "family") => &mut attrs.family,
            (TEXT, "c") => &mut attrs.count,
            _ => continue,
        };
        *slot = Some(value);
    }
    attrs.grammar = attrs.formula.as_deref().and_then(|formula| {
        let prefix = sheetrs_formula::grammar_prefix(formula)?;
        // The resolver looks at the prefix of a name, which ends at the first colon.
        let (resolved, _) = reader.resolver().resolve_element(QName(formula));
        let ResolveResult::Bound(namespace) = resolved else {
            return None;
        };
        FORMULA_GRAMMARS
            .iter()
            .find(|(uri, _)| *uri == namespace.0)
            .map(|(_, grammar)| (prefix.to_owned(), *grammar))
    });
    Ok(attrs)
}

fn classify(resolved: &ResolveResult<'_>, local: &str) -> Tag {
    let ResolveResult::Bound(namespace) = resolved else {
        return Tag::Other;
    };
    match (namespace.0, local) {
        (TABLE, "table") => Tag::Table,
        (TABLE, "table-row") => Tag::Row,
        (TABLE, "table-row-group" | "table-rows") => Tag::RowContainer,
        (TABLE, "table-header-rows") => Tag::HeaderRows,
        (TABLE, "table-header-columns") => Tag::HeaderColumns,
        (TABLE, "table-column") => Tag::Column,
        (TABLE, "table-column-group" | "table-columns") => Tag::ColumnContainer,
        (TABLE, "table-cell") => Tag::Cell,
        (TABLE, "covered-table-cell") => Tag::CoveredCell,
        (TABLE, "null-date") => Tag::NullDate,
        (TABLE, "calculation-settings") => Tag::CalculationSettings,
        (TABLE, "iteration") => Tag::Iteration,
        (TABLE, "named-expressions") => Tag::NamedExpressions,
        (TABLE, "named-range") => Tag::NamedRange,
        (TABLE, "named-expression") => Tag::NamedExpression,
        (TABLE, "content-validations") => Tag::ContentValidations,
        (TABLE, "content-validation") => Tag::ContentValidation,
        (TABLE, "database-range") => Tag::DatabaseRange,
        (TABLE, "filter-and") => Tag::FilterAnd,
        (TABLE, "filter-or") => Tag::FilterOr,
        (TABLE, "filter-condition") => Tag::FilterCondition,
        (TABLE, "filter-set-item") => Tag::FilterSetItem,
        (TABLE, "help-message") => Tag::HelpMessage,
        (TABLE, "error-message") => Tag::ErrorMessage,
        (CALCEXT, "conditional-formats") => Tag::ConditionalFormats,
        (CALCEXT, "conditional-format") => Tag::ConditionalFormat,
        (CALCEXT, "condition") => Tag::Condition,
        (CALCEXT, "color-scale") => Tag::ColorScale,
        (CALCEXT, "data-bar") => Tag::DataBar,
        (CALCEXT, "icon-set") => Tag::IconSet,
        (CALCEXT, "date-is") => Tag::DateIs,
        (CALCEXT, "color-scale-entry" | "formatting-entry") => Tag::ScaleEntry,
        (TEXT, "p") => Tag::Paragraph,
        (TEXT, "s") => Tag::Space,
        (TEXT, "tab") => Tag::Tab,
        (TEXT, "line-break") => Tag::LineBreak,
        (OFFICE, "annotation") => Tag::Annotation,
        (DUBLIN_CORE, "creator") => Tag::Creator,
        (DUBLIN_CORE, "date") => Tag::Date,
        (TEXT, "note" | "ruby-text") => Tag::Aside,
        (TEXT, "span") => Tag::Span,
        (TEXT, "a") => Tag::Link,
        (STYLE, "style") => Tag::Style,
        (STYLE, "map") => Tag::Map,
        (STYLE, "table-properties") => Tag::TableProperties,
        (STYLE, "table-row-properties") => Tag::RowProperties,
        (STYLE, "table-column-properties") => Tag::ColumnProperties,
        _ => Tag::Other,
    }
}

fn reference_text(reference: &BytesRef<'_>, part: &str) -> Result<String, Error> {
    if let Some(character) = reference
        .resolve_char_ref()
        .map_err(|source| Error::xml(part, source))?
    {
        return Ok(character.to_string());
    }
    let name = reference.xml10_content();
    resolve_xml_entity(&name)
        .map(str::to_owned)
        .ok_or_else(|| Error::malformed(part, format!("unknown entity &{name};")))
}
