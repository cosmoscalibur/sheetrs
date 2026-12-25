//! The data validations of `content.xml`: the definitions in `table:content-validations` and the
//! cells that name them.

use std::collections::HashMap;
use std::io::BufRead;

use sheetrs_core::{
    AlertStyle, CellPos, ListDisplay, MAX_COLS, MAX_ROWS, Validation, ValidationKind,
    ValidationOperator,
};

use crate::Error;
use crate::filter::end_of;
use crate::tokens::{Attrs, Tag, Token, Tokens};

/// A validation as its definition says, before it is given the cells that name it.
pub(crate) struct Definition(Validation, Option<CellPos>);

/// The pieces of `text` between the separators that are outside quotes, brackets and
/// parentheses; `separator` gives the length of the separator that `text` starts with, if it
/// does.
pub(crate) fn split_top(text: &str, separator: impl Fn(&str) -> Option<usize>) -> Vec<String> {
    let mut parts = Vec::new();
    let mut start = 0;
    let mut at = 0;
    let mut depth = 0_usize;
    let mut quote: Option<char> = None;
    while let Some(character) = text.get(at..).and_then(|rest| rest.chars().next()) {
        let rest = &text[at..];
        let width = character.len_utf8();
        if let Some(open) = quote {
            if character == open {
                quote = None;
            }
        } else if matches!(character, '"' | '\'') {
            quote = Some(character);
        } else if matches!(character, '(' | '[' | '{') {
            depth += 1;
        } else if matches!(character, ')' | ']' | '}') {
            depth = depth.saturating_sub(1);
        } else if depth == 0
            && let Some(length) = separator(rest)
        {
            parts.push(text[start..at].to_owned());
            at += length;
            start = at;
            continue;
        }
        at += width;
    }
    parts.push(text[start..].to_owned());
    parts
}

/// The pieces of `text` between the argument separators (`,` and `;`).
pub(crate) fn split_arguments(text: &str) -> Vec<String> {
    split_top(text, |rest| rest.starts_with([',', ';']).then_some(1))
}

/// The conditions that `text` joins with ` and `.
fn split_and(text: &str) -> Vec<String> {
    split_top(text, |rest| rest.starts_with(" and ").then_some(5))
}

/// The text between the parentheses of the call `name(...)` that `part` is.
pub(crate) fn arguments<'a>(part: &'a str, name: &str) -> Option<&'a str> {
    part.strip_prefix(name)?
        .strip_prefix('(')?
        .strip_suffix(')')
}

/// A comparison written `cell-content()<limit`, as the operator and the limit.
fn comparison<'a>(part: &'a str, name: &str) -> Option<(ValidationOperator, &'a str)> {
    let rest = part.strip_prefix(name)?.strip_prefix("()")?;
    [
        ("<=", ValidationOperator::LessEqual),
        (">=", ValidationOperator::GreaterEqual),
        ("!=", ValidationOperator::NotEqual),
        ("<", ValidationOperator::Less),
        (">", ValidationOperator::Greater),
        ("=", ValidationOperator::Equal),
    ]
    .into_iter()
    .find_map(|(sign, operator)| Some((operator, rest.strip_prefix(sign)?)))
}

/// The text of a string literal of a formula, without its quotes.
fn literal(argument: &str) -> Option<String> {
    let inner = argument.trim().strip_prefix('"')?.strip_suffix('"')?;
    Some(inner.replace("\"\"", "\""))
}

/// What the condition of a validation says, applied to `validation`; `false` when it is a
/// condition that the reader does not know.
fn apply_condition(validation: &mut Validation, condition: &str) -> bool {
    let condition = condition.trim();
    let head = condition.split('(').next().unwrap_or_default();
    let condition = match head.split_once(':') {
        Some(("of", _)) => condition.strip_prefix("of:").unwrap_or(condition),
        Some(_) => return false,
        None => condition,
    };
    let mut kind: Option<ValidationKind> = None;
    for part in split_and(condition) {
        let part = part.trim();
        let part = part.strip_prefix("of:").unwrap_or(part);
        let two = |text: &str| {
            let pieces = split_arguments(text);
            (pieces.first().cloned(), pieces.get(1).cloned())
        };
        let limits = |validation: &mut Validation, operator, text: &str| {
            let (first, second) = two(text);
            validation.operator = operator;
            validation.first = first.unwrap_or_default();
            validation.second = second.unwrap_or_default();
        };
        if let Some(found) = match part {
            "cell-content-is-whole-number()" => Some(ValidationKind::Whole),
            "cell-content-is-decimal-number()" => Some(ValidationKind::Decimal),
            "cell-content-is-date()" => Some(ValidationKind::Date),
            "cell-content-is-time()" => Some(ValidationKind::Time),
            _ => None,
        } {
            kind = Some(found);
        } else if let Some(text) = arguments(part, "cell-content-is-between") {
            limits(validation, ValidationOperator::Between, text);
            kind = kind.or(Some(ValidationKind::Decimal));
        } else if let Some(text) = arguments(part, "cell-content-is-not-between") {
            limits(validation, ValidationOperator::NotBetween, text);
            kind = kind.or(Some(ValidationKind::Decimal));
        } else if let Some((operator, limit)) = comparison(part, "cell-content") {
            validation.operator = operator;
            limit.clone_into(&mut validation.first);
            kind = kind.or(Some(ValidationKind::Decimal));
        } else if let Some(text) = arguments(part, "cell-content-text-length-is-between") {
            limits(validation, ValidationOperator::Between, text);
            kind = Some(ValidationKind::TextLength);
        } else if let Some(text) = arguments(part, "cell-content-text-length-is-not-between") {
            limits(validation, ValidationOperator::NotBetween, text);
            kind = Some(ValidationKind::TextLength);
        } else if let Some((operator, limit)) = comparison(part, "cell-content-text-length") {
            validation.operator = operator;
            limit.clone_into(&mut validation.first);
            kind = Some(ValidationKind::TextLength);
        } else if let Some(text) = arguments(part, "cell-content-is-in-list") {
            let items: Option<Vec<String>> =
                split_top(text, |rest| rest.starts_with(';').then_some(1))
                    .iter()
                    .map(|item| literal(item))
                    .collect();
            match items {
                Some(items) if !text.trim().is_empty() => validation.items = items,
                _ => text.clone_into(&mut validation.first),
            }
            kind = Some(ValidationKind::List);
        } else if let Some(text) = arguments(part, "is-true-formula") {
            text.clone_into(&mut validation.first);
            kind = Some(ValidationKind::Custom);
        } else {
            return false;
        }
    }
    validation.kind = kind.unwrap_or(ValidationKind::Any);
    true
}

/// The text of the paragraphs of a message, one per line.
fn message(paragraphs: &[String]) -> String {
    paragraphs.join("\n")
}

fn definition(attrs: &Attrs) -> Option<Definition> {
    let mut validation = Validation::new(Vec::new(), ValidationKind::Any);
    if let Some(condition) = attrs.condition.as_deref()
        && !apply_condition(&mut validation, condition)
    {
        return None;
    }
    validation.allow_blank = attrs.allow_empty.as_deref() != Some("false");
    // The office hides the arrow for `no` only; `none` and any value it does not know show it.
    validation.show_list = match attrs.display_list.as_deref() {
        Some("no") => ListDisplay::Hidden,
        Some("sort-ascending") => ListDisplay::Sorted,
        _ => ListDisplay::Unsorted,
    };
    let base = attrs
        .base_cell
        .as_deref()
        .and_then(|address| Some(end_of(address)?.1));
    Some(Definition(validation, base))
}

/// Reads the definitions of the list just opened, by name, up to the end of the list. A
/// definition with a condition that is not known is left out.
pub(crate) fn read_definitions<R: BufRead>(
    tokens: &mut Tokens<R>,
) -> Result<HashMap<String, Definition>, Error> {
    let mut found = HashMap::new();
    loop {
        match tokens.next()? {
            Token::Empty(Tag::ContentValidation, attrs) => {
                if let (Some(name), Some(found_definition)) =
                    (attrs.name.clone(), definition(&attrs))
                {
                    found.entry(name).or_insert(found_definition);
                }
            }
            Token::Start(Tag::ContentValidation, attrs) => {
                let mut current = definition(&attrs);
                loop {
                    match tokens.next()? {
                        Token::Start(
                            tag @ (Tag::HelpMessage | Tag::ErrorMessage),
                            message_attrs,
                        ) => {
                            let paragraphs = paragraphs(tokens)?;
                            if let Some(Definition(validation, _)) = current.as_mut() {
                                apply_message(validation, tag, &message_attrs, &paragraphs);
                            }
                        }
                        Token::Empty(
                            tag @ (Tag::HelpMessage | Tag::ErrorMessage),
                            message_attrs,
                        ) => {
                            if let Some(Definition(validation, _)) = current.as_mut() {
                                apply_message(validation, tag, &message_attrs, &[]);
                            }
                        }
                        Token::Start(..) => tokens.skip()?,
                        Token::End(Tag::ContentValidation) | Token::Eof => break,
                        _ => {}
                    }
                }
                if let (Some(name), Some(current)) = (attrs.name, current) {
                    found.entry(name).or_insert(current);
                }
            }
            Token::Start(..) => tokens.skip()?,
            Token::End(Tag::ContentValidations) | Token::Eof => return Ok(found),
            _ => {}
        }
    }
}

fn apply_message(validation: &mut Validation, tag: Tag, attrs: &Attrs, paragraphs: &[String]) {
    let shown = attrs.display.as_deref() != Some("false");
    let title = attrs.title.clone().unwrap_or_default();
    if tag == Tag::HelpMessage {
        validation.input.shown = shown;
        validation.input.title = title;
        validation.input.message = message(paragraphs);
    } else {
        validation.error.shown = shown;
        validation.error.style = match attrs.message_type.as_deref() {
            Some("warning") => AlertStyle::Warning,
            Some("information") => AlertStyle::Information,
            _ => AlertStyle::Stop,
        };
        validation.error.title = title;
        validation.error.message = message(paragraphs);
    }
}

/// The paragraphs of the element just opened, read up to its end.
fn paragraphs<R: BufRead>(tokens: &mut Tokens<R>) -> Result<Vec<String>, Error> {
    let mut found = Vec::new();
    loop {
        match tokens.next()? {
            Token::Start(Tag::Paragraph, _) => {
                let mut text = String::new();
                loop {
                    match tokens.next()? {
                        Token::Text(content) => text.push_str(&content),
                        Token::Start(..) => tokens.skip()?,
                        Token::End(_) | Token::Eof => break,
                        Token::Empty(..) => {}
                    }
                }
                found.push(text);
            }
            Token::Empty(Tag::Paragraph, _) => found.push(String::new()),
            Token::Start(..) => tokens.skip()?,
            Token::End(_) | Token::Eof => return Ok(found),
            _ => {}
        }
    }
}

/// The cells of a table that name validations, or styles: for each name, the runs of cells as first row,
/// last row, first column and last column, in the order they were read.
#[derive(Default)]
pub(crate) struct Marks {
    runs: Vec<(String, u64, u64, u64, u64)>,
}

impl Marks {
    /// Records that the cells from column `column` that repeat `columns` times in rows from `row`
    /// that repeat `rows` times name `name`.
    pub(crate) fn add(&mut self, name: &str, row: u64, rows: u64, column: u64, columns: u64) {
        let limit_rows = u64::from(MAX_ROWS);
        let limit_cols = u64::from(MAX_COLS);
        if row >= limit_rows || column >= limit_cols {
            return;
        }
        let last_row = row
            .saturating_add(rows)
            .saturating_sub(1)
            .min(limit_rows - 1);
        let last_column = column
            .saturating_add(columns)
            .saturating_sub(1)
            .min(limit_cols - 1);
        self.runs
            .push((name.to_owned(), row, last_row, column, last_column));
    }

    /// The validations of the table: each definition that a cell names, with the rectangles of
    /// the cells that name it.
    pub(crate) fn validations(self, definitions: &HashMap<String, Definition>) -> Vec<Validation> {
        self.areas()
            .into_iter()
            .filter_map(|(name, areas)| {
                let Definition(definition, base) = definitions.get(&name)?;
                let mut validation = definition.clone();
                validation.base = base.or_else(|| areas.first().map(|(first, _)| *first))?;
                validation.areas = areas;
                Some(validation)
            })
            .collect()
    }

    /// Each name that cells name, in the order it was first read, with the rectangles of those
    /// cells.
    pub(crate) fn areas(self) -> Vec<(String, Vec<(CellPos, CellPos)>)> {
        let mut order: Vec<String> = Vec::new();
        let mut by_name: HashMap<String, Vec<(u64, u64, u64, u64)>> = HashMap::new();
        for (name, first_row, last_row, first_col, last_col) in self.runs {
            if !by_name.contains_key(&name) {
                order.push(name.clone());
            }
            by_name
                .entry(name)
                .or_default()
                .push((first_row, last_row, first_col, last_col));
        }
        order
            .into_iter()
            .filter_map(|name| {
                let areas = merge(by_name.remove(&name)?)
                    .into_iter()
                    .filter_map(|(first_row, last_row, first_col, last_col)| {
                        Some((
                            CellPos {
                                row: u32::try_from(first_row).ok()?,
                                col: u32::try_from(first_col).ok()?,
                            },
                            CellPos {
                                row: u32::try_from(last_row).ok()?,
                                col: u32::try_from(last_col).ok()?,
                            },
                        ))
                    })
                    .collect();
                Some((name, areas))
            })
            .collect()
    }
}

/// Joins runs that touch into rectangles: first those side by side in the same rows, then those
/// one below the other in the same columns.
fn merge(mut runs: Vec<(u64, u64, u64, u64)>) -> Vec<(u64, u64, u64, u64)> {
    runs.sort_unstable();
    let mut wide: Vec<(u64, u64, u64, u64)> = Vec::new();
    for run in runs {
        match wide.last_mut() {
            Some(last) if last.0 == run.0 && last.1 == run.1 && last.3 + 1 == run.2 => {
                last.3 = run.3;
            }
            _ => wide.push(run),
        }
    }
    wide.sort_unstable_by_key(|(first_row, last_row, first_col, last_col)| {
        (*first_col, *last_col, *first_row, *last_row)
    });
    let mut tall: Vec<(u64, u64, u64, u64)> = Vec::new();
    for run in wide {
        match tall.last_mut() {
            Some(last) if last.2 == run.2 && last.3 == run.3 && last.1 + 1 == run.0 => {
                last.1 = run.1;
            }
            _ => tall.push(run),
        }
    }
    tall.sort_unstable_by_key(|(first_row, last_row, first_col, last_col)| {
        (*first_row, *first_col, *last_row, *last_col)
    });
    tall
}

/// A run of rows that all have the same cells with a validation: the cells, as first column, last
/// column and the number of the validation that applies to them.
pub(crate) struct Band {
    /// The first row of the run.
    pub first: u32,
    /// The row after the last one of the run.
    pub end: u32,
    /// The columns with a validation, in order and without overlap.
    pub columns: Vec<(u32, u32, usize)>,
}

/// The cells of a sheet that name a validation, as runs of rows.
#[derive(Default)]
pub(crate) struct Bands(pub Vec<Band>);

impl Bands {
    /// The run that holds `row`.
    pub(crate) fn at(&self, row: u32) -> Option<&Band> {
        let index = self.0.partition_point(|band| band.end <= row);
        self.0.get(index).filter(|band| band.first <= row)
    }

    /// The first row after `row` where the cells with a validation change.
    pub(crate) fn boundary_after(&self, row: u32) -> Option<u32> {
        let index = self.0.partition_point(|band| band.end <= row);
        self.0.get(index).map(|band| {
            if band.first <= row {
                band.end
            } else {
                band.first
            }
        })
    }

    /// The row after the last one with a validation.
    pub(crate) fn end(&self) -> u32 {
        self.0.last().map_or(0, |band| band.end)
    }
}

/// The validations of a workbook as they are written: the element that defines them and, for each
/// sheet, the cells that name them.
pub(crate) struct Written {
    /// The `table:content-validations` element, empty when no sheet has a validation.
    pub definitions: String,
    /// The cells that name a validation, for each sheet.
    pub sheets: Vec<Bands>,
}

/// The cells that `areas` cover, as runs of rows. Where areas overlap the one that comes last
/// applies.
fn bands(areas: &[(u32, u32, u32, u32, usize)]) -> Bands {
    let mut rows: Vec<u32> = areas
        .iter()
        .flat_map(|(first, last, _, _, _)| [*first, *last + 1])
        .collect();
    rows.sort_unstable();
    rows.dedup();
    let mut found: Vec<Band> = Vec::new();
    for window in rows.windows(2) {
        let (first, end) = (window[0], window[1]);
        let covering: Vec<_> = areas
            .iter()
            .filter(|(from, to, _, _, _)| *from <= first && first <= *to)
            .collect();
        if covering.is_empty() {
            continue;
        }
        let mut edges: Vec<u32> = covering
            .iter()
            .flat_map(|(_, _, from, to, _)| [*from, *to + 1])
            .collect();
        edges.sort_unstable();
        edges.dedup();
        let mut columns: Vec<(u32, u32, usize)> = Vec::new();
        for edge in edges.windows(2) {
            let (from, to) = (edge[0], edge[1] - 1);
            let Some((_, _, _, _, number)) = covering
                .iter()
                .rev()
                .find(|(_, _, low, high, _)| *low <= from && from <= *high)
            else {
                continue;
            };
            match columns.last_mut() {
                Some(last) if last.1 + 1 == from && last.2 == *number => last.1 = to,
                _ => columns.push((from, to, *number)),
            }
        }
        match found.last_mut() {
            Some(last) if last.end == first && last.columns == columns => last.end = end,
            _ => found.push(Band {
                first,
                end,
                columns,
            }),
        }
    }
    Bands(found)
}

fn push_text(out: &mut String, text: &str) {
    for line in text.split('\n') {
        out.push_str("<text:p>");
        crate::write::push_inline(out, line);
        out.push_str("</text:p>");
    }
}

/// The condition of `validation` as the office writes it, or `None` for a validation of any value.
fn condition(
    validation: &Validation,
    convert: &dyn Fn(&str) -> Result<String, Error>,
) -> Result<Option<String>, Error> {
    let limit = |text: &str| -> Result<String, Error> {
        if text.is_empty() {
            Ok("0".to_owned())
        } else {
            convert(text)
        }
    };
    let sign = |operator| match operator {
        ValidationOperator::Equal => "=",
        ValidationOperator::NotEqual => "!=",
        ValidationOperator::Less => "<",
        ValidationOperator::LessEqual => "<=",
        ValidationOperator::Greater => ">",
        _ => ">=",
    };
    let comparison = |name: &str| -> Result<String, Error> {
        Ok(match validation.operator {
            ValidationOperator::Between => format!(
                "{name}-is-between({},{})",
                limit(&validation.first)?,
                limit(&validation.second)?
            ),
            ValidationOperator::NotBetween => format!(
                "{name}-is-not-between({},{})",
                limit(&validation.first)?,
                limit(&validation.second)?
            ),
            operator => format!("{name}(){}{}", sign(operator), limit(&validation.first)?),
        })
    };
    let number = |kind: &str| -> Result<String, Error> {
        let rest = comparison("cell-content")?;
        Ok(format!("of:cell-content-is-{kind}() and {rest}"))
    };
    Ok(Some(match validation.kind {
        ValidationKind::Any => return Ok(None),
        ValidationKind::Whole => number("whole-number")?,
        ValidationKind::Decimal => number("decimal-number")?,
        ValidationKind::Date => number("date")?,
        ValidationKind::Time => number("time")?,
        ValidationKind::TextLength => {
            format!("of:{}", comparison("cell-content-text-length")?)
        }
        ValidationKind::List => {
            let inner = if validation.items.is_empty() {
                convert(&validation.first)?
            } else {
                validation
                    .items
                    .iter()
                    .map(|item| format!("\"{}\"", item.replace('"', "\"\"")))
                    .collect::<Vec<_>>()
                    .join(";")
            };
            format!("of:cell-content-is-in-list({inner})")
        }
        ValidationKind::Custom => {
            format!("of:is-true-formula({})", convert(&validation.first)?)
        }
    }))
}

fn alert_name(style: AlertStyle) -> &'static str {
    match style {
        AlertStyle::Stop => "stop",
        AlertStyle::Warning => "warning",
        AlertStyle::Information => "information",
    }
}

/// The name of a column as the letters of a cell address.
fn column_letters(col: u32) -> String {
    let mut number = col + 1;
    let mut letters = Vec::new();
    while number > 0 {
        let rest = u8::try_from((number - 1) % 26).unwrap_or(0);
        letters.push(char::from(b'A' + rest));
        number = (number - 1) / 26;
    }
    letters.iter().rev().collect()
}

/// The element that defines `validation`, which is number `number` and whose cells are of `sheet`,
/// with its limits made into the grammar of ODS by `convert`.
fn definition_element(
    validation: &Validation,
    (number, sheet, base): (usize, &str, CellPos),
    convert: &dyn Fn(&str) -> Result<String, Error>,
) -> Result<String, Error> {
    use std::fmt::Write as _;
    let mut out = format!(r#"<table:content-validation table:name="val{number}""#);
    if let Some(text) = condition(validation, convert)? {
        out.push_str(r#" table:condition=""#);
        crate::write::push_attribute(&mut out, &text);
        out.push('"');
    }
    let _ = write!(
        out,
        r#" table:allow-empty-cell="{}""#,
        validation.allow_blank
    );
    match validation.show_list {
        ListDisplay::Hidden => out.push_str(r#" table:display-list="no""#),
        ListDisplay::Sorted => out.push_str(r#" table:display-list="sort-ascending""#),
        ListDisplay::Unsorted if validation.kind == ValidationKind::List => {
            out.push_str(r#" table:display-list="unsorted""#);
        }
        ListDisplay::Unsorted => {}
    }
    out.push_str(r#" table:base-cell-address=""#);
    let address = format!(
        "'{}'.{}{}",
        sheet.replace('\'', "''"),
        column_letters(base.col),
        base.row + 1
    );
    crate::write::push_attribute(&mut out, &address);
    out.push('"');
    let input = &validation.input;
    let alert = &validation.error;
    let has_input = input.shown || !input.title.is_empty() || !input.message.is_empty();
    let has_alert = alert.shown || !alert.title.is_empty() || !alert.message.is_empty();
    if !has_input && !has_alert {
        out.push_str("/>");
        return Ok(out);
    }
    out.push('>');
    if has_input {
        out.push_str("<table:help-message");
        if !input.title.is_empty() {
            out.push_str(r#" table:title=""#);
            crate::write::push_attribute(&mut out, &input.title);
            out.push('"');
        }
        let _ = write!(out, r#" table:display="{}">"#, input.shown);
        push_text(&mut out, &input.message);
        out.push_str("</table:help-message>");
    }
    if has_alert {
        let _ = write!(
            out,
            r#"<table:error-message table:message-type="{}""#,
            alert_name(alert.style)
        );
        if !alert.title.is_empty() {
            out.push_str(r#" table:title=""#);
            crate::write::push_attribute(&mut out, &alert.title);
            out.push('"');
        }
        let _ = write!(out, r#" table:display="{}">"#, alert.shown);
        push_text(&mut out, &alert.message);
        out.push_str("</table:error-message>");
    }
    out.push_str("</table:content-validation>");
    Ok(out)
}

/// Writes the validations of every sheet of `workbook`, with the formulas of their limits made
/// into the grammar of ODS by `convert`.
///
/// # Errors
///
/// What `convert` fails with.
pub(crate) fn written(
    workbook: &sheetrs_core::Workbook,
    convert: &dyn Fn(&str) -> Result<String, Error>,
) -> Result<Written, Error> {
    let mut definitions = String::new();
    let mut sheets = Vec::new();
    let mut number = 0_usize;
    for sheet in workbook.sheets() {
        let mut areas: Vec<(u32, u32, u32, u32, usize)> = Vec::new();
        for validation in sheet.validations() {
            if validation.areas.is_empty() {
                continue;
            }
            number += 1;
            for (first, last) in &validation.areas {
                areas.push((first.row, last.row, first.col, last.col, number));
            }
            definitions.push_str(&definition_element(
                validation,
                (number, sheet.name(), validation.base),
                convert,
            )?);
        }
        sheets.push(bands(&areas));
    }
    if !definitions.is_empty() {
        definitions =
            format!("<table:content-validations>{definitions}</table:content-validations>");
    }
    Ok(Written {
        definitions,
        sheets,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn parsed(condition: &str) -> Option<Validation> {
        let mut validation = Validation::new(Vec::new(), ValidationKind::Any);
        apply_condition(&mut validation, condition).then_some(validation)
    }

    #[test]
    fn a_whole_number_between_condition_is_read_with_its_kind_operator_and_limits() {
        let between = parsed("of:cell-content-is-whole-number() and cell-content-is-between(1,10)")
            .expect("known");
        assert_eq!(
            (
                between.kind,
                between.operator,
                between.first.as_str(),
                between.second.as_str()
            ),
            (
                ValidationKind::Whole,
                ValidationOperator::Between,
                "1",
                "10"
            )
        );
    }

    #[test]
    fn a_list_condition_is_read_with_its_items() {
        let list = parsed("of:cell-content-is-in-list(\"a\";\"b and c\";\"d;e\")").expect("known");
        assert_eq!(list.items, ["a", "b and c", "d;e"]);
    }

    #[test]
    fn a_list_condition_over_a_range_is_read_as_its_reference() {
        let range = parsed("of:cell-content-is-in-list([.$D$1:.$D$3])").expect("known");
        assert_eq!(
            (range.items.len(), range.first.as_str()),
            (0, "[.$D$1:.$D$3]")
        );
    }

    #[test]
    fn a_custom_condition_is_read_with_its_formula() {
        let custom = parsed("of:is-true-formula([.A7]>5)").expect("known");
        assert_eq!(
            (custom.kind, custom.first.as_str()),
            (ValidationKind::Custom, "[.A7]>5")
        );
    }

    #[test]
    fn a_text_length_condition_is_read_with_its_operator() {
        let length = parsed("of:cell-content-text-length()>=2").expect("known");
        assert_eq!(
            (length.kind, length.operator, length.first.as_str()),
            (
                ValidationKind::TextLength,
                ValidationOperator::GreaterEqual,
                "2"
            )
        );
    }

    #[test]
    fn a_decimal_condition_that_differs_from_a_cell_is_read_with_its_operator() {
        let not =
            parsed("of:cell-content-is-decimal-number() and cell-content()!=[.B1]").expect("known");
        assert_eq!(
            (not.kind, not.operator, not.first.as_str()),
            (
                ValidationKind::Decimal,
                ValidationOperator::NotEqual,
                "[.B1]"
            )
        );
    }

    #[test]
    fn unknown_conditions_are_refused() {
        assert!(parsed("oooc:cell-content-is-between(1;2)").is_none());
        assert!(parsed("of:cell-content-is-green()").is_none());
    }

    #[test]
    fn runs_merge_into_rectangles() {
        // Two cells of one row and the same two of the next make one rectangle; a cell apart stays.
        let merged = merge(vec![(0, 0, 0, 0), (0, 0, 1, 1), (1, 1, 0, 1), (5, 5, 3, 3)]);
        assert_eq!(merged, vec![(0, 1, 0, 1), (5, 5, 3, 3)]);
    }
}
