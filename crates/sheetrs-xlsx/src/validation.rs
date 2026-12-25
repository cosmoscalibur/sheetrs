//! The `<dataValidations>` of a worksheet part: read into the model, and written from it when the
//! sheet has no part of its own to carry them.

use std::fmt::Write as _;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use sheetrs_core::{
    AlertStyle, CellPos, ListDisplay, MAX_COLS, MAX_ROWS, SheetBuilder, Validation, ValidationKind,
    ValidationOperator,
};

use crate::Error;
use crate::lexical;
use crate::xml::{attribute, element_text};

fn kind_of(name: &str) -> Option<ValidationKind> {
    Some(match name {
        "none" => ValidationKind::Any,
        "whole" => ValidationKind::Whole,
        "decimal" => ValidationKind::Decimal,
        "date" => ValidationKind::Date,
        "time" => ValidationKind::Time,
        "textLength" => ValidationKind::TextLength,
        "list" => ValidationKind::List,
        "custom" => ValidationKind::Custom,
        _ => return None,
    })
}

fn kind_name(kind: ValidationKind) -> &'static str {
    match kind {
        ValidationKind::Any => "none",
        ValidationKind::Whole => "whole",
        ValidationKind::Decimal => "decimal",
        ValidationKind::Date => "date",
        ValidationKind::Time => "time",
        ValidationKind::TextLength => "textLength",
        ValidationKind::List => "list",
        ValidationKind::Custom => "custom",
    }
}

fn operator_of(name: &str) -> Option<ValidationOperator> {
    Some(match name {
        "between" => ValidationOperator::Between,
        "notBetween" => ValidationOperator::NotBetween,
        "equal" => ValidationOperator::Equal,
        "notEqual" => ValidationOperator::NotEqual,
        "lessThan" => ValidationOperator::Less,
        "lessThanOrEqual" => ValidationOperator::LessEqual,
        "greaterThan" => ValidationOperator::Greater,
        "greaterThanOrEqual" => ValidationOperator::GreaterEqual,
        _ => return None,
    })
}

fn operator_name(operator: ValidationOperator) -> &'static str {
    match operator {
        ValidationOperator::Between => "between",
        ValidationOperator::NotBetween => "notBetween",
        ValidationOperator::Equal => "equal",
        ValidationOperator::NotEqual => "notEqual",
        ValidationOperator::Less => "lessThan",
        ValidationOperator::LessEqual => "lessThanOrEqual",
        ValidationOperator::Greater => "greaterThan",
        ValidationOperator::GreaterEqual => "greaterThanOrEqual",
    }
}

/// A boolean attribute: `1` and `true` are true, anything else is false.
fn flag(element: &BytesStart<'_>, name: &str, part: &str) -> Result<bool, Error> {
    Ok(matches!(
        attribute(element, name, part)?.as_deref(),
        Some("1" | "true")
    ))
}

/// The items of a formula that is a text between quotes, which is how a literal list is written.
fn literal_items(formula: &str) -> Option<Vec<String>> {
    let inner = formula.strip_prefix('"')?.strip_suffix('"')?;
    Some(
        inner
            .replace("\"\"", "\"")
            .split(',')
            .map(str::to_owned)
            .collect(),
    )
}

/// The rectangles of a list of references separated by spaces, as `sqref` holds them.
pub(crate) fn areas_of(sqref: &str) -> Vec<(CellPos, CellPos)> {
    sqref
        .split_whitespace()
        .filter_map(lexical::area)
        .map(|area| area.corners(MAX_ROWS, MAX_COLS))
        .collect()
}

fn validation_of(
    element: &BytesStart<'_>,
    first: String,
    second: String,
    part: &str,
) -> Result<Option<Validation>, Error> {
    let kind = match attribute(element, "type", part)?.as_deref() {
        None => ValidationKind::Any,
        Some(name) => match kind_of(name) {
            Some(kind) => kind,
            None => return Ok(None),
        },
    };
    let areas = areas_of(&attribute(element, "sqref", part)?.unwrap_or_default());
    if areas.is_empty() {
        return Ok(None);
    }
    // The office reads the relative references from the cell of the areas that comes first by
    // column, then by row.
    let anchor = areas
        .iter()
        .map(|(first, _)| *first)
        .min_by_key(|first| (first.col, first.row));
    let mut validation = Validation::new(areas, kind);
    validation.base = anchor.unwrap_or(validation.base);
    if let Some(operator) = attribute(element, "operator", part)?
        .as_deref()
        .and_then(operator_of)
    {
        validation.operator = operator;
    }
    validation.error.style = match attribute(element, "errorStyle", part)?.as_deref() {
        Some("warning") => AlertStyle::Warning,
        Some("information") => AlertStyle::Information,
        _ => AlertStyle::Stop,
    };
    validation.allow_blank = flag(element, "allowBlank", part)?;
    validation.show_list = if flag(element, "showDropDown", part)? {
        ListDisplay::Hidden
    } else {
        ListDisplay::Unsorted
    };
    validation.error.shown = flag(element, "showErrorMessage", part)?;
    validation.input.shown = flag(element, "showInputMessage", part)?;
    validation.error.title = attribute(element, "errorTitle", part)?.unwrap_or_default();
    validation.error.message = attribute(element, "error", part)?.unwrap_or_default();
    validation.input.title = attribute(element, "promptTitle", part)?.unwrap_or_default();
    validation.input.message = attribute(element, "prompt", part)?.unwrap_or_default();
    match (kind, literal_items(&first)) {
        (ValidationKind::List, Some(items)) => validation.items = items,
        _ => validation.first = first,
    }
    validation.second = second;
    Ok(Some(validation))
}

/// What a `dataValidation` element has been read so far.
struct Pending {
    element: BytesStart<'static>,
    first: String,
    second: String,
    /// The areas that a child `sqref` gives (the form of `extLst`).
    sqref: Option<String>,
}

/// Whether the elements opened, outermost first, are one that holds validations: the
/// `<dataValidations>` child of the worksheet, or the one of the `ext` of an `extLst` (the form
/// that Excel gives the validations that refer to other sheets), which `LibreOffice` reads too.
fn holds_validations(path: &[String]) -> bool {
    match path {
        [list] => list == "dataValidations",
        [list, ext, validations] => {
            list == "extLst" && ext == "ext" && validations == "dataValidations"
        }
        _ => false,
    }
}

/// Gives `sheet` the validations of the `<dataValidations>` child of the worksheet and of its
/// `extLst` that `tail` holds, which is the part after its `<sheetData>`.
pub(crate) fn read(tail: &[u8], sheet: &mut SheetBuilder<'_>, part: &str) -> Result<(), Error> {
    let mut reader = Reader::from_reader(tail);
    reader.config_mut().check_end_names = false;
    reader.config_mut().allow_unmatched_ends = true;
    let mut path: Vec<String> = Vec::new();
    let mut pending: Option<Pending> = None;
    let mut buf = Vec::new();
    let finish = |pending: Pending, sheet: &mut SheetBuilder<'_>| -> Result<(), Error> {
        let mut element = pending.element;
        if let Some(sqref) = pending.sqref {
            element.push_attribute(("sqref", sqref.as_str()));
        }
        if let Some(validation) = validation_of(&element, pending.first, pending.second, part)? {
            sheet.add_validation(validation);
        }
        Ok(())
    };
    loop {
        buf.clear();
        match reader
            .read_event_into(&mut buf)
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Start(element) => {
                let name = element.local_name().as_ref().to_owned();
                if pending.is_none() && holds_validations(&path) && name == "dataValidation" {
                    pending = Some(Pending {
                        element: element.into_owned(),
                        first: String::new(),
                        second: String::new(),
                        sqref: None,
                    });
                } else if pending.is_some() {
                    // A formula is the text of `formula1` (in `extLst` the text of the `f` inside it).
                    let slot = (path.last().map(String::as_str) == Some("dataValidation")
                        && matches!(name.as_str(), "formula1" | "formula2" | "sqref"))
                    .then(|| name.clone());
                    if let Some(slot) = slot {
                        let mut scratch = Vec::new();
                        let text = element_text(&mut reader, &mut scratch, part)?;
                        if let Some(pending) = pending.as_mut() {
                            match slot.as_str() {
                                "formula1" => pending.first = text,
                                "formula2" => pending.second = text,
                                _ => pending.sqref = Some(text),
                            }
                        }
                        continue;
                    }
                }
                path.push(name);
            }
            Event::Empty(element) => {
                if pending.is_none()
                    && holds_validations(&path)
                    && element.local_name().as_ref() == "dataValidation"
                    && let Some(validation) =
                        validation_of(&element, String::new(), String::new(), part)?
                {
                    sheet.add_validation(validation);
                }
            }
            Event::End(_) => {
                if path.pop().as_deref() == Some("dataValidation")
                    && let Some(pending) = pending.take()
                {
                    finish(pending, sheet)?;
                }
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

fn push_escaped(out: &mut String, text: &str) {
    for character in text.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            other => out.push(other),
        }
    }
}

pub(crate) fn push_attribute(out: &mut String, name: &str, value: &str) {
    if !value.is_empty() {
        let _ = write!(out, " {name}=\"");
        // A line break or a tab written as it is in an attribute reads as a space.
        for character in value.chars() {
            match character {
                '\n' => out.push_str("&#10;"),
                '\r' => out.push_str("&#13;"),
                '\t' => out.push_str("&#9;"),
                other => push_escaped(out, other.encode_utf8(&mut [0; 4])),
            }
        }
        out.push('"');
    }
}

/// The reference of a rectangle: `A1` for one cell, `A1:B2` otherwise.
fn reference(first: CellPos, last: CellPos) -> String {
    let cell = |pos: CellPos| format!("{}{}", column_letters(pos.col), pos.row + 1);
    if first == last {
        cell(first)
    } else {
        format!("{}:{}", cell(first), cell(last))
    }
}

fn column_letters(col: u32) -> String {
    let mut number = col + 1;
    let mut letters = Vec::new();
    while number > 0 {
        let rest = (number - 1) % 26;
        letters.push(char::from(b'A' + u8::try_from(rest).expect("below 26")));
        number = (number - 1) / 26;
    }
    letters.iter().rev().collect()
}

/// The `<dataValidations>` element for `validations`, with each formula body converted to the
/// grammar of XLSX by `convert`; empty when there are none.
///
/// # Errors
///
/// [`Error::Unsupported`] when a literal list has an item with a comma, which XLSX cannot hold.
pub(crate) fn render(
    validations: &[Validation],
    convert: &dyn Fn(&str) -> Result<String, Error>,
) -> Result<String, Error> {
    if validations.is_empty() {
        return Ok(String::new());
    }
    let mut out = format!("<dataValidations count=\"{}\">", validations.len());
    for validation in validations {
        let _ = write!(
            out,
            "<dataValidation type=\"{}\"",
            kind_name(validation.kind)
        );
        if !matches!(
            validation.kind,
            ValidationKind::Any | ValidationKind::List | ValidationKind::Custom
        ) {
            let _ = write!(out, " operator=\"{}\"", operator_name(validation.operator));
        }
        match validation.error.style {
            AlertStyle::Stop => {}
            AlertStyle::Warning => out.push_str(" errorStyle=\"warning\""),
            AlertStyle::Information => out.push_str(" errorStyle=\"information\""),
        }
        if validation.allow_blank {
            out.push_str(" allowBlank=\"1\"");
        }
        if validation.show_list == ListDisplay::Hidden {
            out.push_str(" showDropDown=\"1\"");
        }
        if validation.input.shown {
            out.push_str(" showInputMessage=\"1\"");
        }
        if validation.error.shown {
            out.push_str(" showErrorMessage=\"1\"");
        }
        push_attribute(&mut out, "errorTitle", &validation.error.title);
        push_attribute(&mut out, "error", &validation.error.message);
        push_attribute(&mut out, "promptTitle", &validation.input.title);
        push_attribute(&mut out, "prompt", &validation.input.message);
        let sqref: Vec<String> = validation
            .areas
            .iter()
            .map(|(first, last)| reference(*first, *last))
            .collect();
        let _ = write!(out, " sqref=\"{}\">", sqref.join(" "));
        let first = if validation.items.is_empty() {
            convert(&validation.first)?
        } else {
            if validation.items.iter().any(|item| item.contains(',')) {
                return Err(Error::Unsupported(
                    "a list item of a data validation has a comma".to_owned(),
                ));
            }
            format!("\"{}\"", validation.items.join(",").replace('"', "\"\""))
        };
        if !first.is_empty() {
            out.push_str("<formula1>");
            push_escaped(&mut out, &first);
            out.push_str("</formula1>");
        }
        if !validation.second.is_empty() {
            out.push_str("<formula2>");
            push_escaped(&mut out, &convert(&validation.second)?);
            out.push_str("</formula2>");
        }
        out.push_str("</dataValidation>");
    }
    out.push_str("</dataValidations>");
    Ok(out)
}
