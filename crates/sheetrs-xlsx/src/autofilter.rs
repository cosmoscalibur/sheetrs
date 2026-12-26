//! The `<autoFilter>` of a worksheet part: the rows it covers are the ones whose hidden state is
//! a filter's.

use std::collections::BTreeSet;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use sheetrs_core::{
    AutoFilter, CellPos, FilterCondition, FilterOperator, MAX_COLS, MAX_ROWS, SheetBuilder,
};

use crate::Error;
use crate::lexical;
use crate::xml::attribute;

/// The row, from zero, of a cell address such as `A3` or `$A$3`.
fn row_of(address: &str) -> Option<u32> {
    let digits = address.trim_start_matches(|c: char| c == '$' || c.is_ascii_alphabetic());
    let row: u32 = digits.trim_start_matches('$').parse().ok()?;
    row.checked_sub(1).filter(|row| *row < MAX_ROWS)
}

/// The first and last row, from zero, of the `ref` of the `<autoFilter>` child of the worksheet
/// that `tail` holds, which is the part after its `<sheetData>`.
fn covered_rows(tail: &[u8], part: &str) -> Result<Option<(u32, u32)>, Error> {
    let mut reader = Reader::from_reader(tail);
    reader.config_mut().check_end_names = false;
    reader.config_mut().allow_unmatched_ends = true;
    let mut depth = 0_usize;
    loop {
        match reader
            .read_event()
            .map_err(|source| Error::xml(part, source))?
        {
            Event::Start(element) | Event::Empty(element)
                if depth == 0 && element.local_name().as_ref() == "autoFilter" =>
            {
                let Some(reference) = attribute(&element, "ref", part)? else {
                    return Ok(None);
                };
                let (first, last) = reference
                    .split_once(':')
                    .unwrap_or((reference.as_str(), reference.as_str()));
                return Ok(row_of(first.trim())
                    .zip(row_of(last.trim()))
                    .filter(|(first, last)| first <= last));
            }
            Event::Start(_) => depth += 1,
            Event::End(_) => depth = depth.saturating_sub(1),
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// Makes filtered the rows of `sheet` that the `<autoFilter>` in `tail` hides: a stretch of
/// consecutive hidden rows that starts inside the rows the filter covers is filtered up to
/// where the filter ends, and a stretch that starts before them stays hidden by hand.
pub(crate) fn mark(tail: &[u8], sheet: &mut SheetBuilder<'_>, part: &str) -> Result<(), Error> {
    if let Some((first, last)) = covered_rows(tail, part)? {
        sheet.mark_filtered_rows(first, last);
    }
    Ok(())
}

/// The conditions that the `<filterColumn>` elements of an `<autoFilter>` make, as the office
/// keeps them (`saved ODS` of `autofilter_observations.tsv`): a list of values is an equality with
/// its items, a custom filter is its operators (a wildcard at the start or the end of an equality is
/// a text that begins, ends or holds), the greatest and the least values are their own operators, a
/// filter on blanks is a condition on empty cells and a dynamic filter makes none.
struct Column {
    field: u32,
    hidden: bool,
    values: Vec<String>,
    blank: bool,
    custom: Vec<(String, String)>,
    and: bool,
    top: Option<(bool, bool, String)>,
}

/// The column of a `<filterColumn>`, before its criteria are read. Its button is hidden with
/// `hiddenButton`, or without `showButton`.
fn column_of(element: &BytesStart<'_>, part: &str) -> Result<Column, Error> {
    let flag = |name| {
        attribute(element, name, part).map(|found| found.map(|text| lexical::workbook_flag(&text)))
    };
    Ok(Column {
        field: attribute(element, "colId", part)?
            .and_then(|id| id.trim().parse().ok())
            .unwrap_or(0),
        hidden: flag("hiddenButton")? == Some(true) || flag("showButton")? == Some(false),
        values: Vec::new(),
        blank: false,
        custom: Vec::new(),
        and: false,
        top: None,
    })
}

fn custom_condition(field: u32, operator: &str, value: &str) -> Option<FilterCondition> {
    let (operator, text) = match operator {
        "equal" | "notEqual" => {
            let negated = operator == "notEqual";
            let starts = value.starts_with('*');
            let ends = value.ends_with('*') && value.len() > 1;
            let inner = value.trim_start_matches('*').trim_end_matches('*');
            let operator = match (starts, ends, negated) {
                (true, true, false) => FilterOperator::Contains,
                (true, true, true) => FilterOperator::DoesNotContain,
                (true, false, false) => FilterOperator::EndsWith,
                (true, false, true) => FilterOperator::DoesNotEndWith,
                (false, true, false) => FilterOperator::BeginsWith,
                (false, true, true) => FilterOperator::DoesNotBeginWith,
                (false, false, false) => FilterOperator::Equal,
                (false, false, true) => FilterOperator::NotEqual,
            };
            let text = if starts || ends { inner } else { value };
            (operator, text.to_owned())
        }
        "lessThan" => (FilterOperator::Less, value.to_owned()),
        "lessThanOrEqual" => (FilterOperator::LessEqual, value.to_owned()),
        "greaterThan" => (FilterOperator::Greater, value.to_owned()),
        "greaterThanOrEqual" => (FilterOperator::GreaterEqual, value.to_owned()),
        _ => return None,
    };
    Some(FilterCondition {
        field,
        operator,
        value: text,
        number: false,
        items: Vec::new(),
    })
}

fn conditions_of(columns: &[Column]) -> (Vec<FilterCondition>, bool) {
    let mut found = Vec::new();
    let mut any = false;
    for column in columns {
        if let Some((top, percent, value)) = &column.top {
            let operator = match (top, percent) {
                (true, false) => FilterOperator::TopValues,
                (true, true) => FilterOperator::TopPercent,
                (false, false) => FilterOperator::BottomValues,
                (false, true) => FilterOperator::BottomPercent,
            };
            found.push(FilterCondition {
                field: column.field,
                operator,
                value: value.clone(),
                number: true,
                items: Vec::new(),
            });
        } else if !column.custom.is_empty() {
            let made: Vec<FilterCondition> = column
                .custom
                .iter()
                .filter_map(|(operator, value)| custom_condition(column.field, operator, value))
                .collect();
            any |= made.len() > 1 && !column.and;
            found.extend(made);
        } else if let Some(first) = column.values.first() {
            found.push(FilterCondition {
                field: column.field,
                operator: FilterOperator::Equal,
                value: first.clone(),
                number: false,
                items: if column.values.len() > 1 {
                    column.values.clone()
                } else {
                    Vec::new()
                },
            });
        } else if column.blank {
            any = true;
            found.push(FilterCondition {
                field: column.field,
                operator: FilterOperator::Empty,
                // The office keeps 66, whatever the filter, as the value of a condition on blanks.
                value: "66".to_owned(),
                number: true,
                items: Vec::new(),
            });
        }
    }
    (found, any)
}

/// Gives `sheet` the automatic filter of the `<autoFilter>` child of the worksheet that `tail`
/// holds, which is the part after its `<sheetData>`.
pub(crate) fn read(tail: &[u8], sheet: &mut SheetBuilder<'_>, part: &str) -> Result<(), Error> {
    let mut reader = Reader::from_reader(tail);
    reader.config_mut().check_end_names = false;
    reader.config_mut().allow_unmatched_ends = true;
    let mut depth = 0_usize;
    let mut reference: Option<String> = None;
    let mut columns: Vec<Column> = Vec::new();
    loop {
        let event = reader
            .read_event()
            .map_err(|source| Error::xml(part, source))?;
        match &event {
            Event::Start(element) | Event::Empty(element) => {
                let name = element.local_name();
                let name = name.as_ref();
                if depth == 0 && name == "autoFilter" {
                    reference = attribute(element, "ref", part)?;
                } else if reference.is_some() && depth <= 3 {
                    match name {
                        "filterColumn" => columns.push(column_of(element, part)?),
                        "filters" => {
                            if let Some(column) = columns.last_mut() {
                                column.blank = attribute(element, "blank", part)?
                                    .is_some_and(|text| lexical::workbook_flag(&text));
                            }
                        }
                        "filter" => {
                            if let (Some(column), Some(value)) =
                                (columns.last_mut(), attribute(element, "val", part)?)
                            {
                                column.values.push(value);
                            }
                        }
                        "customFilters" => {
                            if let Some(column) = columns.last_mut() {
                                column.and = attribute(element, "and", part)?
                                    .is_some_and(|text| lexical::workbook_flag(&text));
                            }
                        }
                        "customFilter" => {
                            if let Some(column) = columns.last_mut() {
                                let operator = attribute(element, "operator", part)?
                                    .unwrap_or_else(|| "equal".to_owned());
                                let value = attribute(element, "val", part)?.unwrap_or_default();
                                column.custom.push((operator, value));
                            }
                        }
                        "top10" => {
                            if let Some(column) = columns.last_mut() {
                                let flag = |text: Option<String>, default: bool| {
                                    text.map_or(default, |text| lexical::workbook_flag(&text))
                                };
                                column.top = Some((
                                    flag(attribute(element, "top", part)?, true),
                                    flag(attribute(element, "percent", part)?, false),
                                    attribute(element, "val", part)?.unwrap_or_default(),
                                ));
                            }
                        }
                        _ => {}
                    }
                }
                if matches!(event, Event::Start(_)) {
                    depth += 1;
                }
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 0 && reference.is_some() {
                    break;
                }
            }
            Event::Eof => break,
            _ => {}
        }
        if matches!(event, Event::Empty(_)) && depth == 0 && reference.is_some() {
            break;
        }
    }
    let Some(area) = reference.as_deref().and_then(lexical::area) else {
        return Ok(());
    };
    let (first, last) = area.corners(MAX_ROWS, MAX_COLS);
    let (conditions, any) = conditions_of(&columns);
    let hidden_buttons = columns
        .iter()
        .filter(|column| column.hidden)
        .map(|column| column.field)
        .collect();
    sheet.set_autofilter(AutoFilter {
        first,
        last,
        buttons: true,
        any,
        conditions,
        hidden_buttons,
    });
    Ok(())
}

/// The `<autoFilter>` element of `filter`, as the office writes it: a condition that is one equality
/// is a list of values, the others are custom filters, and the greatest and least values are
/// `top10`.
pub(crate) fn render(filter: &AutoFilter) -> String {
    use std::fmt::Write as _;
    let cell = |pos: CellPos| format!("{}{}", lexical::column_letters(pos.col), pos.row + 1);
    let mut out = format!(
        r#"<autoFilter ref="{}:{}">"#,
        cell(filter.first),
        cell(filter.last)
    );
    // Without buttons, the office hides the one of each column.
    let hidden: BTreeSet<u32> = if filter.buttons {
        filter.hidden_buttons.iter().copied().collect()
    } else {
        (0..=filter.last.col.saturating_sub(filter.first.col)).collect()
    };
    let mut fields = hidden.clone();
    fields.extend(filter.conditions.iter().map(|condition| condition.field));
    let escape = |text: &str| {
        text.replace('&', "&amp;")
            .replace('"', "&quot;")
            .replace('<', "&lt;")
    };
    for field in fields {
        let here: Vec<&FilterCondition> = filter
            .conditions
            .iter()
            .filter(|condition| condition.field == field)
            .collect();
        let button = if hidden.contains(&field) {
            r#" hiddenButton="1""#
        } else {
            ""
        };
        let _ = write!(out, r#"<filterColumn colId="{field}"{button}>"#);
        match here.as_slice() {
            [] => {}
            [only] if only.operator == FilterOperator::Equal => {
                out.push_str("<filters>");
                if only.items.is_empty() {
                    let _ = write!(out, r#"<filter val="{}"/>"#, escape(&only.value));
                }
                for item in &only.items {
                    let _ = write!(out, r#"<filter val="{}"/>"#, escape(item));
                }
                out.push_str("</filters>");
            }
            [only] if only.operator == FilterOperator::Empty => {
                out.push_str(r#"<filters blank="1"/>"#);
            }
            [only]
                if matches!(
                    only.operator,
                    FilterOperator::TopValues
                        | FilterOperator::TopPercent
                        | FilterOperator::BottomValues
                        | FilterOperator::BottomPercent
                ) =>
            {
                let top = matches!(
                    only.operator,
                    FilterOperator::TopValues | FilterOperator::TopPercent
                );
                let percent = matches!(
                    only.operator,
                    FilterOperator::TopPercent | FilterOperator::BottomPercent
                );
                let _ = write!(
                    out,
                    r#"<top10 top="{top}" percent="{percent}" val="{}"/>"#,
                    escape(&only.value)
                );
            }
            _ => {
                let _ = write!(out, r#"<customFilters and="{}">"#, !filter.any);
                for condition in here {
                    let (operator, value) = custom_operator(condition);
                    let _ = write!(
                        out,
                        r#"<customFilter operator="{operator}" val="{}"/>"#,
                        escape(&value)
                    );
                }
                out.push_str("</customFilters>");
            }
        }
        out.push_str("</filterColumn>");
    }
    out.push_str("</autoFilter>");
    out
}

fn custom_operator(condition: &FilterCondition) -> (&'static str, String) {
    let value = &condition.value;
    match condition.operator {
        FilterOperator::NotEqual => ("notEqual", value.clone()),
        FilterOperator::Less => ("lessThan", value.clone()),
        FilterOperator::LessEqual => ("lessThanOrEqual", value.clone()),
        FilterOperator::Greater => ("greaterThan", value.clone()),
        FilterOperator::GreaterEqual => ("greaterThanOrEqual", value.clone()),
        FilterOperator::BeginsWith => ("equal", format!("{value}*")),
        FilterOperator::EndsWith => ("equal", format!("*{value}")),
        FilterOperator::Contains => ("equal", format!("*{value}*")),
        FilterOperator::DoesNotBeginWith => ("notEqual", format!("{value}*")),
        FilterOperator::DoesNotEndWith => ("notEqual", format!("*{value}")),
        FilterOperator::DoesNotContain => ("notEqual", format!("*{value}*")),
        FilterOperator::Empty => ("equal", String::new()),
        FilterOperator::NotEmpty => ("notEqual", String::new()),
        FilterOperator::Equal
        | FilterOperator::TopValues
        | FilterOperator::TopPercent
        | FilterOperator::BottomValues
        | FilterOperator::BottomPercent => ("equal", value.clone()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rows_follow_the_reference_of_the_filter() {
        let rows = |tail: &str| covered_rows(tail.as_bytes(), "p").expect("well formed");
        assert_eq!(
            rows(r#"<autoFilter ref="A3:B10"><filterColumn colId="0"/></autoFilter></worksheet>"#),
            Some((2, 9))
        );
    }

    #[test]
    fn rows_follow_a_reference_with_absolute_marks() {
        let rows = |tail: &str| covered_rows(tail.as_bytes(), "p").expect("well formed");
        assert_eq!(rows(r#"<autoFilter ref="$C$2:$D$4"/>"#), Some((1, 3)));
    }

    #[test]
    fn rows_follow_a_reference_of_one_cell() {
        let rows = |tail: &str| covered_rows(tail.as_bytes(), "p").expect("well formed");
        assert_eq!(rows(r#"<autoFilter ref="B7"/>"#), Some((6, 6)));
    }

    #[test]
    fn a_reference_that_goes_backwards_covers_no_rows() {
        let rows = |tail: &str| covered_rows(tail.as_bytes(), "p").expect("well formed");
        assert_eq!(rows(r#"<autoFilter ref="B7:B3"/>"#), None);
    }

    #[test]
    fn a_reference_that_starts_at_row_zero_covers_no_rows() {
        let rows = |tail: &str| covered_rows(tail.as_bytes(), "p").expect("well formed");
        assert_eq!(rows(r#"<autoFilter ref="B0:B3"/>"#), None);
    }

    #[test]
    fn a_filter_without_a_reference_covers_no_rows() {
        let rows = |tail: &str| covered_rows(tail.as_bytes(), "p").expect("well formed");
        assert_eq!(rows(r"<autoFilter/>"), None);
    }

    #[test]
    fn a_filter_inside_an_extension_covers_no_rows() {
        let rows = |tail: &str| covered_rows(tail.as_bytes(), "p").expect("well formed");
        assert_eq!(
            rows(r#"<extLst><ext><autoFilter ref="A1:A9"/></ext></extLst></worksheet>"#),
            None
        );
    }

    #[test]
    fn a_part_without_a_filter_covers_no_rows() {
        let rows = |tail: &str| covered_rows(tail.as_bytes(), "p").expect("well formed");
        assert_eq!(rows("</worksheet>"), None);
    }
}
