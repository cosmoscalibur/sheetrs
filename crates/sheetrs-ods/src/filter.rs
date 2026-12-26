//! The `table:database-range` elements: the one that `LibreOffice` makes for the automatic filter of
//! a sheet, with the conditions of its `table:filter`, and the named ones, which are tables.

use std::io::BufRead;

use sheetrs_core::{
    AutoFilter, CellPos, CellRef, FilterCondition, FilterOperator, Table, ValueRef, Workbook,
};

use crate::Error;
use crate::tokens::{Attrs, Tag, Token, Tokens};

/// The start of the names that the office gives the database ranges that have none of their own.
const UNNAMED: &str = "__Anonymous";

/// The name that the office gives the database range of the filter of the sheet that is the `n`th.
const ANONYMOUS: &str = "__Anonymous_Sheet_DB__";

const OPERATORS: [(&str, FilterOperator); 18] = [
    ("=", FilterOperator::Equal),
    ("!=", FilterOperator::NotEqual),
    ("<", FilterOperator::Less),
    (">", FilterOperator::Greater),
    ("<=", FilterOperator::LessEqual),
    (">=", FilterOperator::GreaterEqual),
    ("begins-with", FilterOperator::BeginsWith),
    ("ends-with", FilterOperator::EndsWith),
    ("contains", FilterOperator::Contains),
    ("does-not-contain", FilterOperator::DoesNotContain),
    ("does-not-begin-with", FilterOperator::DoesNotBeginWith),
    ("does-not-end-with", FilterOperator::DoesNotEndWith),
    ("empty", FilterOperator::Empty),
    ("!empty", FilterOperator::NotEmpty),
    ("top values", FilterOperator::TopValues),
    ("top percent", FilterOperator::TopPercent),
    ("bottom values", FilterOperator::BottomValues),
    ("bottom percent", FilterOperator::BottomPercent),
];

fn operator_of(text: &str) -> Option<FilterOperator> {
    OPERATORS
        .iter()
        .find(|(name, _)| *name == text)
        .map(|(_, operator)| *operator)
}

fn operator_name(operator: FilterOperator) -> &'static str {
    OPERATORS
        .iter()
        .find(|(_, other)| *other == operator)
        .map_or("=", |(name, _)| name)
}

/// The sheet name and the cell of one end of an address such as `'S1'.A1`.
pub(crate) fn end_of(text: &str) -> Option<(String, CellPos)> {
    let (sheet, cell) = text.rsplit_once('.')?;
    let sheet = sheet.trim_start_matches('$');
    let sheet = match sheet
        .strip_prefix('\'')
        .and_then(|rest| rest.strip_suffix('\''))
    {
        Some(inner) => inner.replace("''", "'"),
        None => sheet.to_owned(),
    };
    let cell = CellRef::from_a1(&cell.replace('$', "")).ok()?;
    Some((
        sheet,
        CellPos {
            row: cell.row.index,
            col: cell.col.index,
        },
    ))
}

/// Reads the `table:database-range` just opened, up to its end, and gives its filter to the sheet
/// it covers, or the table that it names.
pub(crate) fn read<R: BufRead>(
    tokens: &mut Tokens<R>,
    attrs: &Attrs,
    empty: bool,
    workbook: &mut Workbook,
) -> Result<(), Error> {
    let mut conditions: Vec<FilterCondition> = Vec::new();
    let mut any = false;
    if !empty {
        loop {
            match tokens.next()? {
                Token::Start(Tag::FilterOr, _) => any = true,
                Token::Start(Tag::FilterCondition, condition) => {
                    let mut items = Vec::new();
                    loop {
                        match tokens.next()? {
                            Token::Empty(Tag::FilterSetItem, item) => {
                                items.extend(item.filter_value);
                            }
                            Token::Start(..) => tokens.skip()?,
                            Token::End(_) | Token::Eof => break,
                            _ => {}
                        }
                    }
                    push(&mut conditions, &condition, items);
                }
                Token::Empty(Tag::FilterCondition, condition) => {
                    push(&mut conditions, &condition, Vec::new());
                }
                Token::End(Tag::DatabaseRange) | Token::Eof => break,
                Token::Start(Tag::Other | Tag::FilterAnd, _) => {}
                Token::Start(..) => tokens.skip()?,
                _ => {}
            }
        }
    }
    let Some(address) = attrs.target_range.as_deref() else {
        return Ok(());
    };
    let Some((first, last)) = address.split_once(':') else {
        return Ok(());
    };
    let (Some((sheet, first)), Some((_, last))) = (end_of(first), end_of(last)) else {
        return Ok(());
    };
    let Some(index) = workbook.sheets().position(|view| view.name() == sheet) else {
        return Ok(());
    };
    let name = attrs.name.as_deref().unwrap_or_default();
    // A named range is a table; the filter of a sheet has the name that the office makes.
    if !name.starts_with(ANONYMOUS) {
        if !name.is_empty() && !name.starts_with(UNNAMED) {
            let header = attrs.contains_header.as_deref() != Some("false");
            let totals = attrs.contains_footer.as_deref() == Some("true");
            add_table(workbook, index, name, (first, last), (header, totals));
        }
        return Ok(());
    }
    workbook.set_sheet_autofilter(
        index,
        AutoFilter {
            first,
            last,
            buttons: attrs.filter_buttons.as_deref() == Some("true"),
            any,
            conditions,
            hidden_buttons: Vec::new(),
        },
    );
    Ok(())
}

/// Gives the sheet at `index` the table called `name` over `area`, with or without a header and a
/// row of totals. Its columns are called what the cells of its first row hold, with a header or
/// without one, as the office names them.
fn add_table(
    workbook: &mut Workbook,
    index: usize,
    name: &str,
    area: (CellPos, CellPos),
    (header, totals): (bool, bool),
) {
    let Some(view) = workbook.sheets().nth(index) else {
        return;
    };
    let columns = (area.0.col..=area.1.col)
        .map(|col| {
            let pos = CellPos {
                row: area.0.row,
                col,
            };
            match view.get(pos).map(|cell| cell.value) {
                Some(ValueRef::Text(text)) => text.to_owned(),
                Some(ValueRef::Number(number)) => number.to_string(),
                _ => String::new(),
            }
        })
        .collect();
    workbook.add_table(
        index,
        Table {
            name: name.to_owned(),
            area,
            header,
            totals,
            columns,
        },
    );
}

fn push(conditions: &mut Vec<FilterCondition>, attrs: &Attrs, items: Vec<String>) {
    let Some(operator) = attrs.operator.as_deref().and_then(operator_of) else {
        return;
    };
    conditions.push(FilterCondition {
        field: attrs
            .field_number
            .as_deref()
            .and_then(|text| text.trim().parse().ok())
            .unwrap_or(0),
        operator,
        value: attrs.filter_value.clone().unwrap_or_default(),
        number: attrs.data_type.as_deref() == Some("number"),
        items,
    });
}

fn escape(text: &str) -> String {
    let mut out = String::new();
    crate::write::push_attribute(&mut out, text);
    out
}

/// The `table:database-ranges` element of the filters and tables of the sheets of `workbook`, empty
/// when no sheet has either.
pub(crate) fn render(workbook: &Workbook) -> String {
    use std::fmt::Write as _;
    let mut out = String::new();
    for sheet in workbook.sheets() {
        for table in sheet.named_tables() {
            let name = escape(&sheet.name().replace('\'', "''"));
            let cell = |pos: CellPos| format!("{}{}", column_letters(pos.col), pos.row + 1);
            let _ = write!(
                out,
                r#"<table:database-range table:name="{}" table:target-range-address="'{name}'.{}:'{name}'.{}""#,
                escape(&table.name),
                cell(table.area.0),
                cell(table.area.1)
            );
            if !table.header {
                out.push_str(r#" table:contains-header="false""#);
            }
            if table.totals {
                out.push_str(r#" calcext:contains-footer="true""#);
            }
            out.push_str("/>");
        }
    }
    for (index, sheet) in workbook.sheets().enumerate() {
        let Some(filter) = sheet.autofilter() else {
            continue;
        };
        let name = sheet.name().replace('\'', "''");
        let cell = |pos: CellPos| format!("{}{}", column_letters(pos.col), pos.row + 1);
        let _ = write!(
            out,
            r#"<table:database-range table:name="{ANONYMOUS}{index}" table:target-range-address="'{}'.{}:'{}'.{}" table:display-filter-buttons="{}""#,
            escape(&name),
            cell(filter.first),
            escape(&name),
            cell(filter.last),
            filter.buttons
        );
        if filter.conditions.is_empty() {
            out.push_str("/>");
            continue;
        }
        let group = if filter.any {
            "filter-or"
        } else {
            "filter-and"
        };
        let _ = write!(out, "><table:filter><table:{group}>");
        for condition in &filter.conditions {
            out.push_str("<table:filter-condition");
            if condition.number {
                out.push_str(r#" table:data-type="number""#);
            }
            let _ = write!(
                out,
                r#" table:value="{}" table:operator="{}" table:field-number="{}""#,
                escape(&condition.value),
                escape(operator_name(condition.operator)),
                condition.field
            );
            if condition.items.is_empty() {
                out.push_str("/>");
            } else {
                out.push('>');
                for item in &condition.items {
                    let _ = write!(
                        out,
                        r#"<table:filter-set-item table:value="{}"/>"#,
                        escape(item)
                    );
                }
                out.push_str("</table:filter-condition>");
            }
        }
        let _ = write!(
            out,
            "</table:{group}></table:filter></table:database-range>"
        );
    }
    if out.is_empty() {
        out
    } else {
        format!("<table:database-ranges>{out}</table:database-ranges>")
    }
}

pub(crate) fn column_letters(col: u32) -> String {
    let mut number = col + 1;
    let mut letters = Vec::new();
    while number > 0 {
        let rest = u8::try_from((number - 1) % 26).unwrap_or(0);
        letters.push(char::from(b'A' + rest));
        number = (number - 1) / 26;
    }
    letters.iter().rev().collect()
}
