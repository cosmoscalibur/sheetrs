//! The `calcext:conditional-formats` of a table, as `LibreOffice` writes them.

use std::collections::BTreeMap;
use std::fmt::Write as _;
use std::io::BufRead;

use sheetrs_core::{
    CellPos, ConditionOperator, ConditionalEntry, ConditionalFormat, ConditionalStyle, Rgb,
    SheetBuilder, Threshold, Workbook,
};

use sheetrs_formula::ast::Expr;
use sheetrs_formula::{Context, Dialect, parse_as_loaded, print, rewrite_references, shift};

use crate::Error;
use crate::filter::end_of;
use crate::numstyle::{DEFAULT_STYLE, NumberStyles};
use crate::tokens::{Attrs, RuleAttrs, Tag, Token, Tokens};
use crate::validation::{arguments, split_arguments, split_top};

/// The values of `calcext:date`.
pub(crate) const PERIODS: [&str; 13] = [
    "today",
    "yesterday",
    "tomorrow",
    "last-7-days",
    "this-week",
    "last-week",
    "next-week",
    "this-month",
    "last-month",
    "next-month",
    "this-year",
    "last-year",
    "next-year",
];

/// The values of `calcext:type` of a threshold.
const KINDS: [&str; 8] = [
    "minimum",
    "maximum",
    "auto-minimum",
    "auto-maximum",
    "number",
    "percent",
    "percentile",
    "formula",
];

/// The conditions written as a word, without arguments.
const WORDS: [(&str, ConditionOperator); 8] = [
    ("duplicate", ConditionOperator::Duplicate),
    ("unique", ConditionOperator::Unique),
    ("above-average", ConditionOperator::AboveAverage),
    ("below-average", ConditionOperator::BelowAverage),
    ("above-equal-average", ConditionOperator::AboveEqualAverage),
    ("below-equal-average", ConditionOperator::BelowEqualAverage),
    ("is-error", ConditionOperator::Error),
    ("is-no-error", ConditionOperator::NoError),
];

/// The conditions written as a call of one argument.
const CALLS: [(&str, ConditionOperator); 9] = [
    ("formula-is", ConditionOperator::Expression),
    ("top-elements", ConditionOperator::TopElements),
    ("bottom-elements", ConditionOperator::BottomElements),
    ("top-percent", ConditionOperator::TopPercent),
    ("bottom-percent", ConditionOperator::BottomPercent),
    ("begins-with", ConditionOperator::BeginsWith),
    ("ends-with", ConditionOperator::EndsWith),
    ("contains-text", ConditionOperator::Contains),
    ("not-contains-text", ConditionOperator::NotContains),
];

/// The comparisons, written as the sign before the formula; the longer signs come first.
const SIGNS: [(&str, ConditionOperator); 6] = [
    ("<=", ConditionOperator::LessEqual),
    (">=", ConditionOperator::GreaterEqual),
    ("!=", ConditionOperator::NotEqual),
    ("<", ConditionOperator::Less),
    (">", ConditionOperator::Greater),
    ("=", ConditionOperator::Equal),
];

/// The rectangles of a list of addresses separated by spaces (`'S1'.A1:'S1'.A5 'S1'.C1`).
fn parse_areas(text: &str) -> Vec<(CellPos, CellPos)> {
    split_top(text, |rest| rest.starts_with(' ').then_some(1))
        .iter()
        .filter_map(|range| {
            let ends = split_top(range, |rest| rest.starts_with(':').then_some(1));
            let first = end_of(ends.first()?)?.1;
            let last = ends
                .get(1)
                .map_or(Some(first), |end| Some(end_of(end)?.1))?;
            Some((first, last))
        })
        .collect()
}

/// The condition that the `calcext:value` `value` says. A value that is not one of the forms that
/// `LibreOffice` writes is, as the office loads it, an equality with no formula.
fn parse_condition(value: &str) -> ConditionalEntry {
    parse_known_condition(value).unwrap_or(ConditionalEntry::Condition {
        operator: ConditionOperator::Equal,
        first: String::new(),
        second: String::new(),
        style: None,
    })
}

/// The condition that the `style:condition` of a `style:map` says (`cell-content()>1`,
/// `cell-content-is-between(1,3)`, `cell-content-is-not-between(1,3)`, `is-true-formula([.A1]>2)`),
/// read as the same condition in the form of `calcext:value`.
pub(crate) fn parse_map_condition(condition: &str) -> ConditionalEntry {
    let value = [
        ("cell-content()", ""),
        ("cell-content-is-between", "between"),
        ("cell-content-is-not-between", "not-between"),
        ("is-true-formula", "formula-is"),
    ]
    .iter()
    .find_map(|(prefix, word)| {
        condition
            .strip_prefix(prefix)
            .filter(|rest| word.is_empty() || rest.starts_with('('))
            .map(|rest| format!("{word}{rest}"))
    })
    .unwrap_or_default();
    parse_condition(&value)
}

/// The condition that the `calcext:value` `value` says, when it is one of the forms that
/// `LibreOffice` writes.
fn parse_known_condition(value: &str) -> Option<ConditionalEntry> {
    let condition = |operator, first: &str, second: &str| ConditionalEntry::Condition {
        operator,
        first: first.to_owned(),
        second: second.to_owned(),
        style: None,
    };
    if let Some((_, operator)) = WORDS.iter().find(|(word, _)| *word == value) {
        return Some(condition(*operator, "", ""));
    }
    // A call with a string that does not end is, as the office loads it, a call of zeros.
    let unterminated = has_unterminated_string(value);
    for (name, operator) in [
        ("between", ConditionOperator::Between),
        ("not-between", ConditionOperator::NotBetween),
    ] {
        if let Some(inside) = arguments(value, name) {
            if unterminated {
                return Some(condition(operator, "0", "0"));
            }
            let limits = split_arguments(inside);
            if let [first, second] = limits.as_slice() {
                return Some(condition(operator, first, second));
            }
            return None;
        }
    }
    for (name, operator) in CALLS {
        if let Some(inside) = arguments(value, name) {
            let inside = if unterminated { "0" } else { inside };
            return Some(condition(operator, inside, ""));
        }
    }
    SIGNS.iter().find_map(|(sign, operator)| {
        value
            .strip_prefix(sign)
            .map(|first| condition(*operator, first, ""))
    })
}

/// Whether a string of the formulas of `text` has no closing quote. The quotes of the names of
/// sheets, between apostrophes, are of no string.
fn has_unterminated_string(text: &str) -> bool {
    let mut open = None;
    for character in text.chars() {
        match open {
            Some(quote) if quote == character => open = None,
            None if matches!(character, '"' | '\'') => open = Some(character),
            _ => {}
        }
    }
    open == Some('"')
}

/// The cell that the relative references of the conditions of a format over `areas` are written
/// from: the first cell of the rectangle that comes first by column, then by row.
fn origin(areas: &[(CellPos, CellPos)]) -> Option<CellPos> {
    areas
        .iter()
        .map(|(first, _)| *first)
        .min_by_key(|first| (first.col, first.row))
}

/// Writes the formulas of the condition `entry`, which are written from `base`, from the origin of
/// `areas`: their relative references are as far from the one as from the other, as the office
/// has them once the cells of the sheet move.
pub(crate) fn anchor(
    entry: &mut ConditionalEntry,
    base: Option<CellPos>,
    areas: &[(CellPos, CellPos)],
) {
    let (Some(base), Some(origin)) = (base, origin(areas)) else {
        return;
    };
    let rows = i64::from(origin.row) - i64::from(base.row);
    let columns = i64::from(origin.col) - i64::from(base.col);
    if rows == 0 && columns == 0 {
        return;
    }
    let context = Context {
        names: &[],
        sheets: None,
    };
    let shifted = |expression: &Expr| shift(expression, rows, columns);
    for formula in entry.formulas_mut() {
        if let Ok(expression) = parse_as_loaded(formula, Dialect::OpenFormula, context) {
            *formula = print(&shifted(&expression), Dialect::OpenFormula);
        } else if let Some(written) =
            rewrite_references(formula, Dialect::OpenFormula, context, &shifted)
        {
            *formula = written;
        }
    }
}

/// Reads the `calcext:conditional-formats` just opened, up to its end, into `sheet`.
pub(crate) fn read<R: BufRead>(
    tokens: &mut Tokens<R>,
    sheet: &mut SheetBuilder<'_>,
    styles: &NumberStyles,
) -> Result<(), Error> {
    let mut format: Option<ConditionalFormat> = None;
    loop {
        match tokens.next()? {
            Token::Start(Tag::ConditionalFormat, attrs) => {
                format = Some(ConditionalFormat {
                    areas: parse_areas(attrs.format_range.as_deref().unwrap_or_default()),
                    entries: Vec::new(),
                });
            }
            // The office keeps a format without entries.
            Token::End(Tag::ConditionalFormat) => {
                if let Some(done) = format.take() {
                    sheet.add_conditional_format(done);
                }
            }
            Token::Start(tag @ (Tag::ColorScale | Tag::DataBar | Tag::IconSet), attrs) => {
                let entry = read_scale(tokens, tag, &attrs)?;
                push(&mut format, entry);
            }
            Token::Empty(tag @ (Tag::ColorScale | Tag::DataBar | Tag::IconSet), attrs) => {
                push(&mut format, parse_kind(tag, &attrs, &[]));
            }
            Token::Start(Tag::DateIs, attrs) => {
                tokens.skip()?;
                push(&mut format, parse_date(&attrs, styles));
            }
            Token::Empty(Tag::DateIs, attrs) => push(&mut format, parse_date(&attrs, styles)),
            Token::Start(Tag::Condition, attrs) => {
                tokens.skip()?;
                push_condition(&mut format, &attrs, styles);
            }
            Token::Empty(Tag::Condition, attrs) => push_condition(&mut format, &attrs, styles),
            Token::Start(..) => tokens.skip()?,
            Token::End(Tag::ConditionalFormats) | Token::Eof => return Ok(()),
            _ => {}
        }
    }
}

/// Adds to `format` the condition of a `calcext:condition`.
fn push_condition(format: &mut Option<ConditionalFormat>, attrs: &Attrs, styles: &NumberStyles) {
    if let Some(format) = format {
        let mut entry = parse_styled(attrs, styles);
        anchor(
            &mut entry,
            attrs
                .base_cell
                .as_deref()
                .and_then(end_of)
                .map(|(_, cell)| cell),
            &format.areas,
        );
        format.entries.push(entry);
    }
}

/// The display name of the style whose name in XML is `name`, where `_xx_` stands for the
/// character of code `xx`.
pub(crate) fn display_name(name: &str) -> String {
    let mut out = String::new();
    let mut rest = name;
    while let Some(start) = rest.find('_') {
        let (before, after) = rest.split_at(start);
        out.push_str(before);
        let decoded = after[1..].split_once('_').and_then(|(code, tail)| {
            Some((char::from_u32(u32::from_str_radix(code, 16).ok()?)?, tail))
        });
        if let Some((character, tail)) = decoded {
            out.push(character);
            rest = tail;
        } else {
            out.push('_');
            rest = &after[1..];
        }
    }
    out.push_str(rest);
    out
}

/// The style named `name`, as the cell styles `styles` describe it; `None` for `Default`, which
/// changes nothing.
pub(crate) fn parse_style(name: Option<&str>, styles: &NumberStyles) -> Option<ConditionalStyle> {
    name.filter(|name| *name != DEFAULT_STYLE)
        .map(|name| styles.conditional_style(name))
}

/// The condition of a `calcext:condition`, with its style.
fn parse_styled(attrs: &Attrs, styles: &NumberStyles) -> ConditionalEntry {
    let mut entry = parse_condition(attrs.format_value.as_deref().unwrap_or_default());
    if let ConditionalEntry::Condition { style, .. } = &mut entry {
        let name = attrs.rule.as_deref().and_then(|rule| rule.style.as_deref());
        *style = parse_style(name, styles);
    }
    entry
}

/// The test of a `calcext:date-is`; `None` for a date that `LibreOffice` does not write.
fn parse_date(attrs: &Attrs, styles: &NumberStyles) -> Option<ConditionalEntry> {
    let word = attrs.rule.as_deref()?.date.as_deref()?;
    let period = PERIODS.iter().find(|period| **period == word)?;
    Some(ConditionalEntry::Date {
        period,
        style: parse_style(
            attrs.rule.as_deref().and_then(|rule| rule.style.as_deref()),
            styles,
        ),
    })
}

/// A color written `#rrggbb`.
fn parse_color(text: Option<&str>) -> Option<Rgb> {
    u32::from_str_radix(text?.strip_prefix('#')?, 16)
        .ok()
        .map(Rgb)
}

/// Reads the color scale, data bar or icon set of the element just opened, up to its end.
fn read_scale<R: BufRead>(
    tokens: &mut Tokens<R>,
    tag: Tag,
    attrs: &Attrs,
) -> Result<Option<ConditionalEntry>, Error> {
    let mut entries = Vec::new();
    loop {
        match tokens.next()? {
            Token::Start(Tag::ScaleEntry, entry) => {
                tokens.skip()?;
                entries.push(entry);
            }
            Token::Empty(Tag::ScaleEntry, entry) => entries.push(entry),
            Token::Start(..) => tokens.skip()?,
            Token::End(_) | Token::Eof => return Ok(parse_kind(tag, attrs, &entries)),
            _ => {}
        }
    }
}

/// The color scale, data bar or icon set whose element has `attrs` and `entries`.
fn parse_kind(tag: Tag, attrs: &Attrs, entries: &[Attrs]) -> Option<ConditionalEntry> {
    let default = RuleAttrs::default();
    let rule = |attrs: &Attrs| attrs.rule.as_deref().unwrap_or(&default).clone();
    let threshold = |entry: &Attrs| {
        let found = rule(entry);
        let kind = KINDS
            .iter()
            .find(|kind| found.entry_type.as_deref() == Some(**kind))
            .copied()
            .unwrap_or("number");
        let mut value = entry.format_value.clone().unwrap_or_default();
        // A formula is written with its `=`, which the model does not keep.
        if kind == "formula" && value.starts_with('=') {
            value.remove(0);
        }
        Threshold {
            kind,
            value,
            excluded: found.greater_equal.as_deref() == Some("false"),
        }
    };
    match tag {
        Tag::ColorScale => Some(ConditionalEntry::ColorScale(
            entries
                .iter()
                .map(|entry| (threshold(entry), parse_color(rule(entry).color.as_deref())))
                .collect(),
        )),
        Tag::DataBar => Some(ConditionalEntry::DataBar {
            ends: entries.iter().map(threshold).collect(),
            color: parse_color(rule(attrs).positive_color.as_deref()),
        }),
        Tag::IconSet => Some(ConditionalEntry::IconSet {
            set: rule(attrs).icon_set.unwrap_or_default(),
            // The office does not load the `calcext:show-value` that it writes.
            show_value: true,
            thresholds: entries.iter().map(threshold).collect(),
        }),
        _ => None,
    }
}

fn push(format: &mut Option<ConditionalFormat>, entry: Option<ConditionalEntry>) {
    if let (Some(format), Some(entry)) = (format.as_mut(), entry) {
        format.entries.push(entry);
    }
}

/// The `calcext:conditional-formats` of each sheet of `workbook`, with the formulas in the grammar
/// of ODS that `convert` gives, and empty for a sheet without formats.
pub(crate) fn written(
    workbook: &Workbook,
    convert: &dyn Fn(&str) -> Result<String, Error>,
) -> Result<Vec<String>, Error> {
    workbook
        .sheets()
        .map(|sheet| {
            let name = sheetrs_formula::sheet_name(sheet.name());
            let mut out = String::new();
            for format in sheet.conditional_formats() {
                write_format(&mut out, format, &name, convert)?;
            }
            if !out.is_empty() {
                out = format!("<calcext:conditional-formats>{out}</calcext:conditional-formats>");
            }
            Ok(out)
        })
        .collect()
}

fn write_format(
    out: &mut String,
    format: &ConditionalFormat,
    sheet: &str,
    convert: &dyn Fn(&str) -> Result<String, Error>,
) -> Result<(), Error> {
    let Some(base) = origin(&format.areas) else {
        return Ok(());
    };
    let cell = |pos: CellPos| {
        format!(
            "{sheet}.{}{}",
            crate::filter::column_letters(pos.col),
            pos.row + 1
        )
    };
    let areas: Vec<String> = format
        .areas
        .iter()
        .map(|(first, last)| format!("{}:{}", cell(*first), cell(*last)))
        .collect();
    out.push_str("<calcext:conditional-format");
    attribute(out, "calcext:target-range-address", &areas.join(" "));
    out.push('>');
    for entry in &format.entries {
        match entry {
            ConditionalEntry::Condition {
                operator,
                first,
                second,
                style,
            } => {
                let value = value_of(*operator, &convert(first)?, &convert(second)?);
                out.push_str("<calcext:condition");
                attribute(out, "calcext:apply-style-name", style_name(style.as_ref()));
                attribute(out, "calcext:value", &value);
                attribute(out, "calcext:base-cell-address", &cell(base));
                out.push_str("/>");
            }
            ConditionalEntry::Date { period, style } => {
                out.push_str("<calcext:date-is");
                attribute(out, "calcext:style", style_name(style.as_ref()));
                attribute(out, "calcext:date", period);
                out.push_str("/>");
            }
            ConditionalEntry::ColorScale(stops) => {
                out.push_str("<calcext:color-scale>");
                for (threshold, color) in stops {
                    write_threshold(
                        out,
                        "calcext:color-scale-entry",
                        threshold,
                        convert,
                        |out| {
                            if let Some(color) = color {
                                attribute(out, "calcext:color", &hex(*color));
                            }
                        },
                    )?;
                }
                out.push_str("</calcext:color-scale>");
            }
            ConditionalEntry::DataBar { ends, color } => {
                // The values that the office gives to a bar of XLSX.
                out.push_str(r##"<calcext:data-bar calcext:min-length="10" calcext:max-length="90" calcext:negative-color="#ff0000" calcext:axis-position="none" calcext:axis-color="#000000""##);
                if let Some(color) = color {
                    attribute(out, "calcext:positive-color", &hex(*color));
                }
                out.push('>');
                for threshold in ends {
                    write_threshold(out, "calcext:formatting-entry", threshold, convert, |_| {})?;
                }
                out.push_str("</calcext:data-bar>");
            }
            ConditionalEntry::IconSet {
                set,
                show_value,
                thresholds,
            } => {
                out.push_str("<calcext:icon-set");
                attribute(out, "calcext:icon-set-type", set);
                out.push('>');
                for (index, threshold) in thresholds.iter().enumerate() {
                    write_threshold(out, "calcext:formatting-entry", threshold, convert, |out| {
                        if index == 0 && !show_value {
                            attribute(out, "calcext:show-value", "false");
                        }
                    })?;
                }
                out.push_str("</calcext:icon-set>");
            }
        }
    }
    out.push_str("</calcext:conditional-format>");
    Ok(())
}

fn write_threshold(
    out: &mut String,
    element: &str,
    threshold: &Threshold,
    convert: &dyn Fn(&str) -> Result<String, Error>,
    more: impl FnOnce(&mut String),
) -> Result<(), Error> {
    let _ = write!(out, "<{element}");
    more(out);
    let value = if threshold.kind == "formula" {
        format!("={}", convert(&threshold.value)?)
    } else {
        threshold.value.clone()
    };
    attribute(out, "calcext:value", &value);
    if threshold.excluded {
        attribute(out, "calcext:greater_equal", "false");
    }
    attribute(out, "calcext:type", threshold.kind);
    out.push_str("/>");
    Ok(())
}

/// The `calcext:value` of a condition, as [`parse_condition`] reads it.
fn value_of(operator: ConditionOperator, first: &str, second: &str) -> String {
    let word = |table: &[(&'static str, ConditionOperator)]| {
        table
            .iter()
            .find(|(_, found)| *found == operator)
            .map(|(word, _)| *word)
    };
    match operator {
        ConditionOperator::Between => format!("between({first},{second})"),
        ConditionOperator::NotBetween => format!("not-between({first},{second})"),
        _ => {
            if let Some(only) = word(&WORDS) {
                only.to_owned()
            } else if let Some(call) = word(&CALLS) {
                // The office writes the string of a test of the text of a cell as it is, with its
                // quotes not doubled.
                let text = first
                    .strip_prefix('"')
                    .and_then(|rest| rest.strip_suffix('"'))
                    // A formula that joins strings starts and ends with a quote too.
                    .filter(|inner| !inner.replace("\"\"", "").contains('"'))
                    .filter(|_| {
                        matches!(
                            operator,
                            ConditionOperator::BeginsWith
                                | ConditionOperator::EndsWith
                                | ConditionOperator::Contains
                                | ConditionOperator::NotContains
                        )
                    });
                match text {
                    Some(text) => format!("{call}(\"{}\")", text.replace("\"\"", "\"")),
                    None => format!("{call}({first})"),
                }
            } else {
                format!("{}{first}", word(&SIGNS).unwrap_or("="))
            }
        }
    }
}

fn style_name(style: Option<&ConditionalStyle>) -> &str {
    style.map_or("Default", |style| &style.name)
}

fn hex(color: Rgb) -> String {
    format!("#{:06x}", color.0)
}

fn attribute(out: &mut String, name: &str, value: &str) {
    let _ = write!(out, r#" {name}=""#);
    crate::write::push_attribute(out, value);
    out.push('"');
}

/// The `style:style` elements of the styles that the conditional formats of `workbook` give, for
/// the `office:styles` of a `styles.xml`.
pub(crate) fn styles(workbook: &Workbook) -> String {
    let mut found = BTreeMap::new();
    for sheet in workbook.sheets() {
        for entry in sheet
            .conditional_formats()
            .iter()
            .flat_map(|format| &format.entries)
        {
            if let ConditionalEntry::Condition {
                style: Some(style), ..
            }
            | ConditionalEntry::Date {
                style: Some(style), ..
            } = entry
            {
                found.entry(&*style.name).or_insert(style);
            }
        }
    }
    let mut out = String::new();
    for (index, (name, style)) in found.into_iter().enumerate() {
        let data = format!("CF{index}");
        let number = style.number_format.as_deref().and_then(|code| {
            let locale = workbook.document_locale();
            crate::numwrite::render(&data, code, &locale)
        });
        if let Some(elements) = &number {
            out.push_str(elements);
        }
        out.push_str("<style:style");
        attribute(&mut out, "style:name", &name.replace('_', "_5f_"));
        attribute(&mut out, "style:display-name", name);
        attribute(&mut out, "style:family", "table-cell");
        attribute(&mut out, "style:parent-style-name", "Default");
        if number.is_some() {
            attribute(&mut out, "style:data-style-name", &data);
        }
        out.push('>');
        if let Some(color) = style.background {
            out.push_str("<style:table-cell-properties");
            attribute(&mut out, "fo:background-color", &hex(color));
            out.push_str("/>");
        }
        if let Some(color) = style.font_color {
            out.push_str("<style:text-properties");
            attribute(&mut out, "fo:color", &hex(color));
            out.push_str("/>");
        }
        out.push_str("</style:style>");
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn conditions_are_read_as_the_office_writes_them() {
        let cases = [
            ("between(1,10)", ConditionOperator::Between, "1", "10"),
            ("not-between(1,2)", ConditionOperator::NotBetween, "1", "2"),
            (
                "formula-is(ISERROR([.A1]))",
                ConditionOperator::Expression,
                "ISERROR([.A1])",
                "",
            ),
            ("=#DIV/0!", ConditionOperator::Equal, "#DIV/0!", ""),
            ("<=1", ConditionOperator::LessEqual, "1", ""),
            ("!=\"a\"", ConditionOperator::NotEqual, "\"a\"", ""),
            (">[.$A$1]", ConditionOperator::Greater, "[.$A$1]", ""),
            ("top-elements(3)", ConditionOperator::TopElements, "3", ""),
            (
                "contains-text(\"ab\")",
                ConditionOperator::Contains,
                "\"ab\"",
                "",
            ),
            ("is-no-error", ConditionOperator::NoError, "", ""),
        ];
        for (value, operator, first, second) in cases {
            assert_eq!(
                parse_condition(value),
                ConditionalEntry::Condition {
                    operator,
                    first: first.to_owned(),
                    second: second.to_owned(),
                    style: None,
                },
                "{value}"
            );
        }
    }

    #[test]
    fn a_call_with_a_string_that_does_not_end_is_read_as_a_call_of_zeros() {
        // Each value is one that the office reads so.
        let cases = [
            ("contains-text(\"a\"b\")", ConditionOperator::Contains, "0"),
            ("begins-with(\"\"\")", ConditionOperator::BeginsWith, "0"),
            ("formula-is(\"a\"b\")", ConditionOperator::Expression, "0"),
            (
                "contains-text(\"a\"b\"c\")",
                ConditionOperator::Contains,
                "\"a\"b\"c\"",
            ),
            (
                "formula-is($'a\"b'.A1)",
                ConditionOperator::Expression,
                "$'a\"b'.A1",
            ),
        ];
        for (value, operator, first) in cases {
            assert_eq!(
                parse_condition(value),
                ConditionalEntry::Condition {
                    operator,
                    first: first.to_owned(),
                    second: String::new(),
                    style: None,
                },
                "{value}"
            );
        }
    }

    #[test]
    fn the_string_of_a_test_of_a_text_is_written_with_its_quotes_not_doubled() {
        assert_eq!(
            value_of(ConditionOperator::Contains, "\"a\"\"b\"", ""),
            "contains-text(\"a\"b\")"
        );
        assert_eq!(
            value_of(ConditionOperator::Contains, "\"a\"&[.A1]&\"b\"", ""),
            "contains-text(\"a\"&[.A1]&\"b\")"
        );
        assert_eq!(
            value_of(ConditionOperator::Equal, "\"a\"\"b\"", ""),
            "=\"a\"\"b\""
        );
    }

    #[test]
    fn an_unknown_condition_is_an_equality_without_operands() {
        assert_eq!(
            parse_condition("something(1)"),
            ConditionalEntry::Condition {
                operator: ConditionOperator::Equal,
                first: String::new(),
                second: String::new(),
                style: None,
            }
        );
    }

    #[test]
    fn areas_with_quoted_sheet_names_are_parsed() {
        let at = |row, col| CellPos { row, col };
        assert_eq!(
            parse_areas("'S 1'.A1:'S 1'.A5 'S 1'.C1"),
            vec![(at(0, 0), at(4, 0)), (at(0, 2), at(0, 2))]
        );
    }

    #[test]
    fn an_empty_text_has_no_areas() {
        assert_eq!(parse_areas(""), []);
    }
}
