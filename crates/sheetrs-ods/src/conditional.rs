//! The `calcext:conditional-formats` of a table, as `LibreOffice` writes them.

use std::io::BufRead;

use sheetrs_core::{CellPos, ConditionOperator, ConditionalEntry, ConditionalFormat, SheetBuilder};

use crate::Error;
use crate::filter::end_of;
use crate::tokens::{Tag, Token, Tokens};
use crate::validation::{arguments, split_arguments, split_top};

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
    };
    if let Some((_, operator)) = WORDS.iter().find(|(word, _)| *word == value) {
        return Some(condition(*operator, "", ""));
    }
    for (name, operator) in [
        ("between", ConditionOperator::Between),
        ("not-between", ConditionOperator::NotBetween),
    ] {
        if let Some(inside) = arguments(value, name) {
            let limits = split_arguments(inside);
            if let [first, second] = limits.as_slice() {
                return Some(condition(operator, first, second));
            }
            return None;
        }
    }
    for (name, operator) in CALLS {
        if let Some(inside) = arguments(value, name) {
            return Some(condition(operator, inside, ""));
        }
    }
    SIGNS.iter().find_map(|(sign, operator)| {
        value
            .strip_prefix(sign)
            .map(|first| condition(*operator, first, ""))
    })
}

/// Reads the `calcext:conditional-formats` just opened, up to its end, into `sheet`.
pub(crate) fn read<R: BufRead>(
    tokens: &mut Tokens<R>,
    sheet: &mut SheetBuilder<'_>,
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
            Token::Start(tag @ (Tag::ColorScale | Tag::DataBar | Tag::IconSet), _) => {
                tokens.skip()?;
                push(&mut format, parse_kind(tag));
            }
            Token::Empty(tag @ (Tag::ColorScale | Tag::DataBar | Tag::IconSet), _) => {
                push(&mut format, parse_kind(tag));
            }
            Token::Start(Tag::DateIs, _) => {
                tokens.skip()?;
                push(&mut format, Some(ConditionalEntry::Date));
            }
            Token::Empty(Tag::DateIs, _) => push(&mut format, Some(ConditionalEntry::Date)),
            Token::Start(Tag::Condition, attrs) => {
                tokens.skip()?;
                push(
                    &mut format,
                    Some(parse_condition(
                        attrs.format_value.as_deref().unwrap_or_default(),
                    )),
                );
            }
            Token::Empty(Tag::Condition, attrs) => {
                push(
                    &mut format,
                    Some(parse_condition(
                        attrs.format_value.as_deref().unwrap_or_default(),
                    )),
                );
            }
            Token::Start(..) => tokens.skip()?,
            Token::End(Tag::ConditionalFormats) | Token::Eof => return Ok(()),
            _ => {}
        }
    }
}

fn parse_kind(tag: Tag) -> Option<ConditionalEntry> {
    match tag {
        Tag::ColorScale => Some(ConditionalEntry::ColorScale),
        Tag::DataBar => Some(ConditionalEntry::DataBar),
        Tag::IconSet => Some(ConditionalEntry::IconSet),
        _ => None,
    }
}

fn push(format: &mut Option<ConditionalFormat>, entry: Option<ConditionalEntry>) {
    if let (Some(format), Some(entry)) = (format.as_mut(), entry) {
        format.entries.push(entry);
    }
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
                },
                "{value}"
            );
        }
    }

    #[test]
    fn an_unknown_condition_is_an_equality_without_operands() {
        assert_eq!(
            parse_condition("something(1)"),
            ConditionalEntry::Condition {
                operator: ConditionOperator::Equal,
                first: String::new(),
                second: String::new(),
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
