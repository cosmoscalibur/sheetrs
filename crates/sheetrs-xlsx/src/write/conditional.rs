//! The `conditionalFormatting` elements of a sheet and the differential styles they name.

use std::fmt::Write as _;

use sheetrs_core::{
    CellPos, ConditionOperator, ConditionalEntry, ConditionalFormat, ConditionalStyle, Rgb,
    Threshold, Workbook,
};

use super::text::push_text;
use crate::Error;
use crate::sheet_rules::{CELL_OPERATORS, PERIODS};

/// The icon sets that a `cfRule` names; the others exist only in the extensions of XLSX.
const ICON_SETS: [&str; 17] = [
    "3Arrows",
    "3ArrowsGray",
    "3Flags",
    "3TrafficLights1",
    "3TrafficLights2",
    "3Signs",
    "3Symbols",
    "3Symbols2",
    "4Arrows",
    "4ArrowsGray",
    "4RedToBlack",
    "4Rating",
    "4TrafficLights",
    "5Arrows",
    "5ArrowsGray",
    "5Rating",
    "5Quarters",
];

/// The rules of a workbook being written: the styles they name by their place, and the priority
/// of the last rule.
pub(crate) struct Rules<'a> {
    pub styles: Vec<&'a ConditionalStyle>,
    priority: u32,
}

impl<'a> Rules<'a> {
    /// Collects the styles that the conditional formats of `workbook` give, each name once.
    pub(crate) fn new(workbook: &'a Workbook) -> Self {
        let mut styles: Vec<&ConditionalStyle> = Vec::new();
        for sheet in workbook.sheets() {
            for entry in sheet
                .conditional_formats()
                .iter()
                .flat_map(|format| &format.entries)
            {
                if let Some(style) = style_of(entry)
                    && !styles.iter().any(|known| known.name == style.name)
                {
                    styles.push(style);
                }
            }
        }
        Self {
            styles,
            priority: 0,
        }
    }

    /// Appends the elements of `formats` to `out`, with the formulas in the grammar of XLSX that
    /// `convert` gives. A rule that a `cfRule` cannot say is left out, and so is a format without
    /// rules.
    pub(crate) fn render(
        &mut self,
        out: &mut String,
        formats: &[ConditionalFormat],
        convert: &dyn Fn(&str) -> Result<String, Error>,
    ) -> Result<(), Error> {
        for format in formats {
            // The cell that the relative references of the formulas are read from.
            let Some(base) = format
                .areas
                .iter()
                .map(|(first, _)| *first)
                .min_by_key(|first| (first.col, first.row))
            else {
                continue;
            };
            let mut rules = String::new();
            for entry in &format.entries {
                self.push_rule(&mut rules, entry, &super::address(base), convert)?;
            }
            if rules.is_empty() {
                continue;
            }
            let areas: Vec<String> = format
                .areas
                .iter()
                .map(|&(first, last)| range(first, last))
                .collect();
            let _ = write!(
                out,
                r#"<conditionalFormatting sqref="{}">{rules}</conditionalFormatting>"#,
                areas.join(" ")
            );
        }
        Ok(())
    }

    fn push_rule(
        &mut self,
        out: &mut String,
        entry: &ConditionalEntry,
        base: &str,
        convert: &dyn Fn(&str) -> Result<String, Error>,
    ) -> Result<(), Error> {
        let mut attributes = String::new();
        let mut body = String::new();
        let kind = match entry {
            ConditionalEntry::Condition {
                operator,
                first,
                second,
                ..
            } => condition(
                &mut attributes,
                &mut body,
                *operator,
                (&convert(first)?, &convert(second)?),
                base,
            ),
            ConditionalEntry::Date { period, .. } => {
                let Some((word, _)) = PERIODS.iter().find(|(_, known)| known == period) else {
                    return Ok(());
                };
                let _ = write!(attributes, r#" timePeriod="{word}""#);
                "timePeriod"
            }
            ConditionalEntry::ColorScale(stops) => {
                body.push_str("<colorScale>");
                for (threshold, _) in stops {
                    push_threshold(&mut body, threshold, convert)?;
                }
                for (_, color) in stops {
                    // A color that the document does not give is white.
                    push_color(&mut body, color.unwrap_or(Rgb(0x00ff_ffff)));
                }
                body.push_str("</colorScale>");
                "colorScale"
            }
            ConditionalEntry::DataBar { ends, color } => {
                // The lengths that the office gives to a bar of XLSX.
                body.push_str(r#"<dataBar minLength="10" maxLength="90">"#);
                for threshold in ends {
                    push_threshold(&mut body, threshold, convert)?;
                }
                push_color(&mut body, color.unwrap_or(Rgb(0x0000_00ff)));
                body.push_str("</dataBar>");
                "dataBar"
            }
            ConditionalEntry::IconSet {
                set,
                show_value,
                thresholds,
            } => {
                if !ICON_SETS.contains(&set.as_str()) {
                    return Ok(());
                }
                let _ = write!(body, r#"<iconSet iconSet="{set}""#);
                if !show_value {
                    body.push_str(r#" showValue="0""#);
                }
                body.push('>');
                for threshold in thresholds {
                    push_threshold(&mut body, threshold, convert)?;
                }
                body.push_str("</iconSet>");
                "iconSet"
            }
        };
        if let Some(number) = style_of(entry).and_then(|style| {
            self.styles
                .iter()
                .position(|known| known.name == style.name)
        }) {
            let _ = write!(attributes, r#" dxfId="{number}""#);
        }
        self.priority += 1;
        let _ = write!(
            out,
            r#"<cfRule type="{kind}" priority="{}"{attributes}>{body}</cfRule>"#,
            self.priority
        );
        Ok(())
    }
}

fn style_of(entry: &ConditionalEntry) -> Option<&ConditionalStyle> {
    match entry {
        ConditionalEntry::Condition { style, .. } | ConditionalEntry::Date { style, .. } => {
            style.as_ref()
        }
        _ => None,
    }
}

/// The type of the `cfRule` of a condition, whose other attributes and formulas are appended to
/// `attributes` and `body`.
fn condition(
    attributes: &mut String,
    body: &mut String,
    operator: ConditionOperator,
    (first, second): (&str, &str),
    base: &str,
) -> &'static str {
    use ConditionOperator as Op;

    if let Some((word, _)) = CELL_OPERATORS.iter().find(|(_, known)| *known == operator) {
        let _ = write!(attributes, r#" operator="{word}""#);
        // The office compares with 0 when a condition has no formula.
        push_formula(body, if first.is_empty() { "0" } else { first });
        if matches!(operator, Op::Between | Op::NotBetween) {
            push_formula(body, second);
        }
        return "cellIs";
    }
    match operator {
        Op::Duplicate => "duplicateValues",
        Op::Unique => "uniqueValues",
        Op::Error => {
            push_formula(body, &format!("ISERROR({base})"));
            "containsErrors"
        }
        Op::NoError => {
            push_formula(body, &format!("NOT(ISERROR({base}))"));
            "notContainsErrors"
        }
        Op::TopElements | Op::BottomElements | Op::TopPercent | Op::BottomPercent => {
            attributes.push_str(r#" rank=""#);
            push_text(attributes, first);
            attributes.push('"');
            if matches!(operator, Op::BottomElements | Op::BottomPercent) {
                attributes.push_str(r#" bottom="1""#);
            }
            if matches!(operator, Op::TopPercent | Op::BottomPercent) {
                attributes.push_str(r#" percent="1""#);
            }
            "top10"
        }
        Op::AboveAverage | Op::BelowAverage | Op::AboveEqualAverage | Op::BelowEqualAverage => {
            if matches!(operator, Op::BelowAverage | Op::BelowEqualAverage) {
                attributes.push_str(r#" aboveAverage="0""#);
            }
            if matches!(operator, Op::AboveEqualAverage | Op::BelowEqualAverage) {
                attributes.push_str(r#" equalAverage="1""#);
            }
            "aboveAverage"
        }
        Op::BeginsWith | Op::EndsWith | Op::Contains | Op::NotContains => {
            text_condition(attributes, body, operator, first, base)
        }
        _ => {
            push_formula(body, first);
            "expression"
        }
    }
}

/// The rule of a test of the text of a cell, which XLSX says both with the text and with the
/// formula that makes the test.
fn text_condition(
    attributes: &mut String,
    body: &mut String,
    operator: ConditionOperator,
    operand: &str,
    base: &str,
) -> &'static str {
    // The office writes an empty text for an operand that is not a constant.
    let text = operand
        .strip_prefix('"')
        .and_then(|rest| rest.strip_suffix('"'))
        .map_or_else(
            || {
                let number = operand.parse::<f64>().is_ok();
                if number { operand } else { "" }.to_owned()
            },
            |inner| inner.replace("\"\"", "\""),
        );
    let quoted = format!("\"{}\"", text.replace('"', "\"\""));
    let (kind, name, formula) = match operator {
        ConditionOperator::BeginsWith => (
            "beginsWith",
            "beginsWith",
            format!("LEFT({base},LEN({quoted}))={quoted}"),
        ),
        ConditionOperator::EndsWith => (
            "endsWith",
            "endsWith",
            format!("RIGHT({base},LEN({quoted}))={quoted}"),
        ),
        ConditionOperator::Contains => (
            "containsText",
            "containsText",
            format!("NOT(ISERROR(SEARCH({quoted},{base})))"),
        ),
        _ => (
            "notContainsText",
            "notContains",
            format!("ISERROR(SEARCH({quoted},{base}))"),
        ),
    };
    let _ = write!(attributes, r#" operator="{name}" text=""#);
    push_text(attributes, &text);
    attributes.push('"');
    push_formula(body, &formula);
    kind
}

fn push_formula(out: &mut String, formula: &str) {
    out.push_str("<formula>");
    push_text(out, formula);
    out.push_str("</formula>");
}

fn push_threshold(
    out: &mut String,
    threshold: &Threshold,
    convert: &dyn Fn(&str) -> Result<String, Error>,
) -> Result<(), Error> {
    // The automatic ends of a bar exist only in the extensions of XLSX.
    let kind = match threshold.kind {
        "minimum" | "auto-minimum" => "min",
        "maximum" | "auto-maximum" => "max",
        "number" => "num",
        other => other,
    };
    let value = match threshold.kind {
        "formula" => convert(&threshold.value)?,
        "minimum" | "auto-minimum" | "maximum" | "auto-maximum" => "0".to_owned(),
        _ => threshold.value.clone(),
    };
    let _ = write!(out, r#"<cfvo type="{kind}" val=""#);
    push_text(out, &value);
    out.push('"');
    if threshold.excluded {
        out.push_str(r#" gte="0""#);
    }
    out.push_str("/>");
    Ok(())
}

fn push_color(out: &mut String, color: Rgb) {
    let _ = write!(out, r#"<color rgb="FF{:06X}"/>"#, color.0);
}

fn range(first: CellPos, last: CellPos) -> String {
    if first == last {
        super::address(first)
    } else {
        format!("{}:{}", super::address(first), super::address(last))
    }
}
