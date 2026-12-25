//! The `<sheetProtection>`, `<mergeCells>` and `<conditionalFormatting>` children of a worksheet
//! part, read into the model; the part carries them as they are for the writer.

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use sheetrs_core::{
    ConditionOperator, ConditionalEntry, ConditionalFormat, ConditionalStyle, MAX_COLS, MAX_ROWS,
    Rgb, SheetBuilder, Threshold,
};

use crate::Error;
use crate::colors::{Palette, parse_color};
use crate::lexical;
use crate::xml::{attribute, element_text};

/// Whether the flag `name` of `element` is on, or `default` when the element does not have it.
fn read_flag(
    element: &BytesStart<'_>,
    name: &str,
    default: bool,
    part: &str,
) -> Result<bool, Error> {
    Ok(attribute(element, name, part)?.map_or(default, |text| lexical::workbook_flag(&text)))
}

/// The `operator` of a rule of type `cellIs`.
pub(crate) const CELL_OPERATORS: [(&str, ConditionOperator); 8] = [
    ("equal", ConditionOperator::Equal),
    ("notEqual", ConditionOperator::NotEqual),
    ("lessThan", ConditionOperator::Less),
    ("lessThanOrEqual", ConditionOperator::LessEqual),
    ("greaterThan", ConditionOperator::Greater),
    ("greaterThanOrEqual", ConditionOperator::GreaterEqual),
    ("between", ConditionOperator::Between),
    ("notBetween", ConditionOperator::NotBetween),
];

/// The `timePeriod` of a rule and its `calcext:date`.
pub(crate) const PERIODS: [(&str, &str); 10] = [
    ("today", "today"),
    ("yesterday", "yesterday"),
    ("tomorrow", "tomorrow"),
    ("last7Days", "last-7-days"),
    ("thisWeek", "this-week"),
    ("lastWeek", "last-week"),
    ("nextWeek", "next-week"),
    ("thisMonth", "this-month"),
    ("lastMonth", "last-month"),
    ("nextMonth", "next-month"),
];

fn parse_cell_operator(name: &str) -> Option<ConditionOperator> {
    let found = CELL_OPERATORS.iter().find(|(word, _)| *word == name);
    found.map(|(_, operator)| *operator)
}

fn parse_period(word: &str) -> Option<&'static str> {
    let found = PERIODS.iter().find(|(known, _)| *known == word);
    found.map(|(_, period)| *period)
}

/// The text of `text` as a formula: between quotes, with its quotes doubled.
fn quote_text(text: &str) -> String {
    format!("\"{}\"", text.replace('"', "\"\""))
}

/// What the styles of a workbook give to its rules.
#[derive(Debug, Default)]
pub(crate) struct Styles {
    pub palette: Palette,
    /// The differential styles that a `dxfId` names by its place.
    pub differential: Vec<ConditionalStyle>,
}

/// The thresholds and colors inside a `cfRule`.
#[derive(Default)]
struct Scale {
    thresholds: Vec<Threshold>,
    colors: Vec<Option<Rgb>>,
    set: Option<String>,
    show_value: Option<bool>,
}

impl Scale {
    /// Records what an element inside the `cfRule` says.
    fn note(&mut self, element: &BytesStart<'_>, styles: &Styles, part: &str) -> Result<(), Error> {
        match element.local_name().as_ref() {
            "cfvo" => self.thresholds.push(parse_threshold(element, part)?),
            "color" => {
                let color = parse_color(element, part);
                self.colors.push(styles.palette.font_color(Some(color)));
            }
            "iconSet" => {
                self.set = attribute(element, "iconSet", part)?;
                self.show_value = Some(read_flag(element, "showValue", true, part)?);
            }
            _ => {}
        }
        Ok(())
    }
}

/// The threshold of a `cfvo`.
fn parse_threshold(element: &BytesStart<'_>, part: &str) -> Result<Threshold, Error> {
    let kind = match attribute(element, "type", part)?.as_deref() {
        Some("min") => "minimum",
        Some("max") => "maximum",
        Some("percent") => "percent",
        Some("percentile") => "percentile",
        Some("formula") => "formula",
        _ => "number",
    };
    let value = attribute(element, "val", part)?
        .filter(|_| !matches!(kind, "minimum" | "maximum"))
        .unwrap_or_else(|| "0".to_owned());
    // What is not a number is a formula, such as the reference to a cell.
    let kind = if value.trim().parse::<f64>().is_ok() {
        kind
    } else {
        "formula"
    };
    Ok(Threshold {
        kind,
        value,
        excluded: !read_flag(element, "gte", true, part)?,
    })
}

/// The entry of a `cfRule` with its formulas and scale, or `None` for a rule that `LibreOffice`
/// does not load.
fn parse_rule(
    rule: &BytesStart<'_>,
    (formulas, scale): (&[String], Scale),
    styles: &Styles,
    part: &str,
) -> Result<Option<ConditionalEntry>, Error> {
    let style = attribute(rule, "dxfId", part)?
        .and_then(|number| number.trim().parse::<usize>().ok())
        .and_then(|number| styles.differential.get(number).cloned());
    let formula = |index: usize| formulas.get(index).cloned().unwrap_or_default();
    let condition = |operator, first| ConditionalEntry::Condition {
        operator,
        first,
        second: String::new(),
        style: style.clone(),
    };
    let text = || -> Result<String, Error> {
        Ok(quote_text(
            &attribute(rule, "text", part)?.unwrap_or_default(),
        ))
    };
    let kind = attribute(rule, "type", part)?.unwrap_or_default();
    Ok(Some(match kind.as_str() {
        "cellIs" => {
            let Some(operator) = attribute(rule, "operator", part)?
                .as_deref()
                .and_then(parse_cell_operator)
            else {
                return Ok(None);
            };
            let second = if matches!(
                operator,
                ConditionOperator::Between | ConditionOperator::NotBetween
            ) {
                formula(1)
            } else {
                String::new()
            };
            ConditionalEntry::Condition {
                operator,
                first: formula(0),
                second,
                style,
            }
        }
        "expression" | "containsBlanks" | "notContainsBlanks" => {
            condition(ConditionOperator::Expression, formula(0))
        }
        "colorScale" => {
            ConditionalEntry::ColorScale(scale.thresholds.into_iter().zip(scale.colors).collect())
        }
        "dataBar" => ConditionalEntry::DataBar {
            ends: scale.thresholds,
            color: scale.colors.first().copied().flatten(),
        },
        "iconSet" => ConditionalEntry::IconSet {
            set: scale.set.unwrap_or_else(|| "3TrafficLights1".to_owned()),
            show_value: scale.show_value.unwrap_or(true),
            thresholds: scale.thresholds,
        },
        "timePeriod" => {
            let Some(period) = attribute(rule, "timePeriod", part)?
                .as_deref()
                .and_then(parse_period)
            else {
                return Ok(None);
            };
            ConditionalEntry::Date { period, style }
        }
        "top10" => {
            let operator = match (
                read_flag(rule, "bottom", false, part)?,
                read_flag(rule, "percent", false, part)?,
            ) {
                (false, false) => ConditionOperator::TopElements,
                (true, false) => ConditionOperator::BottomElements,
                (false, true) => ConditionOperator::TopPercent,
                (true, true) => ConditionOperator::BottomPercent,
            };
            condition(operator, attribute(rule, "rank", part)?.unwrap_or_default())
        }
        "aboveAverage" => {
            let operator = match (
                read_flag(rule, "aboveAverage", true, part)?,
                read_flag(rule, "equalAverage", false, part)?,
            ) {
                (true, false) => ConditionOperator::AboveAverage,
                (false, false) => ConditionOperator::BelowAverage,
                (true, true) => ConditionOperator::AboveEqualAverage,
                (false, true) => ConditionOperator::BelowEqualAverage,
            };
            condition(operator, String::new())
        }
        "duplicateValues" => condition(ConditionOperator::Duplicate, String::new()),
        "uniqueValues" => condition(ConditionOperator::Unique, String::new()),
        "containsErrors" => condition(ConditionOperator::Error, String::new()),
        "notContainsErrors" => condition(ConditionOperator::NoError, String::new()),
        "containsText" => condition(ConditionOperator::Contains, text()?),
        "notContainsText" => condition(ConditionOperator::NotContains, text()?),
        "beginsWith" => condition(ConditionOperator::BeginsWith, text()?),
        "endsWith" => condition(ConditionOperator::EndsWith, text()?),
        _ => return Ok(None),
    }))
}

/// A `conditionalFormatting` being read.
struct Pending {
    format: ConditionalFormat,
    /// The `cfRule` being read and the formulas read so far.
    rule: Option<(BytesStart<'static>, Vec<String>, Scale)>,
}

/// Merges the area that the `mergeCell` element `element` names.
fn add_merge(
    element: &BytesStart<'_>,
    sheet: &mut SheetBuilder<'_>,
    part: &str,
) -> Result<(), Error> {
    if let Some(area) = attribute(element, "ref", part)?
        .as_deref()
        .and_then(lexical::area)
    {
        let (first, last) = area.corners(MAX_ROWS, MAX_COLS);
        sheet.add_merged_area(first, last);
    }
    Ok(())
}

/// Gives `sheet` the protection, the merged areas and the conditional formats of the worksheet
/// that `tail` holds, which is the part after its `<sheetData>`.
pub(crate) fn read(
    tail: &[u8],
    sheet: &mut SheetBuilder<'_>,
    part: &str,
    styles: &Styles,
) -> Result<(), Error> {
    let mut reader = Reader::from_reader(tail);
    reader.config_mut().check_end_names = false;
    reader.config_mut().allow_unmatched_ends = true;
    let mut path: Vec<String> = Vec::new();
    let mut pending: Option<Pending> = None;
    let mut buf = Vec::new();
    loop {
        buf.clear();
        let event = reader
            .read_event_into(&mut buf)
            .map_err(|source| Error::xml(part, source))?;
        let (element, opened) = match event {
            Event::Start(element) => (element, true),
            Event::Empty(element) => (element, false),
            Event::End(_) => {
                match path.pop().as_deref() {
                    Some("cfRule") => {
                        if let Some(pending) = pending.as_mut()
                            && let Some((rule, formulas, scale)) = pending.rule.take()
                            && let Some(entry) =
                                parse_rule(&rule, (&formulas, scale), styles, part)?
                        {
                            pending.format.entries.push(entry);
                        }
                    }
                    Some("conditionalFormatting") => {
                        if let Some(done) = pending.take().map(|pending| pending.format)
                            && !done.entries.is_empty()
                        {
                            sheet.add_conditional_format(done);
                        }
                    }
                    _ => {}
                }
                continue;
            }
            Event::Eof => return Ok(()),
            _ => continue,
        };
        let name = element.local_name().as_ref().to_owned();
        match (path.as_slice(), name.as_str()) {
            ([], "sheetProtection") => {
                sheet.set_protected(read_flag(&element, "sheet", false, part)?);
            }
            ([parent], "mergeCell") if parent == "mergeCells" => {
                add_merge(&element, sheet, part)?;
            }
            ([], "conditionalFormatting") if opened => {
                let sqref = attribute(&element, "sqref", part)?.unwrap_or_default();
                pending = Some(Pending {
                    format: ConditionalFormat {
                        areas: crate::validation::areas_of(&sqref),
                        entries: Vec::new(),
                    },
                    rule: None,
                });
            }
            ([format], "cfRule") if format == "conditionalFormatting" => {
                let rule = element.into_owned();
                if opened {
                    if let Some(pending) = pending.as_mut() {
                        pending.rule = Some((rule, Vec::new(), Scale::default()));
                    }
                } else if let Some(pending) = pending.as_mut()
                    && let Some(entry) = parse_rule(&rule, (&[], Scale::default()), styles, part)?
                {
                    pending.format.entries.push(entry);
                }
            }
            // An empty `formula` is an empty formula, which keeps the place of the next one.
            ([format, rule], "formula")
                if format == "conditionalFormatting" && rule == "cfRule" =>
            {
                let text = if opened {
                    let mut scratch = Vec::new();
                    element_text(&mut reader, &mut scratch, part)?
                } else {
                    String::new()
                };
                if let Some((_, formulas, _)) =
                    pending.as_mut().and_then(|found| found.rule.as_mut())
                {
                    formulas.push(text);
                }
                continue;
            }
            ([format, rule, ..], _) if format == "conditionalFormatting" && rule == "cfRule" => {
                if let Some((_, _, scale)) = pending.as_mut().and_then(|found| found.rule.as_mut())
                {
                    scale.note(&element, styles, part)?;
                }
            }
            _ => {}
        }
        if opened {
            path.push(name);
        }
    }
}
