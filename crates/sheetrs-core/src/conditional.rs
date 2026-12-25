//! The conditional formats of a sheet: rules that give cells a style when a condition holds.

use std::sync::Arc;

use crate::{CellPos, Rgb};

/// The cell style that a condition gives: its name in the document, and what it changes of the
/// style of the cell. A style that was read from ODS is its name alone, as the styles of the
/// document say the rest.
#[derive(Debug, Default, Clone, PartialEq, Eq, Hash)]
pub struct ConditionalStyle {
    pub name: Arc<str>,
    pub number_format: Option<Arc<str>>,
    pub font_color: Option<Rgb>,
    pub background: Option<Rgb>,
}

/// A value that a color scale, a data bar or an icon set compares with.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct Threshold {
    /// The `calcext:type` of ODS: `minimum`, `maximum`, `number`, `percent`, `percentile` or
    /// `formula`.
    pub kind: &'static str,
    /// The number or the body of the formula, as the document writes it.
    pub value: String,
    /// Whether a value equal to the threshold is below it, for an icon.
    pub excluded: bool,
}

/// What a condition of a conditional format tests: the operators of `ConditionFormatOperator` of
/// `LibreOffice`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ConditionOperator {
    /// The value equals the first formula.
    Equal,
    Less,
    Greater,
    LessEqual,
    GreaterEqual,
    NotEqual,
    /// The value is between the two formulas, both included.
    Between,
    NotBetween,
    /// The value is in another cell of the areas too.
    Duplicate,
    /// The value is in no other cell of the areas.
    Unique,
    /// The value is one of the greatest, as many as the first formula says.
    TopElements,
    BottomElements,
    /// The value is in the greatest part of the values, by the percentage the first formula says.
    TopPercent,
    BottomPercent,
    AboveAverage,
    BelowAverage,
    AboveEqualAverage,
    BelowEqualAverage,
    /// The value is an error.
    Error,
    NoError,
    /// The text starts with the first formula.
    BeginsWith,
    EndsWith,
    Contains,
    NotContains,
    /// The first formula is true for the cell.
    Expression,
}

/// An entry of a conditional format.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum ConditionalEntry {
    /// A condition that gives the cells a style. The formulas are bodies, without `=` or `of:=`,
    /// in the grammar of the formulas of the workbook it was read from, relative to the base cell
    /// of ODS, which the office writes as the first cell of the rectangle that comes first by
    /// column, then by row; the ones the
    /// operator does not use are empty.
    Condition {
        operator: ConditionOperator,
        first: String,
        second: String,
        /// `None` when the condition changes nothing.
        style: Option<ConditionalStyle>,
    },
    /// A scale of colors over the values of the areas: each color, `None` when the document
    /// gives none, at its threshold.
    ColorScale(Vec<(Threshold, Option<Rgb>)>),
    /// A bar in each cell, by its value, between two thresholds.
    DataBar {
        ends: Vec<Threshold>,
        color: Option<Rgb>,
    },
    /// An icon in each cell, by its value.
    IconSet {
        /// The name of the set, such as `3Arrows`.
        set: String,
        show_value: bool,
        thresholds: Vec<Threshold>,
    },
    /// A test of the date of the cell against the date of the calculation.
    Date {
        /// The `calcext:date` of ODS, such as `yesterday` or `this-month`.
        period: &'static str,
        style: Option<ConditionalStyle>,
    },
}

impl ConditionalEntry {
    /// The formulas of the entry: the operands of a condition, or the thresholds of a scale that
    /// are formulas.
    pub fn formulas_mut(&mut self) -> Vec<&mut String> {
        let formula = |threshold: &mut Threshold| threshold.kind == "formula";
        match self {
            Self::Condition { first, second, .. } => vec![first, second],
            Self::ColorScale(stops) => stops
                .iter_mut()
                .map(|(threshold, _)| threshold)
                .filter_map(|threshold| formula(threshold).then_some(&mut threshold.value))
                .collect(),
            Self::DataBar {
                ends: thresholds, ..
            }
            | Self::IconSet { thresholds, .. } => thresholds
                .iter_mut()
                .filter_map(|threshold| formula(threshold).then_some(&mut threshold.value))
                .collect(),
            Self::Date { .. } => Vec::new(),
        }
    }
}

/// A conditional format: its entries, in the order they are tested, over the rectangles of a sheet.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct ConditionalFormat {
    /// The first and last cell of each rectangle; it may be empty when the file names none.
    pub areas: Vec<(CellPos, CellPos)>,
    pub entries: Vec<ConditionalEntry>,
}
