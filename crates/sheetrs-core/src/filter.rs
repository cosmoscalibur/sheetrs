//! The automatic filter of a sheet: the range it covers and the conditions that decide which rows
//! it shows, as `LibreOffice` keeps them (the query of its database range).

use crate::CellPos;

/// How a condition of a filter compares a cell with its value.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum FilterOperator {
    /// Equal to the value.
    Equal,
    /// Different from the value.
    NotEqual,
    /// Less than the value.
    Less,
    /// Greater than the value.
    Greater,
    /// Less than or equal to the value.
    LessEqual,
    /// Greater than or equal to the value.
    GreaterEqual,
    /// Text that starts with the value.
    BeginsWith,
    /// Text that ends with the value.
    EndsWith,
    /// Text that holds the value.
    Contains,
    /// Text that does not hold the value.
    DoesNotContain,
    /// Text that does not start with the value.
    DoesNotBeginWith,
    /// Text that does not end with the value.
    DoesNotEndWith,
    /// An empty cell.
    Empty,
    /// A cell that is not empty.
    NotEmpty,
    /// The greatest values, as many as the value says.
    TopValues,
    /// The greatest values that make the percentage the value says.
    TopPercent,
    /// The least values, as many as the value says.
    BottomValues,
    /// The least values that make the percentage the value says.
    BottomPercent,
}

/// A condition on the cells of one column of the filter.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct FilterCondition {
    /// The column, counted from the first of the range of the filter.
    pub field: u32,
    /// The comparison.
    pub operator: FilterOperator,
    /// What the cells are compared with.
    pub value: String,
    /// Whether the value is a number (the conditions of the greatest and the least values are).
    pub number: bool,
    /// The other values that a cell can be equal to, for a condition on a list of values; the
    /// value of the condition is the first of them.
    pub items: Vec<String>,
}

/// The automatic filter of a sheet.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct AutoFilter {
    /// The first cell of the range that the filter covers, its row of headers included.
    pub first: CellPos,
    /// The last cell of the range.
    pub last: CellPos,
    /// Whether the buttons of the filter are shown.
    pub buttons: bool,
    /// Whether a row has to meet one of the conditions instead of all of them.
    pub any: bool,
    /// The conditions, in order.
    pub conditions: Vec<FilterCondition>,
    /// The columns, counted as [`FilterCondition::field`], whose button is hidden while the
    /// filter shows them. Only XLSX says this.
    pub hidden_buttons: Vec<u32>,
}
