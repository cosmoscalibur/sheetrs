//! The data validation of a sheet: the rule that says which values its cells accept.

use crate::CellPos;

/// What a validation accepts.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ValidationKind {
    /// Any value; the validation only carries an input message.
    Any,
    /// A whole number.
    Whole,
    /// Any number.
    Decimal,
    /// A date.
    Date,
    /// A time.
    Time,
    /// A text whose length meets the condition.
    TextLength,
    /// One of a list of items, literal or from a range.
    List,
    /// A value for which a formula is true.
    Custom,
}

/// How a value is compared with the limits of a validation.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ValidationOperator {
    /// Between the two limits, both included.
    Between,
    /// Outside the two limits.
    NotBetween,
    /// Equal to the first limit.
    Equal,
    /// Different from the first limit.
    NotEqual,
    /// Less than the first limit.
    Less,
    /// Less than or equal to the first limit.
    LessEqual,
    /// Greater than the first limit.
    Greater,
    /// Greater than or equal to the first limit.
    GreaterEqual,
}

/// What the office does with a value that does not meet a validation when a person types it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum AlertStyle {
    /// It refuses the value.
    Stop,
    /// It warns and lets the person keep the value.
    Warning,
    /// It informs and keeps the value.
    Information,
}

/// How the arrow of a list shows its items.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ListDisplay {
    /// There is no arrow.
    Hidden,
    /// The arrow opens the items in the order of the list.
    Unsorted,
    /// The arrow opens the items in ascending order. Only ODS says it; XLSX has no such setting.
    Sorted,
}

/// A data validation and the cells it covers.
///
/// The formulas are bodies, without the `=` or the `of:=`, in the grammar of the formulas of the
/// workbook it was read from. Deleting and inserting lines moves the areas, and the formulas follow the
/// cells and sheets that those operations, a rename and a deletion of a sheet move.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct Validation {
    /// The rectangles it covers, as first and last cell.
    pub areas: Vec<(CellPos, CellPos)>,
    /// The cell that the relative references of the formulas are written from. In a file of XLSX
    /// it is the first cell of the areas by column, then by row; copying and cutting keep it, so
    /// it can be outside the areas.
    pub base: CellPos,
    /// What it accepts.
    pub kind: ValidationKind,
    /// The comparison of a number, date, time or text length with the limits.
    pub operator: ValidationOperator,
    /// The first limit, the range or formula of a list that is not literal, or the formula of a
    /// custom validation; empty when there is none.
    pub first: String,
    /// The second limit of a comparison between two.
    pub second: String,
    /// The items of a literal list, in order; empty for any other validation.
    pub items: Vec<String>,
    /// Whether an empty cell meets the validation.
    pub allow_blank: bool,
    /// How a list shows the arrow that opens it.
    pub show_list: ListDisplay,
    /// The alert for a value that does not meet it.
    pub error: ErrorAlert,
    /// The message shown when a cell is selected.
    pub input: InputMessage,
}

/// The alert that the office gives for a value that does not meet a validation.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct ErrorAlert {
    /// Whether the office shows it.
    pub shown: bool,
    /// What it does.
    pub style: AlertStyle,
    /// Its title.
    pub title: String,
    /// Its text.
    pub message: String,
}

/// The message that the office shows when a cell with a validation is selected.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct InputMessage {
    /// Whether the office shows it.
    pub shown: bool,
    /// Its title.
    pub title: String,
    /// Its text.
    pub message: String,
}

impl Validation {
    /// A validation of `kind` that covers `areas` and has what a file that says nothing else has:
    /// between, no limits, empty cells refused, the arrow of a list shown, no messages.
    #[must_use]
    pub fn new(areas: Vec<(CellPos, CellPos)>, kind: ValidationKind) -> Self {
        let base = areas
            .first()
            .map_or(CellPos { row: 0, col: 0 }, |(first, _)| *first);
        Self {
            base,
            areas,
            kind,
            operator: ValidationOperator::Between,
            first: String::new(),
            second: String::new(),
            items: Vec::new(),
            allow_blank: false,
            show_list: ListDisplay::Unsorted,
            error: ErrorAlert {
                shown: false,
                style: AlertStyle::Stop,
                title: String::new(),
                message: String::new(),
            },
            input: InputMessage {
                shown: false,
                title: String::new(),
                message: String::new(),
            },
        }
    }

    /// Whether the cell at `pos` is covered.
    #[must_use]
    pub fn covers(&self, pos: CellPos) -> bool {
        self.areas.iter().any(|(first, last)| {
            (first.row..=last.row).contains(&pos.row) && (first.col..=last.col).contains(&pos.col)
        })
    }
}
