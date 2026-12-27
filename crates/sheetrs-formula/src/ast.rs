//! The tree of a formula, which keeps the spaces between its parts so that it prints as it was
//! written.

use sheetrs_core::AxisRef;

/// A cell of a reference: a column and a row.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Cell {
    /// The column.
    pub col: AxisRef,
    /// The row.
    pub row: AxisRef,
}

/// The cells a reference covers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Area {
    /// One cell.
    Cell(Cell),
    /// The rectangle between two cells.
    Range(Cell, Cell),
    /// Whole columns.
    Columns(AxisRef, AxisRef),
    /// Whole rows.
    Rows(AxisRef, AxisRef),
}

impl Area {
    /// Whether every end stays where it is, whatever cell reads the reference.
    #[must_use]
    pub fn is_absolute(&self) -> bool {
        match *self {
            Self::Cell(cell) => cell.col.absolute && cell.row.absolute,
            Self::Range(first, last) => [first, last]
                .iter()
                .all(|cell| cell.col.absolute && cell.row.absolute),
            Self::Columns(first, last) | Self::Rows(first, last) => first.absolute && last.absolute,
        }
    }
}

/// The sheets a reference names: one, or a run of them (a 3D reference).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Sheets {
    /// The first sheet, or the only one.
    pub first: String,
    /// The last sheet of a run.
    pub last: Option<String>,
    /// Whether the second end of a range named the only sheet again (`S1!A1:S1!B2`), which ODS
    /// writes again.
    pub repeated: bool,
    /// Whether ODS writes the first sheet, or the only one, without `$` (`[Sheet1.A1]`).
    pub first_relative: bool,
    /// Whether ODS writes the last sheet of a run without `$` (`[$'S1'.A1:'S2'.B2]`), as the office
    /// does for a range written after the run (`S1:S2!A1:B2`).
    pub last_relative: bool,
}

/// A reference to cells, with the sheets it names if it names any.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Reference {
    /// The sheets, when the reference names them.
    pub sheets: Option<Sheets>,
    /// The cells.
    pub area: Area,
}

/// A prefix operator.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Unary {
    /// `-`
    Negate,
    /// `+`
    Plus,
}

/// An infix operator.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Binary {
    /// `+`
    Add,
    /// `-`
    Subtract,
    /// `*`
    Multiply,
    /// `/`
    Divide,
    /// `^`
    Power,
    /// `&`
    Concat,
    /// `=`
    Equal,
    /// `<>`
    NotEqual,
    /// `<`
    Less,
    /// `<=`
    LessEqual,
    /// `>`
    Greater,
    /// `>=`
    GreaterEqual,
    /// The space between two references.
    Intersection,
    /// The `,` of a union, inside parentheses.
    Union,
    /// `:` between two parts that are not a plain reference.
    Range,
    /// The separator of arguments between the parts of the expression of a name, outside any
    /// parentheses.
    List,
}

/// A prefix operator of a run of them, with the space between the one before it and it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Sign {
    /// The operator.
    pub operator: Unary,
    /// The space before the operator; empty for the first one, whose space is that of the
    /// expression.
    pub before: String,
}

/// One step of a chain of infix operators: the operator and the operand after it.
#[derive(Debug, Clone, PartialEq)]
pub struct Link {
    /// The operator.
    pub operator: Binary,
    /// The space before the operator.
    pub operator_before: String,
    /// The operand after the operator.
    pub operand: Expr,
}

impl Link {
    /// The same step with `operand` after its operator.
    pub(crate) fn with_operand(&self, operand: Expr) -> Self {
        Self {
            operator: self.operator,
            operator_before: self.operator_before.clone(),
            operand,
        }
    }
}

/// The function a call names.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Function {
    /// A function of `LibreOffice`, by its name there.
    Known(String),
    /// A function that Excel did not know when it saved the workbook, as it wrote it with the
    /// prefix `_xludf.`.
    UserDefined(String),
    /// A function that does not exist, as it was written.
    Unknown(String),
}

/// An argument of a call, with the space before the separator that follows it.
#[derive(Debug, Clone, PartialEq)]
pub struct Argument {
    /// The value; `Kind::Missing` for an argument that was left empty.
    pub value: Expr,
    /// The space before the separator after the argument; empty for the last one.
    pub separator_before: String,
}

/// The kinds of expression.
#[derive(Debug, Clone, PartialEq)]
pub enum Kind {
    /// A number.
    Number(f64),
    /// A text.
    Text(String),
    /// `TRUE` or `FALSE`.
    Boolean(bool),
    /// An error written as a constant, with its text.
    Error(String),
    /// A reference to cells.
    Reference(Reference),
    /// The error of a reference that is not there, with the sheets that were written before the `!`
    /// of `Sheet!#REF!`, which a workbook that has no such sheet reads as a name that is not found.
    ReferenceError(Option<Sheets>),
    /// A structured reference: the name of a table and what it reads of it, brackets included.
    TableReference {
        /// The name as written.
        table: String,
        /// The text from the first `[` to its `]`.
        specifier: String,
    },
    /// A name: a defined name, a parameter, or a name that is not defined.
    Name {
        /// The name as written.
        text: String,
        /// Whether the workbook defines it.
        defined: bool,
    },
    /// A call to a function.
    Call {
        /// The function.
        function: Function,
        /// Whether spaces came between the name and the parenthesis: they are not written back,
        /// and the office counts them as one of the tokens of the formula.
        spaced: bool,
        /// The arguments.
        arguments: Vec<Argument>,
        /// The space before the closing parenthesis.
        close_before: String,
    },
    /// The prefix operators before an operand, the outermost first, and the operand.
    Unary(Vec<Sign>, Box<Expr>),
    /// The percent signs after an operand, each with the space before it.
    Percent(Box<Expr>, Vec<String>),
    /// Infix operators of one precedence, applied from left to right: the first operand and the
    /// steps after it, of which there is at least one.
    Chain {
        /// The first operand.
        first: Box<Expr>,
        /// The operators and the operands after them.
        links: Vec<Link>,
    },
    /// Parentheses around an expression, with the space before the closing one.
    Group(Box<Expr>, String),
    /// A constant array: rows of items, each with the space before the separator that follows it.
    Array(Vec<Vec<(Expr, String)>>, String),
    /// An argument that was left empty.
    Missing,
}

/// An expression and the space before its first part.
#[derive(Debug, Clone, PartialEq)]
pub struct Expr {
    /// The spaces that came before the expression.
    pub before: String,
    /// What the expression is.
    pub kind: Kind,
}

impl Expr {
    /// Whether the expression is a number or an error written as such: an intersection with one is
    /// a text that the office keeps with its space.
    #[must_use]
    pub fn is_number_or_error(&self) -> bool {
        matches!(self.kind, Kind::Number(_) | Kind::Error(_))
    }
}
