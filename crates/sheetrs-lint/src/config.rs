//! The parameters of the rules.

/// The parameters that the rules read, with the values that they have when nothing sets them.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Config {
    /// The largest number of sheets that `CPX501` accepts.
    pub max_sheets: usize,
    /// The parts of a sheet name that `DATA701` takes as not descriptive, in lower case.
    pub avoid_sheet_names: Vec<String>,
    /// The deepest nesting of `IF` that `CPX504` accepts.
    pub max_if_nesting: usize,
    /// The deepest nesting of parentheses that `CPX505` accepts.
    pub max_formula_nesting: usize,
    /// The most operators in a formula that `CPX506` accepts.
    pub max_operations: usize,
    /// The most references in a formula that `CPX508` accepts.
    pub max_references: usize,
    /// The longest formula, in characters, that `CPX509` accepts.
    pub max_formula_length: usize,
    /// Whether `CALC203` lets `--` pass, the idiom that turns a text or a boolean into a number.
    pub calc203_allow_double_negative: bool,
    /// The longest text, in characters, that `DATA704` accepts in a cell.
    pub max_text_length: usize,
}

impl Default for Config {
    fn default() -> Self {
        Self {
            max_sheets: 50,
            avoid_sheet_names: vec!["sheet".to_owned(), "copy".to_owned()],
            max_if_nesting: 5,
            max_formula_nesting: 5,
            max_operations: 8,
            max_references: 10,
            max_formula_length: 255,
            calc203_allow_double_negative: false,
            max_text_length: 255,
        }
    }
}
