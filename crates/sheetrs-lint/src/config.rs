//! The parameters of the rules.

/// The counts from which a rule reports a weakness and from which it reports a risk.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Steps {
    /// The count from which the finding is a weakness.
    pub weakness: usize,
    /// The count from which the finding is a risk.
    pub risk: usize,
}

/// The parameters that the rules read, with the values that they have when nothing sets them.
#[derive(Debug, Clone, PartialEq)]
pub struct Config {
    /// The largest number of sheets that `CPX501` accepts.
    pub max_sheets: usize,
    /// The parts of a sheet name that `DATA701` takes as not descriptive, in lower case.
    pub avoid_sheet_names: Vec<String>,
    /// The deepest nesting of `IF` that `CPX504` accepts.
    pub max_if_nesting: usize,
    /// The chain of nested calls from which `CPX505` reports a weakness, and from which a risk.
    pub nested_calls: Steps,
    /// The number of distinct functions and operators from which `CPX506` reports a weakness, and from which a risk.
    pub operations: Steps,
    /// The number of references from which `CPX508` reports a weakness, and from which a risk.
    pub references: Steps,
    /// The length, in characters, from which `CPX509` reports a weakness.
    pub formula_length: usize,
    /// Whether `CALC203` lets `--` pass, the idiom that turns a text or a boolean into a number.
    pub calc203_allow_double_negative: bool,
    /// The longest text, in characters, that `DATA704` accepts in a cell.
    pub max_text_length: usize,
    /// The values that `CALC201` never reports as hardcoded.
    pub ignore_hardcoded_num_values: Vec<f64>,
    /// Whether `CALC201` ignores every whole number.
    pub ignore_hardcoded_int_values: bool,
    /// Whether `CALC201` ignores the positive powers of ten, fractions included (`10`, `0.1`).
    pub ignore_hardcoded_power_of_ten: bool,
    /// The number of distinct sheets from which `CPX507` reports a formula.
    pub max_sheet_refs: usize,
}

impl Default for Config {
    fn default() -> Self {
        Self {
            max_sheets: 50,
            avoid_sheet_names: vec!["sheet".to_owned(), "copy".to_owned()],
            max_if_nesting: 5,
            nested_calls: Steps {
                weakness: 5,
                risk: 7,
            },
            operations: Steps {
                weakness: 8,
                risk: 10,
            },
            references: Steps {
                weakness: 10,
                risk: 20,
            },
            formula_length: 200,
            calc203_allow_double_negative: false,
            max_text_length: 255,
            ignore_hardcoded_num_values: vec![
                0.0, 0.25, 0.5, 0.75, 1.0, 2.0, 3.0, 4.0, 5.0, 7.0, 12.0, 24.0, 30.0, 31.0, 52.0,
                53.0, 60.0, 365.0, 366.0, 3600.0,
            ],
            ignore_hardcoded_int_values: false,
            ignore_hardcoded_power_of_ten: true,
            max_sheet_refs: 3,
        }
    }
}
