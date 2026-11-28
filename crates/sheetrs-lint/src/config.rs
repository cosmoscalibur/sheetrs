//! The parameters of the rules.

/// The parameters that the rules read, with the values that they have when nothing sets them.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Config {
    /// The largest number of sheets that `CPX501` accepts.
    pub max_sheets: usize,
    /// The parts of a sheet name that `DATA701` takes as not descriptive, in lower case.
    pub avoid_sheet_names: Vec<String>,
}

impl Default for Config {
    fn default() -> Self {
        Self {
            max_sheets: 50,
            avoid_sheet_names: vec!["sheet".to_owned(), "copy".to_owned()],
        }
    }
}
