//! The parameters of the rules.

use sheetrs_calc::Clock;
use sheetrs_core::is_same_name;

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
    /// The largest number of sheets that `sheetrs/many-sheets` accepts.
    pub max_sheets: usize,
    /// The parts of a sheet name that `sheetrs/non-descriptive-sheet-name` takes as not descriptive, in lower case.
    pub avoid_sheet_names: Vec<String>,
    /// The deepest nesting of `IF` that `sheetrs/nested-if` accepts.
    pub max_if_nesting: usize,
    /// The chain of nested calls from which `perfectxl/many-nested-functions` reports a weakness, and from which a risk.
    pub nested_calls: Steps,
    /// The number of distinct functions and operators from which `perfectxl/many-operations` reports a weakness, and from which a risk.
    pub operations: Steps,
    /// The number of references from which `perfectxl/many-references` reports a weakness, and from which a risk.
    pub references: Steps,
    /// The length, in characters, from which `perfectxl/long-formula` reports a weakness.
    pub formula_length: usize,
    /// The longest text, in characters, that `sheetrs/long-text` accepts in a cell.
    pub max_text_length: usize,
    /// The words (in lower case, without accents) that make a header name a column of identity numbers for `sheetrs/personal-data`.
    pub pii_identity_headers: Vec<String>,
    /// The words (in lower case, without accents) that make a header name a column of personal data for `sheetrs/personal-data`.
    pub pii_personal_headers: Vec<String>,
    /// The clock that gives the moment of the check to the rules that compare with it
    /// (`perfectxl/old-spreadsheet`). A [`Clock::Fixed`] serial is in the 1900 date system, which the file properties use.
    /// A rule that compares with the moment reports nothing when [`Clock::serial`] cannot read the clock (a target
    /// with no system clock, for one); a caller that needs the failure resolves the clock first and sets a
    /// [`Clock::Fixed`], as `sheetrs lint` does.
    pub now: Clock,
    /// The most fixes that `excelint/inconsistent-reference` reports for a sheet; the paper bounds the cells that a reader
    /// is asked to inspect and a sheet of a million cells is still too many to read.
    pub excelint_most_fixes: usize,
    /// The share of the cells of a block of a sheet that `excelint/inconsistent-reference` may point at, from 0 to 1.
    pub excelint_share: f64,
    /// The number of distinct sheets from which `sheetrs/many-sheets-read` reports a formula.
    pub max_sheet_refs: usize,
    /// The parameters of the sheets that have their own, by name. The rules about a sheet read them through
    /// [`Config::of`].
    pub sheets: Vec<(String, Config)>,
}

impl Config {
    /// The parameters of the sheet called `sheet`, found without regard to case: its own, or these.
    #[must_use]
    pub fn of(&self, sheet: &str) -> &Self {
        self.sheets
            .iter()
            .find(|(name, _)| is_same_name(name, sheet))
            .map_or(self, |(_, own)| own)
    }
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
            max_text_length: 255,
            pii_identity_headers: [
                "cedula",
                "documento",
                "nit",
                "dni",
                "ssn",
                "pasaporte",
                "passport",
                "rfc",
                "curp",
            ]
            .map(str::to_owned)
            .to_vec(),
            pii_personal_headers: [
                "nombre",
                "apellido",
                "direccion",
                "correo",
                "email",
                "telefono",
                "celular",
                "nacimiento",
                "salario",
            ]
            .map(str::to_owned)
            .to_vec(),
            now: Clock::Local,
            excelint_most_fixes: 50,
            excelint_share: 0.05,
            max_sheet_refs: 3,
            sheets: Vec::new(),
        }
    }
}
