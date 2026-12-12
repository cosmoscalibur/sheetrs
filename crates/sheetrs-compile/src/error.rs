use thiserror::Error;

/// Why a workbook could not be compiled, or a compiled workbook could not run.
#[derive(Debug, Error)]
pub enum Error {
    /// A reference of the manifest or of an input is not `Sheet!A1` or `Sheet!A1:B2`.
    #[error("{0:?} is not a cell or a range of a sheet")]
    Reference(String),
    /// A reference names a sheet that the workbook does not have.
    #[error("the workbook has no sheet called {0:?}")]
    NoSuchSheet(String),
    /// The manifest is not valid JSON of the format of the manifest.
    #[error("the manifest cannot be read: {0}")]
    Manifest(String),
    /// The manifest is of a version this build does not read.
    #[error("the manifest is of version {0}, which is not read")]
    ManifestVersion(u32),
    /// A moment of `now` is not `local`, `utc`, an offset from UTC, a timestamp or a serial date.
    #[error(
        "{0:?} is not a moment: use local, utc, an offset such as +05:30, a timestamp such as 2026-11-27T14:30:00 or a serial date"
    )]
    Now(String),
    /// Two entries of the manifest answer to the same name or reference.
    #[error("the manifest names {0:?} twice")]
    Duplicate(String),
    /// An input of the manifest is a cell that holds a formula.
    #[error("the input {0} is a cell with a formula")]
    InputIsFormula(String),
    /// A value was given for something that is not an input of the manifest.
    #[error("{0:?} is not an input of the manifest")]
    UnknownInput(String),
    /// A value does not fit the type or the shape of its input.
    #[error("the value of {name:?} is not {expected}")]
    InputValue {
        /// The input.
        name: String,
        /// What it expects.
        expected: String,
    },
    /// The input data is not a JSON object of values.
    #[error("the input data cannot be read: {0}")]
    InputData(String),
    /// A formula of a shared group cannot be written out.
    #[error("a shared formula of the sheet {0:?} cannot be read")]
    SharedFormula(String),
    /// The workbook holds more than the store of cells can address.
    #[error("the workbook does not fit the store: {0}")]
    Limit(#[from] sheetrs_core::LimitError),
    /// A cell could not be edited.
    #[error("a cell could not be edited: {0}")]
    Edit(#[from] sheetrs_core::EditError),
    /// The recalculation did not finish.
    #[error("the calculation failed: {0}")]
    Calculation(#[from] sheetrs_calc::Error),
    /// The compiled bytes are not a compiled workbook of this version, or are cut short.
    #[error("the compiled workbook is not valid: {0}")]
    Corrupt(&'static str),
    /// The artifact carries no embedded workbook.
    #[error("the artifact carries no embedded workbook")]
    NotEmbedded,
    /// The format of the workbook that is written is not one the embedded workbook can be written as.
    #[error("the workbook cannot be written as {0}")]
    Format(String),
    /// A file of the embedded workbook cannot be read or written.
    #[error("the workbook cannot be processed: {0}")]
    Book(String),
    /// A stream could not be read or written.
    #[error("input or output failed: {0}")]
    Io(#[from] std::io::Error),
}
