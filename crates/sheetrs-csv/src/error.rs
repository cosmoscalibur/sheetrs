use thiserror::Error;

/// A failure while reading or writing a delimited text file.
#[derive(Debug, Error)]
pub enum Error {
    /// The input cannot be read.
    #[error("cannot read the input: {0}")]
    Io(#[from] std::io::Error),
    /// The text holds more than the cell store can address.
    #[error("workbook too large: {0}")]
    TooLarge(#[from] sheetrs_core::LimitError),
    /// The workbook has no sheet at the index given to the writer.
    #[error("the workbook has no sheet {0}")]
    NoSheet(usize),
}
