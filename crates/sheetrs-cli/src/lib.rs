//! The command line of sheetrs and the runtime of a compiled artifact.
//!
//! `sheetrs manifest`, `sheetrs compile`, `sheetrs run` and `sheetrs lint` are in [`cli`]; `sheetrs run` is the engine
//! that executes a book. An artifact is the `sheetrs-runtime` program followed by a payload, and [`runtime`] is what
//! that program does.

use std::fs::File;
use std::io::{BufWriter, Read, Seek, SeekFrom, Write};
use std::path::{Path, PathBuf};
use std::process::ExitCode;

use sheetrs_compile::{
    Book, BookFormat, Document, Manifest, Now, RunOptions, Values, locate, payload_of,
};
use sheetrs_core::Workbook;

pub mod cli;
pub mod runtime;

/// What a command can fail with, as the text it prints.
pub type Failure = Box<dyn std::error::Error>;

/// A command line that the command cannot read; its text is the cause and the usage of the command.
#[derive(Debug)]
pub(crate) struct UsageError(String);

impl std::fmt::Display for UsageError {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(&self.0)
    }
}

impl std::error::Error for UsageError {}

/// The request for the usage of a command, which is not a failure; its text is the usage.
#[derive(Debug)]
pub(crate) struct HelpRequest(String);

impl std::fmt::Display for HelpRequest {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(&self.0)
    }
}

impl std::error::Error for HelpRequest {}

/// The failure of a command line that says `cause` and shows `usage`.
pub(crate) fn usage_error(cause: impl std::fmt::Display, usage: &str) -> Failure {
    Box::new(UsageError(format!("{cause}\n{usage}")))
}

/// The usage of a command, asked for with `--help`.
pub(crate) fn help_request(usage: &str) -> Failure {
    Box::new(HelpRequest(usage.to_owned()))
}

/// The exit code of a command that ends with `result`: 0 for success and for the usage that was asked for, 2 for a
/// command line that cannot be read, 1 for anything else. The error goes to the standard error.
pub(crate) fn finish(result: Result<(), Failure>) -> ExitCode {
    match result {
        Ok(()) => ExitCode::SUCCESS,
        Err(error) => {
            if let Some(help) = error.downcast_ref::<HelpRequest>() {
                println!("{help}");
                return ExitCode::SUCCESS;
            }
            eprintln!("error: {error}");
            if error.is::<UsageError>() {
                ExitCode::from(2)
            } else {
                ExitCode::FAILURE
            }
        }
    }
}

/// The format of the file at `path`, which `--output-book` writes: the one of the book it comes from, `base`.
pub(crate) fn output_book_format(path: &Path, base: BookFormat) -> Result<BookFormat, Failure> {
    let given = path
        .extension()
        .and_then(|extension| extension.to_str())
        .and_then(BookFormat::of_extension);
    if given == Some(base) {
        return Ok(base);
    }
    Err(format!(
        "{}: --output-book writes the format of the book it comes from, a .{} file",
        path.display(),
        base.extension()
    )
    .into())
}

/// Writes `workbook` to `path` in `format`; its error names the file.
pub(crate) fn write_book_file(
    workbook: &Workbook,
    format: BookFormat,
    path: &Path,
) -> Result<(), Failure> {
    sheetrs_compile::write_book(workbook, format, path)
        .map_err(|error| format!("{}: {error}", path.display()).into())
}

/// Opens the file at `path`; its error names the file.
pub(crate) fn open_file(path: &Path) -> Result<File, Failure> {
    File::open(path).map_err(|error| format!("{}: {error}", path.display()).into())
}

/// Creates the file at `path`; its error names the file.
pub(crate) fn create_file(path: &Path) -> Result<File, Failure> {
    File::create(path).map_err(|error| format!("{}: {error}", path.display()).into())
}

/// Reads the whole file at `path`; its error names the file.
pub(crate) fn read_file(path: &Path) -> Result<Vec<u8>, Failure> {
    std::fs::read(path).map_err(|error| format!("{}: {error}", path.display()).into())
}

/// Writes `bytes` to the file at `path`; its error names the file.
pub(crate) fn write_file(path: &Path, bytes: impl AsRef<[u8]>) -> Result<(), Failure> {
    std::fs::write(path, bytes).map_err(|error| format!("{}: {error}", path.display()).into())
}

/// The arguments that an execution takes, which the runtime and `sheetrs run` share.
#[derive(Debug, Default)]
pub struct RunArgs {
    /// Where the input data is: a path, or `-` for the standard input.
    pub input: Option<String>,
    /// Where the output data goes: a path, or `-` or nothing for the standard output.
    pub output: Option<String>,
    /// Where the whole workbook goes after the calculation; an artifact needs the original workbook in it.
    pub output_book: Option<PathBuf>,
    /// The moment of the calculation (see [`Now`]); the local clock when it is not given, or the moment that the
    /// artifact was compiled with.
    pub now: Option<Now>,
    /// The seed of the random functions.
    pub seed: Option<u64>,
    /// Whether to print what the run calculated to the standard error.
    pub report: bool,
    /// What the run calculates.
    pub calculation: Calculation,
}

/// What an execution calculates once the inputs are in.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub enum Calculation {
    /// The formulas that the inputs change, the volatile ones and those that read them.
    #[default]
    Pending,
    /// Every formula, as a forced calculation does.
    Everything,
}

impl RunArgs {
    /// Reads one flag that `sheetrs run` and an artifact share; `false` when it is not one.
    ///
    /// # Errors
    ///
    /// The text to print when a flag lacks its value.
    pub fn flag(
        &mut self,
        name: &str,
        values: &mut impl Iterator<Item = String>,
    ) -> Result<bool, String> {
        let mut value = |flag: &str| values.next().ok_or_else(|| format!("{flag} needs a value"));
        match name {
            "--input" | "-i" => self.input = Some(value(name)?),
            "--output" | "-o" => self.output = Some(value(name)?),
            "--output-book" => self.output_book = Some(PathBuf::from(value(name)?)),
            "--report" => self.report = true,
            _ => return Ok(false),
        }
        Ok(true)
    }

    /// Reads one flag of `sheetrs run`: the shared ones, and those that an artifact has fixed by its compilation.
    ///
    /// # Errors
    ///
    /// The text to print when a flag lacks its value or the value does not read.
    pub fn engine_flag(
        &mut self,
        name: &str,
        values: &mut impl Iterator<Item = String>,
    ) -> Result<bool, String> {
        if self.flag(name, values)? {
            return Ok(true);
        }
        let mut value = |flag: &str| values.next().ok_or_else(|| format!("{flag} needs a value"));
        match name {
            "--now" => {
                let moment: Now = value(name)?
                    .parse()
                    .map_err(|error: sheetrs_compile::Error| error.to_string())?;
                self.now = Some(moment);
            }
            "--seed" => self.seed = Some(value(name)?.parse().map_err(|_| "--seed is a number")?),
            "--all" => self.calculation = Calculation::Everything,
            _ => return Ok(false),
        }
        Ok(true)
    }

    pub(crate) fn options(&self) -> RunOptions {
        RunOptions {
            now: self.now,
            seed: self.seed,
            all: self.calculation == Calculation::Everything,
        }
    }
}

/// Whether the file at `path` is a payload or carries one at its end, which only its first eight and last sixteen bytes
/// tell.
///
/// # Errors
///
/// The error of reading the file.
pub fn carries_payload(path: &Path) -> Result<bool, Failure> {
    let mut file = open_file(path)?;
    let size = file.metadata()?.len();
    let mut head = [0_u8; 8];
    if file.read_exact(&mut head).is_ok() && &head == b"SHRSCOMP" {
        return Ok(true);
    }
    if size < 16 {
        return Ok(false);
    }
    file.seek(SeekFrom::End(-16))?;
    let mut tail = [0_u8; 16];
    file.read_exact(&mut tail)?;
    Ok(locate(&tail, size).is_some())
}

/// The payload at the end of the file at `path`, or the whole file when it is a payload.
///
/// # Errors
///
/// The error of reading the file.
pub fn payload_in(path: &Path) -> Result<Option<Vec<u8>>, Failure> {
    let mut file = open_file(path)?;
    let size = file.metadata()?.len();
    let mut head = [0_u8; 8];
    if file.read_exact(&mut head).is_ok() && &head == b"SHRSCOMP" {
        file.seek(SeekFrom::Start(0))?;
        let mut bytes = Vec::new();
        file.read_to_end(&mut bytes)?;
        return Ok(Some(bytes));
    }
    if size < 16 {
        return Ok(None);
    }
    file.seek(SeekFrom::End(-16))?;
    let mut tail = [0_u8; 16];
    file.read_exact(&mut tail)?;
    let Some((start, length)) = locate(&tail, size) else {
        return Ok(None);
    };
    file.seek(SeekFrom::Start(start))?;
    let mut bytes = vec![0; usize::try_from(length)?];
    file.read_exact(&mut bytes)?;
    Ok(Some(bytes))
}

/// Gives `workbook` the extension of the name of the file it was read from and its size in bytes.
fn record_file(workbook: &mut Workbook, extension: &str, size: u64) {
    let mut file = workbook.file_properties().clone();
    file.extension = Some(extension.to_owned());
    file.size = Some(size);
    workbook.set_file_properties(file);
}

/// Reads the workbook in the file at `path` straight from the file, as a program that opens it
/// does; the second value is the format.
///
/// # Errors
///
/// The error of opening the file or of reading the workbook from it.
pub fn read_workbook_path(path: &Path) -> Result<(Workbook, BookFormat), Failure> {
    let extension = path
        .extension()
        .and_then(|extension| extension.to_str())
        .unwrap_or_default();
    let format = BookFormat::of_extension(extension)
        .ok_or_else(|| format!("{} is not an XLSX, ODS or CSV file", path.display()))?;
    let file = open_file(path)?;
    let size = file.metadata()?.len();
    let mut workbook = match format {
        BookFormat::Xlsx => {
            let workers = std::thread::available_parallelism().map_or(1, std::num::NonZero::get);
            sheetrs_xlsx::read_parallel(file, workers)?
        }
        BookFormat::Ods => sheetrs_ods::read(file)?,
        BookFormat::Csv => {
            let sheet = path
                .file_stem()
                .and_then(|stem| stem.to_str())
                .unwrap_or("Sheet1");
            sheetrs_csv::read(file, sheet, &sheetrs_csv::Options::comma_separated())?
        }
    };
    record_file(&mut workbook, extension, size);
    Ok((workbook, format))
}

/// Reads the workbook in the file at `path` and the file itself, which an artifact can carry.
///
/// # Errors
///
/// The error of reading the file or of reading the workbook from it.
pub fn read_book_file(path: &Path) -> Result<(Workbook, Book), Failure> {
    let extension = path
        .extension()
        .and_then(|extension| extension.to_str())
        .unwrap_or_default();
    let format = BookFormat::of_extension(extension)
        .ok_or_else(|| format!("{} is not an XLSX, ODS or CSV file", path.display()))?;
    let bytes = read_file(path)?;
    let sheet = path
        .file_stem()
        .and_then(|stem| stem.to_str())
        .unwrap_or("Sheet1")
        .to_owned();
    let book = Book {
        format,
        sheet,
        bytes,
    };
    let mut workbook = match format {
        BookFormat::Xlsx => {
            let workers = std::thread::available_parallelism().map_or(1, std::num::NonZero::get);
            sheetrs_xlsx::read_parallel(std::io::Cursor::new(book.bytes.as_slice()), workers)?
        }
        _ => sheetrs_compile::read_book(&book)?,
    };
    record_file(&mut workbook, extension, u64::try_from(book.bytes.len())?);
    Ok((workbook, book))
}

pub(crate) fn read_input(args: &RunArgs) -> Result<Values, Failure> {
    let Some(source) = &args.input else {
        return Ok(Values::default());
    };
    let mut bytes = Vec::new();
    let name = if source == "-" {
        std::io::stdin().read_to_end(&mut bytes)?;
        "standard input"
    } else {
        open_file(Path::new(source))?.read_to_end(&mut bytes)?;
        source
    };
    Values::from_json(&bytes).map_err(|error| format!("{name}: {error}").into())
}

/// Executes the workbook as a runtime that opens it does: the inputs go in, what is pending is calculated and the
/// outputs of `manifest` are read (the detected one when it is not given). The whole workbook is written to
/// `--output-book` in the format of its extension, else in the one that `format` is.
///
/// # Errors
///
/// What the input, the calculation or the output fail with.
pub fn execute_workbook(
    workbook: Workbook,
    format: BookFormat,
    manifest: Option<Manifest>,
    args: &RunArgs,
) -> Result<(), Failure> {
    if let Some(path) = &args.output_book {
        output_book_format(path, format)?;
    }
    let manifest = match manifest {
        Some(declared) => declared,
        None => sheetrs_compile::detect(&workbook)?,
    };
    if let Some(warning) = sheetrs_compile::macro_warning(&workbook) {
        eprintln!("{}", warning_line(warning));
    }
    let (workbook, report) =
        sheetrs_compile::run_workbook(&manifest, workbook, &read_input(args)?, &args.options())?;
    report_calculation(&report, args);
    // The outputs are read before the book is written, so that an output that is not a place of the workbook leaves no
    // file behind.
    let outputs = sheetrs_compile::read_outputs(&manifest, &workbook)?;
    let Some(path) = &args.output_book else {
        return write_outputs(args, &outputs);
    };
    write_book_file(&workbook, format, path)?;
    if args.output.is_some() {
        write_outputs(args, &outputs)?;
    }
    Ok(())
}

/// The line of the macro warning: a workbook with macros that are not run, which the cells that
/// stay depend on.
#[must_use]
pub fn warning_line(warning: sheetrs_compile::SecurityWarning) -> String {
    format!("warning: {}: {}", warning.title, warning.message)
}

/// What a run tells on the standard error: the warnings of the calculation, and its counts when `--report` is given.
pub(crate) fn report_calculation(report: &sheetrs_compile::Calculation, args: &RunArgs) {
    for warning in &report.warnings {
        eprintln!("warning: {warning}");
    }
    if args.report {
        eprintln!("{}", report_line(report));
    }
}

/// What a run calculated, as counts.
fn report_line(report: &sheetrs_compile::Calculation) -> String {
    format!(
        "report\tformulas={}\tcalculated={}",
        report.formulas, report.calculated
    )
}

pub(crate) fn write_outputs(args: &RunArgs, outputs: &Values) -> Result<(), Failure> {
    let document = Document(outputs);
    match args.output.as_deref() {
        None | Some("-") => {
            let mut out = BufWriter::new(std::io::stdout().lock());
            serde_json::to_writer(&mut out, &document)?;
            writeln!(out)?;
            out.flush()?;
        }
        Some(path) => {
            let mut out = BufWriter::new(create_file(Path::new(path))?);
            serde_json::to_writer(&mut out, &document)?;
            writeln!(out)?;
            out.flush()?;
        }
    }
    Ok(())
}

/// The payload of an artifact held in memory, for tools that already read the file.
#[must_use]
pub fn payload_from_file(file: &[u8]) -> Option<&[u8]> {
    payload_of(file)
}
