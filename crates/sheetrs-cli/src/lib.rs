//! The command line of sheetrs and the runtime of a compiled artifact.
//!
//! `sheetrs manifest`, `sheetrs compile`, `sheetrs run` and `sheetrs lint` are in [`cli`]. An artifact is the
//! `sheetrs-runtime` program followed by a payload, and [`runtime`] is what that program does.

use std::fs::File;
use std::io::{BufWriter, Read, Seek, SeekFrom, Write};
use std::path::{Path, PathBuf};

use sheetrs_compile::{
    Book, BookFormat, Document, Manifest, Program, RunOptions, Values, locate, payload_of,
    reference_run,
};
use sheetrs_core::Workbook;

pub mod cli;
pub mod runtime;

/// What a command can fail with, as the text it prints.
pub type Failure = Box<dyn std::error::Error>;

/// The arguments that a run takes, which the runtime and `sheetrs run` share.
#[derive(Debug, Default)]
pub struct RunArgs {
    /// Where the input data is: a path, or `-` for the standard input.
    pub input: Option<String>,
    /// Where the output data goes: a path, or `-` or nothing for the standard output.
    pub output: Option<String>,
    /// Where the whole workbook goes, which needs the original workbook in the artifact.
    pub output_book: Option<PathBuf>,
    /// The moment of the calculation as a serial date; the clock of the system that the workbook was compiled
    /// with when it is not given.
    pub now: Option<f64>,
    /// The seed of the random functions.
    pub seed: Option<u64>,
    /// A payload, or an artifact that carries one, in place of the one at the end of the program.
    pub payload: Option<PathBuf>,
    /// Whether to print the manifest and nothing else.
    pub print_manifest: bool,
    /// Whether to print the input data with the values the inputs have, and nothing else.
    pub print_template: bool,
    /// Whether to print what the run calculated to the standard error.
    pub report: bool,
    /// What the run calculates.
    pub calculation: Calculation,
}

/// What a run calculates once the inputs are in.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub enum Calculation {
    /// The formulas that the inputs change, the volatile ones and those that read them.
    #[default]
    Pending,
    /// Every formula, as a forced calculation does.
    Everything,
}

/// Reads the moment of `--now`: a serial date, or an ISO 8601 timestamp (`2026-11-27T14:30:00-05:00`,
/// `2026-11-27 19:30Z`, `2026-11-27`) that gives the serial of the moment in UTC, taking a timestamp with no offset as UTC.
///
/// # Errors
///
/// The text to print when the value is neither a finite serial nor a timestamp.
pub fn read_moment(text: &str) -> Result<f64, String> {
    const MESSAGE: &str = "--now is a serial date or a timestamp such as 2026-11-27T14:30:00-05:00";
    if let Ok(serial) = text.parse::<f64>() {
        return if serial.is_finite() {
            Ok(serial)
        } else {
            Err(MESSAGE.to_owned())
        };
    }
    let utc = |civil: jiff::civil::DateTime| civil.to_zoned_datetime(jiff::tz::TimeZone::UTC);
    let moment = text
        .parse::<jiff::Timestamp>()
        .or_else(|_| text.parse().and_then(utc).map(|zoned| zoned.timestamp()))
        .or_else(|_| {
            let date: jiff::civil::Date = text.parse()?;
            utc(date.at(0, 0, 0, 0)).map(|zoned| zoned.timestamp())
        })
        .map_err(|_| MESSAGE.to_owned())?;
    // The serial 25569 is 1970-01-01 of the 1900 date system.
    let seconds = moment.as_second();
    let day = i32::try_from(seconds.div_euclid(86_400) + 25_569).map_err(|_| MESSAGE.to_owned())?;
    let second_of_day =
        u32::try_from(seconds.rem_euclid(86_400)).map_err(|_| MESSAGE.to_owned())?;
    Ok(f64::from(day)
        + f64::from(second_of_day) / 86_400.0
        + f64::from(moment.subsec_nanosecond()) / 8.64e13)
}

impl RunArgs {
    /// Reads one flag of a run; `false` when it is not one.
    ///
    /// # Errors
    ///
    /// The text to print when a flag lacks its value or the value does not read.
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
            "--now" => self.now = Some(read_moment(&value(name)?)?),
            "--seed" => self.seed = Some(value(name)?.parse().map_err(|_| "--seed is a number")?),
            "--payload" => self.payload = Some(PathBuf::from(value(name)?)),
            "--manifest" => self.print_manifest = true,
            "--template" => self.print_template = true,
            "--report" => self.report = true,
            "--all" => self.calculation = Calculation::Everything,
            _ => return Ok(false),
        }
        Ok(true)
    }

    fn options(&self) -> RunOptions {
        RunOptions {
            now: self.now,
            seed: self.seed,
            all: self.calculation == Calculation::Everything,
        }
    }
}

/// The payload at the end of the file at `path`, or the whole file when it is a payload.
///
/// # Errors
///
/// The error of reading the file.
pub fn payload_in(path: &Path) -> Result<Option<Vec<u8>>, Failure> {
    let mut file = File::open(path)?;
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
    let file = File::open(path)?;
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
    let bytes = std::fs::read(path)?;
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

fn read_input(args: &RunArgs) -> Result<Values, Failure> {
    let Some(source) = &args.input else {
        return Ok(Values::default());
    };
    let mut bytes = Vec::new();
    if source == "-" {
        std::io::stdin().read_to_end(&mut bytes)?;
    } else {
        File::open(source)?.read_to_end(&mut bytes)?;
    }
    Ok(Values::from_json(&bytes)?)
}

/// Runs the program of `payload` as `args` say.
///
/// # Errors
///
/// What the input, the calculation or the output fail with.
pub fn execute(payload: Vec<u8>, args: &RunArgs) -> Result<(), Failure> {
    let mut program = Program::load_bytes(&payload, args.output_book.is_some())?;
    // The bytes of the file are not needed once the program is loaded.
    drop(payload);
    if args.print_manifest {
        print!("{}", program.manifest().to_json()?);
        return Ok(());
    }
    if args.print_template {
        println!("{}", serde_json::to_string(&program.inputs())?);
        return Ok(());
    }
    if let Some(warning) = program.security_warning() {
        eprintln!("{}", warning_line(warning));
    }
    let inputs = read_input(args)?;
    let options = args.options();
    if let Some(path) = &args.output_book {
        let book = program
            .book()
            .ok_or("the artifact carries no workbook: compile it with --embed-book")?;
        let format = path
            .extension()
            .and_then(|extension| extension.to_str())
            .and_then(BookFormat::of_extension)
            .unwrap_or(book.format);
        let workbook = program.run_book(&inputs, &options)?;
        sheetrs_compile::write_book(&workbook, format, path)?;
        if args.output.is_none() {
            return Ok(());
        }
    } else {
        program.run(&inputs, &options)?;
    }
    if args.report
        && let Some(report) = program.report()
    {
        eprintln!("{}", report_line(report));
    }
    write_outputs(args, &program.outputs())
}

/// Runs the workbook as a runtime that opens it does, and not through the compiled form: the
/// inputs go in, what is pending is calculated and the outputs of `manifest` are read (the
/// detected one when it is not given).
///
/// # Errors
///
/// What the input, the calculation or the output fail with.
pub fn execute_uncompiled(
    workbook: Workbook,
    manifest: Option<Manifest>,
    args: &RunArgs,
) -> Result<(), Failure> {
    let manifest = match manifest {
        Some(declared) => declared,
        None => sheetrs_compile::detect(&workbook)?,
    };
    let (outputs, report) = reference_run(
        manifest.to_json()?.as_bytes(),
        workbook,
        &read_input(args)?,
        &args.options(),
    )?;
    if args.report {
        eprintln!("{}", report_line(&report));
    }
    write_outputs(args, &outputs)
}

/// The line of the macro warning: a workbook with macros that are not run, which the cells that
/// stay depend on.
#[must_use]
pub fn warning_line(warning: sheetrs_compile::SecurityWarning) -> String {
    format!("warning: {}: {}", warning.title, warning.message)
}

/// What a run calculated, as counts.
fn report_line(report: &sheetrs_compile::Calculation) -> String {
    format!(
        "report\tformulas={}\tcalculated={}",
        report.formulas, report.calculated
    )
}

fn write_outputs(args: &RunArgs, outputs: &Values) -> Result<(), Failure> {
    let document = Document(outputs);
    match args.output.as_deref() {
        None | Some("-") => {
            let mut out = BufWriter::new(std::io::stdout().lock());
            serde_json::to_writer(&mut out, &document)?;
            writeln!(out)?;
            out.flush()?;
        }
        Some(path) => {
            let mut out = BufWriter::new(File::create(path)?);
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

#[cfg(test)]
mod tests {
    use super::read_moment;

    #[test]
    fn a_moment_is_a_serial_of_the_1900_system_in_utc() {
        assert_eq!(read_moment("46000.5"), Ok(46_000.5));
        // 1970-01-01 is the serial 25569, and a moment with no offset is in UTC.
        assert_eq!(read_moment("1970-01-01"), Ok(25_569.0));
        assert_eq!(read_moment("1970-01-01 12:00"), Ok(25_569.5));
        assert_eq!(read_moment("1970-01-01T07:00:00-05:00"), Ok(25_569.5));
    }

    #[test]
    fn a_moment_that_is_not_a_serial_or_a_timestamp_is_refused() {
        for bad in ["x", "NaN", "inf"] {
            assert!(read_moment(bad).is_err(), "{bad}");
        }
    }
}
