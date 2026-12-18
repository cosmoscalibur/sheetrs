//! What an artifact does when it starts: it finds the payload that follows its own code and
//! runs it with the arguments it was given.

use std::path::PathBuf;
use std::process::ExitCode;

use sheetrs_compile::{BookFormat, Program};

use crate::{
    Failure, RunArgs, payload_in, read_input, report_calculation, warning_line, write_outputs,
};

const USAGE: &str =
    "usage: <program> [--input FILE|-] [--output FILE|-] [--output-book FILE.xlsx|.ods|.csv]
       [--now MOMENT] [--seed N] [--payload FILE] [--manifest] [--template]
       [--report] [--all]

An artifact runs itself; --payload FILE runs a payload (or the artifact that carries it) instead. --manifest and
--template print the manifest and the input data with the values of the inputs, and nothing else.

MOMENT is what TODAY and NOW give: local, utc, an offset from UTC such as +05:30, a timestamp such as
2026-11-27T14:30:00 (its offset, if any, is ignored) or a serial date. The one the workbook was compiled with is the
default.";

/// What the arguments of the runtime ask for beyond an execution.
#[derive(Default)]
struct Arguments {
    run: RunArgs,
    /// A payload, or an artifact that carries one, in place of the one at the end of the program.
    payload: Option<PathBuf>,
    /// Whether to print the manifest and nothing else.
    print_manifest: bool,
    /// Whether to print the input data with the values the inputs have, and nothing else.
    print_template: bool,
}

/// Runs the program of `payload` as `arguments` say.
fn execute(payload: Vec<u8>, arguments: &Arguments) -> Result<(), Failure> {
    let args = &arguments.run;
    let mut program = Program::load_bytes(&payload, args.output_book.is_some())?;
    // The bytes of the file are not needed once the program is loaded.
    drop(payload);
    if arguments.print_manifest {
        print!("{}", program.manifest().to_json()?);
        return Ok(());
    }
    if arguments.print_template {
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
    if let Some(report) = program.report() {
        report_calculation(report, args);
    }
    write_outputs(args, &program.outputs())
}

/// The files the program may be: its own path where the system gives it, the first argument
/// where it does not (a WebAssembly module under WASI), and that argument's file name alone, which
/// a host that preopens one directory finds when the whole path is not one it maps.
fn own_paths(first: Option<&str>) -> Vec<PathBuf> {
    let mut paths: Vec<PathBuf> = std::env::current_exe().ok().into_iter().collect();
    if let Some(first) = first {
        paths.push(PathBuf::from(first));
        if let Some(name) = std::path::Path::new(first).file_name() {
            paths.push(PathBuf::from(name));
        }
    }
    paths
}

/// The payload at the end of the first of `paths` that carries one.
fn own_payload(paths: &[PathBuf]) -> Option<Vec<u8>> {
    paths
        .iter()
        .find_map(|path| payload_in(path).ok().flatten())
}

fn run(arguments: Vec<String>) -> Result<(), Failure> {
    let first = arguments.first().cloned();
    let mut args = Arguments::default();
    let mut values = arguments.into_iter().skip(1);
    while let Some(name) = values.next() {
        match name.as_str() {
            "--help" | "-h" => {
                println!("{USAGE}");
                return Ok(());
            }
            "--payload" => {
                args.payload = Some(PathBuf::from(
                    values.next().ok_or("--payload needs a value")?,
                ));
            }
            "--manifest" => args.print_manifest = true,
            "--template" => args.print_template = true,
            _ if args.run.flag(&name, &mut values)? => {}
            _ => return Err(format!("{name} is not an option\n{USAGE}").into()),
        }
    }
    let payload = if let Some(path) = &args.payload {
        payload_in(path)?.ok_or("the file given by --payload carries no payload")?
    } else {
        own_payload(&own_paths(first.as_deref()))
            .ok_or("this program carries no compiled workbook")?
    };
    execute(payload, &args)
}

/// Runs the artifact with the arguments of the process.
#[must_use]
pub fn main() -> ExitCode {
    match run(std::env::args().collect()) {
        Ok(()) => ExitCode::SUCCESS,
        Err(error) => {
            eprintln!("error: {error}");
            ExitCode::FAILURE
        }
    }
}
