//! What an artifact does when it starts: it finds the payload that follows its own code and
//! runs it with the arguments it was given.

use std::path::PathBuf;
use std::process::ExitCode;

use sheetrs_compile::Program;

use crate::{
    Failure, RunArgs, finish, help_request, output_book_format, payload_in, read_input,
    usage_error, warn_of_calculation, warning_line, write_outputs,
};

const USAGE: &str =
    "usage: <program> [-i|--input FILE|-] [-o|--output FILE|-] [--output-book FILE]
       [--payload FILE] [--manifest] [--max-cells CELLS]

An option that takes a value also takes it as --option=value (-ovalue and -o=value for the short ones).

--max-cells raises the most cells that one array formula, spill or table may hold (33554432 when it is not given),
on a native runtime up to 134217728.

An artifact runs itself; --payload FILE runs a payload (or the artifact that carries it) instead. --manifest prints the
manifest and nothing else. What the calculation takes (the moment, the seed, the locale, whether everything is
calculated) was fixed when the workbook was compiled.";

/// What the arguments of the runtime ask for beyond an execution.
#[derive(Default)]
struct Arguments {
    run: RunArgs,
    /// A payload, or an artifact that carries one, in place of the one at the end of the program.
    payload: Option<PathBuf>,
    /// Whether to print the manifest and nothing else.
    print_manifest: bool,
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
    if let Some(warning) = program.security_warning() {
        eprintln!("{}", warning_line(warning));
    }
    let book_format = match &args.output_book {
        Some(path) => {
            let book = program
                .book()
                .ok_or("the artifact carries no workbook: compile it with --embed-book")?;
            Some((path, output_book_format(path, book.format)?))
        }
        None => None,
    };
    let inputs = read_input(args)?;
    let options = args.options();
    if let Some((path, format)) = book_format {
        let workbook = program.run_book(&inputs, &options)?;
        crate::write_book_file(&workbook, format, path)?;
        if args.output.is_none() {
            return Ok(());
        }
    } else {
        program.run(&inputs, &options)?;
    }
    if let Some(report) = program.report() {
        warn_of_calculation(report);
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

/// The arguments with each `--option=value`, `-ovalue` and `-o=value` written as the option and its value, each with the
/// argument it comes from, which an error names.
fn expand(arguments: Vec<String>) -> Vec<(String, String)> {
    arguments
        .into_iter()
        .flat_map(|argument| {
            let split = if argument.starts_with("--") {
                argument.split_once('=')
            } else if argument.len() > 2
                && (argument.starts_with("-i") || argument.starts_with("-o"))
            {
                Some(argument.split_at(2))
            } else {
                None
            };
            match split {
                Some((name, value)) => vec![
                    (name.to_owned(), argument.clone()),
                    (
                        value.strip_prefix('=').unwrap_or(value).to_owned(),
                        argument.clone(),
                    ),
                ],
                None => vec![(argument.clone(), argument)],
            }
        })
        .collect()
}

fn run(arguments: Vec<String>) -> Result<(), Failure> {
    let first = arguments.first().cloned();
    let mut args = Arguments::default();
    let mut tokens = expand(arguments).into_iter().skip(1);
    while let Some((name, original)) = tokens.next() {
        let mut values = tokens.by_ref().map(|(token, _)| token);
        match name.as_str() {
            "--help" | "-h" => return Err(help_request(USAGE)),
            "--payload" => {
                args.payload =
                    Some(PathBuf::from(values.next().ok_or_else(|| {
                        usage_error("--payload needs a value", USAGE)
                    })?));
            }
            "--manifest" => args.print_manifest = true,
            "--max-cells" => {
                let value = values
                    .next()
                    .ok_or_else(|| usage_error("--max-cells needs a value", USAGE))?;
                let cells = value
                    .parse()
                    .map_err(|_| usage_error("--max-cells is a number of cells", USAGE))?;
                sheetrs_core::set_max_array_cells(cells)
                    .map_err(|error| usage_error(error, USAGE))?;
            }
            _ if args
                .run
                .flag(&name, &mut values)
                .map_err(|error| usage_error(error, USAGE))? => {}
            _ => return Err(usage_error(format!("{original} is not an option"), USAGE)),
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
    finish(run(std::env::args().collect()))
}
