//! What an artifact does when it starts: it finds the payload that follows its own code and
//! runs it with the arguments it was given.

use std::path::PathBuf;
use std::process::ExitCode;

use crate::{Failure, RunArgs, execute, payload_in};

const USAGE: &str = "usage: <program> [--input FILE|-] [--output FILE|-] [--output-book FILE.xlsx|.ods|.csv]
       [--now SERIAL] [--utc-offset MINUTES | --timezone NAME] [--seed N] [--locale TAG] [--payload FILE] [--manifest] [--template]
       [--from-book BOOK] [--report] [--all]";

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
    let mut args = RunArgs::default();
    let mut values = arguments.into_iter().skip(1);
    while let Some(name) = values.next() {
        if name == "--help" || name == "-h" {
            println!("{USAGE}");
            return Ok(());
        }
        if !args.flag(&name, &mut values)? {
            return Err(format!("{name} is not an option\n{USAGE}").into());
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
