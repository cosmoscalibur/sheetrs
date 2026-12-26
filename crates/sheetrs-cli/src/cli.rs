//! The commands of `sheetrs`.

use std::path::{Path, PathBuf};
use std::process::ExitCode;

use clap::{Args, Parser, Subcommand};
use sheetrs_compile::{Clock, Manifest, Now, artifact, compile_at, detect};
use sheetrs_core::{DateSystem, Workbook};
use sheetrs_lint::output::{Format, write_json, write_sarif, write_text};
use sheetrs_lint::{Linter, Settings, Severity};

use crate::{
    Failure, RunArgs, carries_payload, execute_workbook, finish, read_book_file, read_file,
    write_file,
};

const MOMENT_NOTE: &str = "MOMENT is what TODAY and NOW give (and the moment that `lint` takes as the present): local (the default), utc, an
offset from UTC such as +05:30, a timestamp such as 2026-11-27T14:30:00 (its offset, if any, is ignored) or a serial
date. A clock is read in each call; a timestamp or a serial date gives that moment in every call.";

const RUN_NOTE: &str = "`--output-book` writes the format of the book it comes from and refuses another extension.

`run` executes a book. An artifact runs itself (`./artifact [--input FILE|-] ...`) and a payload runs with
`sheetrs-runtime --payload FILE`.";

/// Writes the manifest of, compiles, runs and lints workbooks (XLSX, ODS or CSV, chosen by the extension).
#[derive(Parser)]
#[command(name = "sheetrs", arg_required_else_help = true)]
struct Cli {
    /// The most cells that one array formula, spill or table may hold (33554432 when it is not given).
    #[arg(long, global = true, value_name = "CELLS", value_parser = cell_limit, allow_hyphen_values = true)]
    max_cells: Option<u64>,
    #[command(subcommand)]
    command: Command,
}

#[derive(Subcommand)]
enum Command {
    /// Writes the manifest that the compiler detects in a book.
    #[command(override_usage = "sheetrs manifest [OPTIONS] <BOOK>")]
    Manifest(ManifestArgs),
    /// Compiles a book into an artifact that runs by itself.
    #[command(after_help = MOMENT_NOTE, override_usage = "sheetrs compile [OPTIONS] --output <ARTIFACT> <BOOK>")]
    Compile(CompileArgs),
    /// Executes a book: puts the inputs in, calculates what is pending and gives the outputs.
    #[command(
        after_help = format!("{MOMENT_NOTE}\n\n{RUN_NOTE}"),
        override_usage = "sheetrs run [OPTIONS] <BOOK>"
    )]
    Run(RunCommand),
    /// Runs the rules of the linter on a book.
    #[command(after_help = MOMENT_NOTE, override_usage = "sheetrs lint [OPTIONS] <BOOK>")]
    Lint(LintArgs),
}

/// The limit of cells that `--max-cells` gives, which is set as the option is read.
fn cell_limit(text: &str) -> Result<u64, String> {
    let cells: u64 = text
        .parse()
        .map_err(|_| "it is a number of cells".to_owned())?;
    sheetrs_core::set_max_array_cells(cells).map_err(|error| error.to_string())?;
    Ok(cells)
}

/// The moment that `--now` gives, as the text of the option reads it.
fn moment(text: &str) -> Result<Now, String> {
    text.parse()
        .map_err(|error: sheetrs_compile::Error| error.to_string())
}

#[derive(Args)]
struct ManifestArgs {
    /// The book to read.
    book: PathBuf,
    /// Where to write the manifest: a file, or `-` or nothing for the standard output.
    #[arg(short, long, value_name = "FILE", allow_hyphen_values = true)]
    output: Option<String>,
}

#[derive(Args)]
struct CompileArgs {
    /// The book to compile.
    book: PathBuf,
    /// The artifact to write.
    #[arg(short, long, value_name = "ARTIFACT", allow_hyphen_values = true)]
    output: PathBuf,
    /// The manifest of the inputs and outputs, in place of the detected one.
    #[arg(long, value_name = "FILE", allow_hyphen_values = true)]
    manifest: Option<PathBuf>,
    /// Carries the original book in the artifact, so that it can write the whole workbook.
    #[arg(long)]
    embed_book: bool,
    /// The platform of the artifact: its runtime is the one of that platform in `$SHEETRS_RUNTIME_DIR` or in `runtimes` next
    /// to `sheetrs`.
    #[arg(long, value_name = "TRIPLE", allow_hyphen_values = true)]
    target: Option<String>,
    /// Writes the payload alone, which the runtime takes with `--payload`.
    #[arg(long)]
    payload: bool,
    /// The moment that `TODAY` and `NOW` give; the artifact keeps it as it is given.
    #[arg(long, value_name = "MOMENT", value_parser = moment, allow_hyphen_values = true)]
    now: Option<Now>,
    /// The seed of the random functions, in the compilation and in every run of the artifact.
    #[arg(long, value_name = "N", allow_hyphen_values = true)]
    seed: Option<u64>,
    /// The locale of the calculation (`en_US` when it is not given).
    #[arg(long, value_name = "TAG", allow_hyphen_values = true)]
    locale: Option<String>,
    /// Calculates every formula when it compiles; a run of the artifact calculates what its inputs change.
    #[arg(long)]
    all: bool,
}

#[derive(Args)]
struct RunCommand {
    /// The book to execute.
    book: PathBuf,
    /// The manifest of the inputs and outputs, in place of the detected one.
    #[arg(long, value_name = "FILE", allow_hyphen_values = true)]
    manifest: Option<PathBuf>,
    /// The input data: a file, or `-` for the standard input.
    #[arg(short, long, value_name = "FILE", allow_hyphen_values = true)]
    input: Option<String>,
    /// Where the output data goes: a file, or `-` or nothing for the standard output.
    #[arg(short, long, value_name = "FILE", allow_hyphen_values = true)]
    output: Option<String>,
    /// Writes the whole workbook after the calculation, in the format of the book.
    #[arg(long, value_name = "FILE", allow_hyphen_values = true)]
    output_book: Option<PathBuf>,
    /// The moment that `TODAY` and `NOW` give; the local clock when it is not given.
    #[arg(long, value_name = "MOMENT", value_parser = moment, allow_hyphen_values = true)]
    now: Option<Now>,
    /// The seed of the random functions.
    #[arg(long, value_name = "N", allow_hyphen_values = true)]
    seed: Option<u64>,
    /// The locale of the calculation (`en_US` when it is not given); every formula is calculated.
    #[arg(long, value_name = "TAG", allow_hyphen_values = true)]
    locale: Option<String>,
    /// Calculates every formula, and not only what the inputs change and what is volatile.
    #[arg(long)]
    all: bool,
}

/// The format of the report of the linter, as the text of the option reads it.
fn report_format(text: &str) -> Result<Format, String> {
    Format::of_name(text).ok_or_else(|| "it is one of text, json or sarif".to_owned())
}

/// The severity that the linter reports from, as the text of the option reads it.
fn severity_level(text: &str) -> Result<Severity, String> {
    Severity::of_name(text).ok_or_else(|| "it is one of risk, weakness or observation".to_owned())
}

#[derive(Args)]
struct LintArgs {
    /// The book to lint.
    book: PathBuf,
    /// The file of settings, in place of `sheetrs-lint.toml` of the current directory.
    #[arg(long, value_name = "FILE", allow_hyphen_values = true)]
    config: Option<PathBuf>,
    /// How the report is written.
    #[arg(long, value_name = "FORMAT", default_value = "text", value_parser = report_format, allow_hyphen_values = true)]
    format: Format,
    /// The rules to run, by identifier or prefix, separated by commas.
    #[arg(long, value_name = "RULES", allow_hyphen_values = true)]
    select: Option<Vec<String>>,
    /// The rules not to run, by identifier or prefix, separated by commas.
    #[arg(long, value_name = "RULES", allow_hyphen_values = true)]
    ignore: Vec<String>,
    /// The least serious severity that is reported.
    #[arg(long, value_name = "SEVERITY", value_parser = severity_level, allow_hyphen_values = true)]
    severity: Option<Severity>,
    /// The moment that the age of the workbook is measured to; the local clock when it is not given.
    #[arg(long, value_name = "MOMENT", value_parser = moment, allow_hyphen_values = true)]
    now: Option<Now>,
}

/// The file of settings of the linter that `sheetrs lint` reads from the current directory when `--config` is not
/// given.
const LINT_SETTINGS: &str = "sheetrs-lint.toml";

fn write_manifest(args: &ManifestArgs) -> Result<(), Failure> {
    let (workbook, _) = read_book_file(&args.book)?;
    let text = detect(&workbook)?.to_json()?;
    match args.output.as_deref() {
        None | Some("-") => print!("{text}"),
        Some(path) => write_file(Path::new(path), text)?,
    }
    Ok(())
}

/// The program that an artifact is made of, for the target: the runtime of that platform in the directory of runtimes
/// (`$SHEETRS_RUNTIME_DIR`, else `runtimes` next to `sheetrs`), or, with no target, the one next to `sheetrs`.
fn runtime_for(target: Option<&str>) -> Result<Vec<u8>, Failure> {
    let wasm = target.is_some_and(|triple| triple.starts_with("wasm32"));
    let windows = target.map_or(cfg!(windows), |triple| triple.contains("windows"));
    let file = if wasm {
        "sheetrs-runtime.wasm"
    } else if windows {
        "sheetrs-runtime.exe"
    } else {
        "sheetrs-runtime"
    };
    let own = std::env::current_exe()
        .ok()
        .and_then(|path| path.parent().map(Path::to_path_buf));
    let place = match target {
        None => own.map(|directory| directory.join(file)),
        Some(triple) => std::env::var_os("SHEETRS_RUNTIME_DIR")
            .map(PathBuf::from)
            .or_else(|| own.map(|directory| directory.join("runtimes")))
            .map(|directory| directory.join(triple).join(file)),
    };
    if let Some(place) = place.filter(|place| place.is_file()) {
        return read_file(&place);
    }
    let triple = target.unwrap_or("the machine");
    Err(format!(
        "no runtime for {triple}: build it with `cargo build --release -p sheetrs-cli --bin sheetrs-runtime{}` \
         and put it at {}",
        target.map_or_else(String::new, |triple| format!(" --target {triple}")),
        target.map_or_else(
            || format!("next to sheetrs as {file}"),
            |triple| format!("$SHEETRS_RUNTIME_DIR/{triple}/{file} (by default runtimes/{triple}/{file} next to sheetrs)")
        )
    )
    .into())
}

/// What the options of `compile` fix in a manifest, over what the manifest says.
#[derive(Default)]
struct Fixed {
    locale: Option<String>,
    seed: Option<u64>,
    all: bool,
}

/// The manifest with what `fixed` says laid over it: the one that is read or detected. `None` when nothing is fixed
/// and nothing is declared.
fn choose(
    workbook: &Workbook,
    declared: Option<Manifest>,
    fixed: Fixed,
) -> Result<Option<Manifest>, Failure> {
    if fixed.locale.is_none() && fixed.seed.is_none() && !fixed.all {
        return Ok(declared);
    }
    let mut manifest = match declared {
        Some(manifest) => manifest,
        None => detect(workbook)?,
    };
    manifest.locale = fixed.locale.or(manifest.locale);
    manifest.seed = fixed.seed.or(manifest.seed);
    manifest.all |= fixed.all;
    Ok(Some(manifest))
}

fn compile_command(args: CompileArgs) -> Result<(), Failure> {
    let CompileArgs {
        book,
        output,
        manifest,
        embed_book: embed,
        target,
        payload,
        now,
        seed,
        locale,
        all,
    } = args;
    let (mut workbook, original) = read_book_file(&book)?;
    let declared = match &manifest {
        Some(path) => Some(read_manifest(path, &workbook)?),
        None => None,
    };
    let fixed = Fixed { locale, seed, all };
    let declared = choose(&workbook, declared, fixed)?;
    let compiled = compile_at(
        &mut workbook,
        declared.as_ref(),
        embed.then_some(original),
        now,
    )?;
    for warning in &compiled.report.warnings {
        eprintln!("warning: {warning}");
    }
    if let Some(warning) = compiled.report.security_warning {
        eprintln!("{}", crate::warning_line(warning));
    }
    let payload_bytes = compiled.payload.to_bytes()?;
    let bytes = if payload {
        payload_bytes
    } else {
        artifact(&runtime_for(target.as_deref())?, &payload_bytes)
    };
    write_file(&output, bytes)?;
    #[cfg(unix)]
    if !payload {
        use std::os::unix::fs::PermissionsExt;
        let wasm = read_file(&output)?.starts_with(b"\0asm");
        if !wasm {
            std::fs::set_permissions(&output, std::fs::Permissions::from_mode(0o755))
                .map_err(|error| format!("{}: {error}", output.display()))?;
        }
    }
    let counts = compiled.report.counts;
    eprintln!(
        "compiled: {} of {} cells kept, {} formulas",
        counts.kept, counts.cells, counts.formulas
    );
    Ok(())
}

/// The manifest in the file at `path`, with the names of the workbook that it uses resolved; the error names the file.
fn read_manifest(path: &Path, workbook: &Workbook) -> Result<Manifest, Failure> {
    Manifest::from_json(&read_file(path)?)
        .and_then(|manifest| manifest.resolve(workbook))
        .map_err(|error| format!("{}: {error}", path.display()).into())
}

/// `sheetrs run`: the engine that executes a book.
fn run_command(command: RunCommand) -> Result<(), Failure> {
    let RunCommand {
        book: source,
        manifest: declared,
        input,
        output,
        output_book,
        now,
        seed,
        locale,
        all,
    } = command;
    let mut args = RunArgs {
        input,
        output,
        output_book,
        now,
        seed,
        calculation: if all {
            crate::Calculation::Everything
        } else {
            crate::Calculation::Pending
        },
    };
    if carries_payload(&source)? {
        return Err(format!(
            "{} is an artifact or a payload, and `sheetrs run` executes a book (XLSX, ODS or CSV): \
             an artifact runs itself and a payload runs with `sheetrs-runtime --payload FILE`",
            source.display()
        )
        .into());
    }
    let (mut workbook, book) = read_book_file(&source)?;
    let manifest = match &declared {
        Some(path) => Some(read_manifest(path, &workbook)?),
        None => None,
    };
    let fixed = Fixed {
        locale,
        ..Fixed::default()
    };
    let manifest = choose(&workbook, manifest, fixed)?;
    let tag = manifest
        .as_ref()
        .and_then(|declared| declared.locale.clone());
    if let Some(tag) = tag {
        let locale = sheetrs_core::Locale::from_tag(&tag).map_err(|error| error.to_string())?;
        workbook.set_overrides(sheetrs_core::Overrides {
            locale: Some(locale),
            ..sheetrs_core::Overrides::default()
        });
        args.calculation = crate::Calculation::Everything;
    }
    execute_workbook(workbook, book.format, manifest, &args)
}

/// What `sheetrs lint` reports and how.
struct LintRun {
    book: PathBuf,
    format: Format,
    settings: Settings,
    now: Now,
}

/// The settings that the arguments of `sheetrs lint` and the file of settings that they name (or the one of the current
/// directory) give.
fn read_lint_arguments(args: LintArgs) -> Result<LintRun, Failure> {
    let LintArgs {
        book,
        config,
        format,
        select,
        ignore,
        severity,
        now,
    } = args;
    let list = |texts: Vec<String>| -> Vec<String> {
        texts
            .iter()
            .flat_map(|text| text.split(','))
            .map(str::trim)
            .filter(|part| !part.is_empty())
            .map(str::to_owned)
            .collect()
    };
    let (select, ignore) = (select.map(list), list(ignore));
    let path = config.or_else(|| Some(PathBuf::from(LINT_SETTINGS)).filter(|path| path.is_file()));
    let mut settings = match &path {
        Some(path) => {
            let text = std::fs::read_to_string(path)
                .map_err(|error| format!("{}: {error}", path.display()))?;
            Settings::from_toml(&text).map_err(|error| format!("{}: {error}", path.display()))?
        }
        None => Settings::default(),
    };
    // As in Ruff, a selection on the command line starts over: the ignores of the file belong to its selection.
    if select.is_some() {
        settings.select = select;
        settings.ignore = ignore;
    } else {
        settings.ignore.extend(ignore);
    }
    if let Some(severity) = severity {
        settings.severity = severity;
    }
    Ok(LintRun {
        book,
        format,
        settings,
        now: now.unwrap_or(Now::Local),
    })
}

/// `sheetrs lint`: 0 when nothing of the severities asked for is found, 1 when something is, 2 when the settings or the
/// book cannot be read (and, as in every command, when the arguments cannot).
fn lint_command(args: LintArgs) -> ExitCode {
    let run = || -> Result<bool, Failure> {
        let LintRun {
            book,
            format,
            mut settings,
            now,
        } = read_lint_arguments(args)?;
        // The properties of a file give their dates in the 1900 system, so the moment is resolved in it, once.
        let (moment, _) = now
            .clock(DateSystem::Date1900)?
            .serial(DateSystem::Date1900)?;
        settings.config.now = Clock::Fixed(moment);
        let mut linter = Linter::configured(&settings)?;
        let (workbook, _) = read_book_file(&book)?;
        let report = linter.lint(&workbook);
        let text = match format {
            Format::Text => write_text(&report, &workbook),
            Format::Json => write_json(&report, &workbook),
            Format::Sarif => write_sarif(
                &report,
                &workbook,
                &linter.rule_ids(),
                &book.to_string_lossy(),
            ),
        };
        print!("{text}");
        Ok(!report.violations().is_empty())
    };
    match run() {
        Ok(false) => ExitCode::SUCCESS,
        Ok(true) => ExitCode::from(1),
        Err(error) => {
            eprintln!("error: {error}");
            ExitCode::from(2)
        }
    }
}

/// Runs the command that the arguments of the process name.
#[must_use]
pub fn main() -> ExitCode {
    let cli = Cli::try_parse().unwrap_or_else(|error| error.exit());
    match cli.command {
        Command::Manifest(args) => finish(write_manifest(&args)),
        Command::Compile(args) => finish(compile_command(args)),
        Command::Run(args) => finish(run_command(args)),
        Command::Lint(args) => lint_command(args),
    }
}

#[cfg(test)]
mod tests {
    use clap::Parser;
    use sheetrs_compile::Now;

    use super::{Cli, Command, read_lint_arguments};

    /// The moment that `lint` reads from `book.xlsx` with the `extra` arguments.
    fn moment(extra: &[&str]) -> Now {
        let arguments = ["sheetrs", "lint", "book.xlsx"]
            .into_iter()
            .chain(extra.iter().copied());
        let Command::Lint(args) = Cli::try_parse_from(arguments).expect("arguments").command else {
            panic!("not a lint");
        };
        read_lint_arguments(args).expect("settings").now
    }

    #[test]
    fn the_moment_of_a_lint_is_the_local_clock_without_now() {
        assert_eq!(moment(&[]), Now::Local);
    }

    #[test]
    fn now_utc_is_the_utc_clock_of_a_lint() {
        assert_eq!(moment(&["--now", "utc"]), Now::Utc);
    }

    #[test]
    fn now_with_a_serial_is_that_serial_of_a_lint() {
        assert_eq!(moment(&["--now", "46360.5"]), Now::Serial(46_360.5));
    }

    #[test]
    fn now_with_a_timestamp_is_that_timestamp_of_a_lint() {
        assert_eq!(
            moment(&["--now", "2026-12-04T10:00:00"]),
            "2026-12-04T10:00:00".parse().expect("timestamp")
        );
    }
}
