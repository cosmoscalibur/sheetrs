//! The commands of `sheetrs`.

use std::path::{Path, PathBuf};
use std::process::ExitCode;

use sheetrs_compile::{Clock, Manifest, Now, artifact, compile_at, detect};
use sheetrs_core::{DateSystem, Workbook};
use sheetrs_lint::output::{Format, write_json, write_sarif, write_text};
use sheetrs_lint::{Linter, Settings, Severity};

use crate::{
    Failure, HelpRequest, RunArgs, carries_payload, execute_workbook, finish, help_request,
    read_book_file, read_file, usage_error, write_file,
};

const MANIFEST_SYNOPSIS: &str = "  sheetrs manifest <book> [-o manifest.json|-]";
const COMPILE_SYNOPSIS: &str = "  sheetrs compile <book> -o <artifact> [--manifest m.json] [--embed-book]
                  [--target <triple>] [--runtime <path>] [--payload-only] [--now MOMENT] [--seed N] [--locale TAG] [--all]";
const RUN_SYNOPSIS: &str = "  sheetrs run <book> [--manifest m.json] [--input FILE|-] [--output FILE|-] [--output-book FILE]
              [--now MOMENT] [--seed N] [--locale TAG] [--report] [--all]";
const LINT_SYNOPSIS: &str = "  sheetrs lint <book> [--config FILE] [--format text|json|sarif] [--select RULES] [--ignore RULES]
               [--severity risk|weakness|observation] [--now MOMENT]";

const MOMENT_NOTE: &str = "MOMENT is what TODAY and NOW give (and the moment that `lint` takes as the present): local (the default), utc, an
offset from UTC such as +05:30, a timestamp such as 2026-11-27T14:30:00 (its offset, if any, is ignored) or a serial
date. A clock is read in each call; a timestamp or a serial date gives that moment in every call.";

const RUN_NOTE: &str = "`--output-book` writes the format of the book it comes from and refuses another extension.

`run` executes a book. An artifact runs itself (`./artifact [--input FILE|-] ...`) and a payload runs with
`sheetrs-runtime --payload FILE`.";

/// The failure of a command line of `command` that says `cause`.
fn fail(command: &str, cause: impl std::fmt::Display) -> Failure {
    usage_error(cause, &usage(Some(command)))
}

/// The usage of `command`, or of the whole program when it is `None`.
fn usage(command: Option<&str>) -> String {
    let (synopsis, notes): (String, Vec<&str>) = match command {
        Some("manifest") => (MANIFEST_SYNOPSIS.to_owned(), vec![]),
        Some("compile") => (COMPILE_SYNOPSIS.to_owned(), vec![MOMENT_NOTE]),
        Some("run") => (RUN_SYNOPSIS.to_owned(), vec![MOMENT_NOTE, RUN_NOTE]),
        Some("lint") => (LINT_SYNOPSIS.to_owned(), vec![MOMENT_NOTE]),
        _ => (
            [
                MANIFEST_SYNOPSIS,
                COMPILE_SYNOPSIS,
                RUN_SYNOPSIS,
                LINT_SYNOPSIS,
            ]
            .join("\n"),
            vec![
                MOMENT_NOTE,
                RUN_NOTE,
                "`sheetrs <command> --help` gives the usage of one command.",
            ],
        ),
    };
    format!("usage:\n{synopsis}\n\n{}", notes.join("\n\n"))
}

/// The file of settings of the linter that `sheetrs lint` reads from the current directory when `--config` is not
/// given.
const LINT_SETTINGS: &str = "sheetrs-lint.toml";

fn write_manifest(arguments: Vec<String>) -> Result<(), Failure> {
    let (mut book, mut output) = (None, None);
    let mut values = arguments.into_iter();
    while let Some(name) = values.next() {
        match name.as_str() {
            "--help" | "-h" => return Err(help_request(&usage(Some("manifest")))),
            "-o" | "--output" => {
                output = Some(
                    values
                        .next()
                        .ok_or_else(|| fail("manifest", "-o needs a path"))?,
                );
            }
            _ if book.is_none() && !name.starts_with('-') => book = Some(PathBuf::from(name)),
            _ => return Err(fail("manifest", format!("{name} is not an option"))),
        }
    }
    let book = book.ok_or_else(|| fail("manifest", "manifest needs a book"))?;
    let (workbook, _) = read_book_file(&book)?;
    let text = detect(&workbook)?.to_json()?;
    match output.as_deref() {
        None | Some("-") => print!("{text}"),
        Some(path) => write_file(Path::new(path), text)?,
    }
    Ok(())
}

/// The program that an artifact is made of, for the target.
fn runtime_for(explicit: Option<&Path>, target: Option<&str>) -> Result<Vec<u8>, Failure> {
    if let Some(path) = explicit {
        return read_file(path);
    }
    let wasm = target.is_some_and(|triple| triple.starts_with("wasm32"));
    let windows = target.map_or(cfg!(windows), |triple| triple.contains("windows"));
    let file = if wasm {
        "sheetrs-runtime.wasm"
    } else if windows {
        "sheetrs-runtime.exe"
    } else {
        "sheetrs-runtime"
    };
    let mut places = Vec::new();
    if let Some(triple) = target
        && let Some(directory) = std::env::var_os("SHEETRS_RUNTIME_DIR")
    {
        places.push(PathBuf::from(directory).join(triple).join(file));
    }
    let own_kind = target.is_none_or(|triple| {
        let (arch, system) = (std::env::consts::ARCH, std::env::consts::OS);
        triple.starts_with(arch) && triple.contains(system.replace("macos", "darwin").as_str())
    });
    if own_kind
        && let Ok(own) = std::env::current_exe()
        && let Some(directory) = own.parent()
    {
        places.push(directory.join(file));
    }
    for place in &places {
        if place.is_file() {
            return read_file(place);
        }
    }
    let triple = target.unwrap_or("the machine");
    Err(format!(
        "no runtime for {triple}: build it with `cargo build --release -p sheetrs-cli --bin sheetrs-runtime{}` \
         and pass it with --runtime (or put it at $SHEETRS_RUNTIME_DIR/<triple>/{file})",
        target.map_or_else(String::new, |triple| format!(" --target {triple}"))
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

fn compile_command(arguments: Vec<String>) -> Result<(), Failure> {
    let (mut book, mut output, mut manifest, mut target, mut runtime) =
        (None, None, None, None, None);
    let (mut embed, mut payload_only) = (false, false);
    let mut locale: Option<String> = None;
    let (mut now, mut seed, mut all) = (None, None, false);
    let mut values = arguments.into_iter();
    while let Some(name) = values.next() {
        let mut value = |flag: &str| {
            values
                .next()
                .ok_or_else(|| fail("compile", format!("{flag} needs a value")))
        };
        match name.as_str() {
            "--help" | "-h" => return Err(help_request(&usage(Some("compile")))),
            "-o" | "--output" => output = Some(PathBuf::from(value(&name)?)),
            "--manifest" => manifest = Some(PathBuf::from(value(&name)?)),
            "--target" => target = Some(value(&name)?),
            "--runtime" => runtime = Some(PathBuf::from(value(&name)?)),
            "--embed-book" => embed = true,
            "--payload-only" => payload_only = true,
            "--locale" => locale = Some(value(&name)?),
            "--seed" => {
                seed = Some(
                    value(&name)?
                        .parse()
                        .map_err(|_| fail("compile", "--seed is a number"))?,
                );
            }
            "--all" => all = true,
            "--now" => {
                now = Some(
                    value(&name)?
                        .parse()
                        .map_err(|error: sheetrs_compile::Error| fail("compile", error))?,
                );
            }
            _ if book.is_none() && !name.starts_with('-') => book = Some(PathBuf::from(name)),
            _ => return Err(fail("compile", format!("{name} is not an option"))),
        }
    }
    let (book, output) = (
        book.ok_or_else(|| fail("compile", "compile needs a book"))?,
        output.ok_or_else(|| fail("compile", "compile needs -o <artifact>"))?,
    );
    let (mut workbook, original) = read_book_file(&book)?;
    let declared = match &manifest {
        Some(path) => Some(read_manifest(path)?),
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
    let payload = compiled.payload.to_bytes()?;
    let bytes = if payload_only {
        payload
    } else {
        artifact(
            &runtime_for(runtime.as_deref(), target.as_deref())?,
            &payload,
        )
    };
    write_file(&output, bytes)?;
    #[cfg(unix)]
    if !payload_only {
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

/// The manifest in the file at `path`; the error names the file.
fn read_manifest(path: &Path) -> Result<Manifest, Failure> {
    Manifest::from_json(&read_file(path)?)
        .map_err(|error| format!("{}: {error}", path.display()).into())
}

/// `sheetrs run`: the engine that executes a book.
fn run_command(arguments: Vec<String>) -> Result<(), Failure> {
    let mut source = None;
    let mut declared = None;
    let mut locale: Option<String> = None;
    let mut args = RunArgs::default();
    let mut values = arguments.into_iter();
    while let Some(name) = values.next() {
        match name.as_str() {
            "--help" | "-h" => return Err(help_request(&usage(Some("run")))),
            "--manifest" => {
                declared = Some(PathBuf::from(
                    values
                        .next()
                        .ok_or_else(|| fail("run", "--manifest needs a value"))?,
                ));
            }
            "--locale" => {
                locale = Some(
                    values
                        .next()
                        .ok_or_else(|| fail("run", "--locale needs a value"))?,
                );
            }
            _ if args
                .engine_flag(&name, &mut values)
                .map_err(|error| fail("run", error))? => {}
            _ if source.is_none() && !name.starts_with('-') => source = Some(PathBuf::from(name)),
            _ => return Err(fail("run", format!("{name} is not an option"))),
        }
    }
    let source = source.ok_or_else(|| fail("run", "run needs a book"))?;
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
        Some(path) => Some(read_manifest(path)?),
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

/// Reads the arguments of `sheetrs lint` and the file of settings that they name, or the one of the current
/// directory.
fn read_lint_arguments(arguments: Vec<String>) -> Result<LintRun, Failure> {
    let (mut book, mut config, mut format) = (None, None, Format::Text);
    let (mut select, mut ignore, mut severity, mut now) = (None, Vec::new(), None, Now::Local);
    let list = |text: String| -> Vec<String> {
        text.split(',')
            .map(str::trim)
            .filter(|part| !part.is_empty())
            .map(str::to_owned)
            .collect()
    };
    let mut values = arguments.into_iter();
    while let Some(name) = values.next() {
        let mut value = |flag: &str| {
            values
                .next()
                .ok_or_else(|| fail("lint", format!("{flag} needs a value")))
        };
        match name.as_str() {
            "--help" | "-h" => return Err(help_request(&usage(Some("lint")))),
            "--config" => config = Some(PathBuf::from(value(&name)?)),
            "--format" => {
                format = Format::of_name(&value(&name)?)
                    .ok_or_else(|| fail("lint", "--format is one of text, json or sarif"))?;
            }
            "--select" => select
                .get_or_insert_with(Vec::new)
                .extend(list(value(&name)?)),
            "--ignore" => ignore.extend(list(value(&name)?)),
            "--severity" => {
                severity = Some(Severity::of_name(&value(&name)?).ok_or_else(|| {
                    fail("lint", "--severity is one of risk, weakness or observation")
                })?);
            }
            "--now" => {
                now = value(&name)?
                    .parse()
                    .map_err(|error: sheetrs_compile::Error| fail("lint", error))?;
            }
            _ if book.is_none() && !name.starts_with('-') => book = Some(PathBuf::from(name)),
            _ if !name.starts_with('-') => {
                return Err(fail("lint", format!("{name}: lint takes one book")));
            }
            _ => return Err(fail("lint", format!("{name} is not an option"))),
        }
    }
    let book = book.ok_or_else(|| fail("lint", "lint needs a book"))?;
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
        now,
    })
}

/// `sheetrs lint`: 0 when nothing of the severities asked for is found, 1 when something is, 2 when the arguments,
/// the settings or the book cannot be read.
fn lint_command(arguments: Vec<String>) -> ExitCode {
    let run = || -> Result<bool, Failure> {
        let LintRun {
            book,
            format,
            mut settings,
            now,
        } = read_lint_arguments(arguments)?;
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
        Err(error) if error.is::<HelpRequest>() => finish(Err(error)),
        Err(error) => {
            eprintln!("error: {error}");
            ExitCode::from(2)
        }
    }
}

/// Runs the command that the arguments of the process name.
#[must_use]
pub fn main() -> ExitCode {
    let mut arguments: Vec<String> = std::env::args().skip(1).collect();
    if arguments.is_empty() {
        eprintln!("{}", usage(None));
        return ExitCode::from(2);
    }
    let command = arguments.remove(0);
    let result = match command.as_str() {
        "manifest" => write_manifest(arguments),
        "compile" => compile_command(arguments),
        "run" => run_command(arguments),
        "lint" => return lint_command(arguments),
        "--help" | "-h" | "help" => {
            let named = arguments.first().map(String::as_str);
            println!("{}", usage(named));
            Ok(())
        }
        other => Err(usage_error(
            format!("{other} is not a command"),
            &usage(None),
        )),
    };
    finish(result)
}

#[cfg(test)]
mod tests {
    use sheetrs_compile::Now;

    use super::read_lint_arguments;

    /// The moment that `lint` reads from `book.xlsx` with the `extra` arguments.
    fn moment(extra: &[&str]) -> Now {
        read_lint_arguments(
            ["book.xlsx"]
                .into_iter()
                .chain(extra.iter().copied())
                .map(str::to_owned)
                .collect(),
        )
        .expect("arguments")
        .now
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
