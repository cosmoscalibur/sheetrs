//! The commands of `sheetrs`.

use std::path::{Path, PathBuf};
use std::process::ExitCode;

use sheetrs_compile::{
    Clock, LOCAL_CLOCK_WARNING, Manifest, Now, artifact, compile, compile_at, detect,
};
use sheetrs_core::{DateSystem, Workbook};
use sheetrs_lint::output::{Format, write_json, write_sarif, write_text};
use sheetrs_lint::{Linter, Settings, Severity};

use crate::{Failure, RunArgs, execute, execute_uncompiled, payload_in, read_book_file};

const USAGE: &str = "usage:
  sheetrs manifest <book> [-o manifest.json|-]
  sheetrs compile <book> -o <artifact> [--manifest m.json] [--embed-book]
                  [--target <triple>] [--runtime <path>] [--payload-only] [--now MOMENT] [--locale TAG]
  sheetrs run <artifact|payload|book> [--input FILE|-] [--output FILE|-]
              [--output-book FILE.xlsx|.ods|.csv] [--now MOMENT]
              [--seed N] [--manifest] [--template] [--uncompiled [--manifest-file FILE]] [--locale TAG] [--report] [--all]
  sheetrs lint <book> [--config FILE] [--format text|json|sarif] [--select RULES] [--ignore RULES]
               [--severity risk|weakness|observation] [--now MOMENT]

MOMENT is what TODAY and NOW give (and the moment that `lint` takes as the present): local (the default), utc, an
offset from UTC such as +05:30, a timestamp such as 2026-11-27T14:30:00 (its offset, if any, is ignored) or a serial
date. A clock is read in each call; a timestamp or a serial date gives that moment in every call.";

/// The file of settings of the linter that `sheetrs lint` reads from the current directory when `--config` is not
/// given.
const LINT_SETTINGS: &str = "sheetrs-lint.toml";

fn write_manifest(arguments: Vec<String>) -> Result<(), Failure> {
    let (mut book, mut output) = (None, None);
    let mut values = arguments.into_iter();
    while let Some(name) = values.next() {
        match name.as_str() {
            "-o" | "--output" => output = Some(values.next().ok_or("-o needs a path")?),
            _ if book.is_none() && !name.starts_with('-') => book = Some(PathBuf::from(name)),
            _ => return Err(format!("{name} is not an option\n{USAGE}").into()),
        }
    }
    let book = book.ok_or(USAGE)?;
    let (workbook, _) = read_book_file(&book)?;
    let text = detect(&workbook)?.to_json()?;
    match output.as_deref() {
        None | Some("-") => print!("{text}"),
        Some(path) => std::fs::write(path, text)?,
    }
    Ok(())
}

/// The program that an artifact is made of, for the target.
fn runtime_for(explicit: Option<&Path>, target: Option<&str>) -> Result<Vec<u8>, Failure> {
    if let Some(path) = explicit {
        return Ok(std::fs::read(path)?);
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
            return Ok(std::fs::read(place)?);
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

/// The manifest with the locale of `--locale` laid over it: the one that is read or detected. `None` when no locale is
/// chosen and nothing is declared.
fn choose(
    workbook: &Workbook,
    declared: Option<Manifest>,
    locale: Option<String>,
) -> Result<Option<Manifest>, Failure> {
    let Some(locale) = locale else {
        return Ok(declared);
    };
    let mut manifest = match declared {
        Some(manifest) => manifest,
        None => detect(workbook)?,
    };
    manifest.locale = Some(locale);
    Ok(Some(manifest))
}

fn compile_command(arguments: Vec<String>) -> Result<(), Failure> {
    let (mut book, mut output, mut manifest, mut target, mut runtime) =
        (None, None, None, None, None);
    let (mut embed, mut payload_only) = (false, false);
    let mut locale: Option<String> = None;
    let mut now = None;
    let mut values = arguments.into_iter();
    while let Some(name) = values.next() {
        let mut value = |flag: &str| values.next().ok_or_else(|| format!("{flag} needs a value"));
        match name.as_str() {
            "-o" | "--output" => output = Some(PathBuf::from(value(&name)?)),
            "--manifest" => manifest = Some(PathBuf::from(value(&name)?)),
            "--target" => target = Some(value(&name)?),
            "--runtime" => runtime = Some(PathBuf::from(value(&name)?)),
            "--embed-book" => embed = true,
            "--payload-only" => payload_only = true,
            "--locale" => locale = Some(value(&name)?),
            "--now" => now = Some(value(&name)?.parse()?),
            _ if book.is_none() && !name.starts_with('-') => book = Some(PathBuf::from(name)),
            _ => return Err(format!("{name} is not an option\n{USAGE}").into()),
        }
    }
    let (book, output) = (
        book.ok_or(USAGE)?,
        output.ok_or("compile needs -o <artifact>")?,
    );
    let (mut workbook, original) = read_book_file(&book)?;
    let declared = match &manifest {
        Some(path) => Some(Manifest::from_json(&std::fs::read(path)?)?),
        None => None,
    };
    let declared = choose(&workbook, declared, locale)?;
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
    std::fs::write(&output, bytes)?;
    #[cfg(unix)]
    if !payload_only {
        use std::os::unix::fs::PermissionsExt;
        let wasm = std::fs::read(&output)?.starts_with(b"\0asm");
        if !wasm {
            std::fs::set_permissions(&output, std::fs::Permissions::from_mode(0o755))?;
        }
    }
    let counts = compiled.report.counts;
    eprintln!(
        "compiled: {} of {} cells kept, {} formulas",
        counts.kept, counts.cells, counts.formulas
    );
    Ok(())
}

fn run_command(arguments: Vec<String>) -> Result<(), Failure> {
    let mut source = None;
    let mut uncompiled = false;
    let mut declared = None;
    let mut locale: Option<String> = None;
    let mut args = RunArgs::default();
    let mut values = arguments.into_iter();
    while let Some(name) = values.next() {
        if name == "--uncompiled" {
            uncompiled = true;
            continue;
        }
        if name == "--manifest-file" {
            declared = Some(PathBuf::from(
                values.next().ok_or("--manifest-file needs a value")?,
            ));
            continue;
        }
        if name == "--locale" {
            locale = Some(values.next().ok_or("--locale needs a value")?);
            continue;
        }
        if args.flag(&name, &mut values)? {
            continue;
        }
        if source.is_none() && !name.starts_with('-') {
            source = Some(PathBuf::from(name));
        } else {
            return Err(format!("{name} is not an option\n{USAGE}").into());
        }
    }
    let source = source.ok_or(USAGE)?;
    if declared.is_some() && !uncompiled {
        return Err("--manifest-file goes with --uncompiled".into());
    }
    if uncompiled {
        if args.output_book.is_some()
            || args.print_manifest
            || args.print_template
            || args.payload.is_some()
        {
            return Err(
                "--output-book, --manifest, --template and --payload are not part of --uncompiled"
                    .into(),
            );
        }
        let (mut workbook, _) = read_book_file(&source)?;
        let manifest = match &declared {
            Some(path) => Some(Manifest::from_json(&std::fs::read(path)?)?),
            None => None,
        };
        let manifest = choose(&workbook, manifest, locale)?;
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
        return execute_uncompiled(workbook, manifest, &args);
    }
    // An artifact or a payload runs as it is; a book is compiled in memory with its detected
    // inputs and outputs, and carries itself so that it can be written.
    let payload = if let Some(payload) = payload_in(&source)? {
        if locale.is_some() {
            return Err("--locale is chosen when the workbook is compiled".into());
        }
        payload
    } else {
        let (mut workbook, original) = read_book_file(&source)?;
        let declared = choose(&workbook, None, locale)?;
        compile(&mut workbook, declared.as_ref(), Some(original))?
            .payload
            .to_bytes()?
    };
    execute(payload, &args)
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
        let mut value = |flag: &str| values.next().ok_or_else(|| format!("{flag} needs a value"));
        match name.as_str() {
            "--config" => config = Some(PathBuf::from(value(&name)?)),
            "--format" => {
                format = Format::of_name(&value(&name)?)
                    .ok_or("--format is one of text, json or sarif")?;
            }
            "--select" => select
                .get_or_insert_with(Vec::new)
                .extend(list(value(&name)?)),
            "--ignore" => ignore.extend(list(value(&name)?)),
            "--severity" => {
                severity = Some(
                    Severity::of_name(&value(&name)?)
                        .ok_or("--severity is one of risk, weakness or observation")?,
                );
            }
            "--now" => now = value(&name)?.parse()?,
            _ if book.is_none() && !name.starts_with('-') => book = Some(PathBuf::from(name)),
            _ if !name.starts_with('-') => {
                return Err(format!("{name}: lint takes one book\n{USAGE}").into());
            }
            _ => return Err(format!("{name} is not an option\n{USAGE}").into()),
        }
    }
    let book = book.ok_or(USAGE)?;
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
        let (moment, fell_to_utc) = now
            .clock(DateSystem::Date1900)?
            .serial(DateSystem::Date1900)?;
        if fell_to_utc {
            eprintln!("warning: {LOCAL_CLOCK_WARNING}");
        }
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
    let mut arguments: Vec<String> = std::env::args().skip(1).collect();
    if arguments.is_empty() {
        eprintln!("{USAGE}");
        return ExitCode::from(2);
    }
    let command = arguments.remove(0);
    let result = match command.as_str() {
        "manifest" => write_manifest(arguments),
        "compile" => compile_command(arguments),
        "run" => run_command(arguments),
        "lint" => return lint_command(arguments),
        "--help" | "-h" | "help" => {
            println!("{USAGE}");
            Ok(())
        }
        other => {
            eprintln!("{other} is not a command\n{USAGE}");
            return ExitCode::from(2);
        }
    };
    match result {
        Ok(()) => ExitCode::SUCCESS,
        Err(error) => {
            eprintln!("error: {error}");
            ExitCode::FAILURE
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_compile::Now;

    use super::read_lint_arguments;

    #[test]
    fn the_moment_of_a_lint_is_the_local_clock_unless_now_gives_another() {
        let arguments = |extra: &[&str]| {
            read_lint_arguments(
                ["book.xlsx"]
                    .into_iter()
                    .chain(extra.iter().copied())
                    .map(str::to_owned)
                    .collect(),
            )
            .expect("arguments")
            .now
        };
        assert_eq!(arguments(&[]), Now::Local);
        assert_eq!(arguments(&["--now", "utc"]), Now::Utc);
        assert_eq!(arguments(&["--now", "46360.5"]), Now::Serial(46_360.5));
        assert_eq!(
            arguments(&["--now", "2026-12-04T10:00:00"]),
            "2026-12-04T10:00:00".parse().expect("timestamp")
        );
    }
}
