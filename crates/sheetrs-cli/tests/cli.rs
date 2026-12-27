//! The commands, run as the processes they are.
#![cfg(not(target_family = "wasm"))]

use std::path::Path;
use std::process::{Command, Output, Stdio};

use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};

mod scratch;

use scratch::Directory;

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn directory(name: &str) -> Result<Directory, Box<dyn std::error::Error>> {
    Ok(Directory::new(name)?)
}

fn book(path: &Path) -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("Model");
    let cell = |value: Value, formula: Option<&str>| Cell {
        value,
        formula: formula.map(|text| Formula::Text(text.to_owned())),
        stale: false,
    };
    builder.set(CellPos { row: 0, col: 0 }, &cell(Value::Number(2.0), None))?;
    builder.set(CellPos { row: 1, col: 0 }, &cell(Value::Number(3.0), None))?;
    builder.set(
        CellPos { row: 0, col: 1 },
        &cell(Value::Number(0.0), Some("A1*A2")),
    )?;
    builder.set(
        CellPos { row: 5, col: 5 },
        &cell(Value::Text("label".into()), None),
    )?;
    builder.finish();
    sheetrs_xlsx::write(&workbook, std::fs::File::create(path)?)?;
    Ok(())
}

fn sheetrs(arguments: &[&str]) -> Result<Output, Box<dyn std::error::Error>> {
    Ok(Command::new(env!("CARGO_BIN_EXE_sheetrs"))
        .args(arguments)
        .output()?)
}

/// Runs `sheetrs` on a system whose time zone is `zone`, a POSIX `TZ` rule such as `XXX-14` (14 hours east of UTC).
fn sheetrs_in(zone: &str, arguments: &[&str]) -> Result<Output, Box<dyn std::error::Error>> {
    Ok(Command::new(env!("CARGO_BIN_EXE_sheetrs"))
        .args(arguments)
        .env("TZ", zone)
        .output()?)
}

/// Runs `sheetrs-runtime` on a system whose time zone is `zone`.
fn runtime_in(zone: &str, arguments: &[&str]) -> Result<Output, Box<dyn std::error::Error>> {
    Ok(Command::new(env!("CARGO_BIN_EXE_sheetrs-runtime"))
        .args(arguments)
        .env("TZ", zone)
        .output()?)
}

fn ok(output: &Output) -> String {
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    String::from_utf8_lossy(&output.stdout).into_owned()
}

/// Runs `command` with `input` on its standard input.
fn with_stdin(command: &mut Command, input: &[u8]) -> Result<Output, Box<dyn std::error::Error>> {
    let mut child = command
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()?;
    std::io::Write::write_all(&mut child.stdin.take().expect("stdin"), input)?;
    Ok(child.wait_with_output()?)
}

#[test]
fn compile_prunes_what_no_formula_reads() -> TestResult {
    let dir = directory("prune")?;
    let (xlsx, out) = (dir.join("model.xlsx"), dir.join("out.bin"));
    book(&xlsx)?;
    let (xlsx_arg, out_arg) = (xlsx.to_str().expect("path"), out.to_str().expect("path"));
    let done = sheetrs(&["compile", xlsx_arg, "--payload", "-o", out_arg])?;
    ok(&done);
    // The label that no formula reads goes: 3 of the 4 cells stay.
    let text = String::from_utf8_lossy(&done.stderr);
    assert!(text.contains("3 of 4 cells kept"), "{text}");
    Ok(())
}

/// `compile` with the flag `--prune` of the model in `dir`, and the path where it would write the payload.
fn compile_with_prune(
    dir: &Directory,
) -> Result<(Output, std::path::PathBuf), Box<dyn std::error::Error>> {
    let (xlsx, out) = (dir.join("model.xlsx"), dir.join("out.bin"));
    book(&xlsx)?;
    let refused = sheetrs(&[
        "compile",
        xlsx.to_str().expect("path"),
        "--prune",
        "--payload",
        "-o",
        out.to_str().expect("path"),
    ])?;
    Ok((refused, out))
}

#[test]
fn compile_refuses_the_prune_flag() -> TestResult {
    let dir = directory("prune-flag")?;
    let (refused, _) = compile_with_prune(&dir)?;
    assert_eq!(refused.status.code(), Some(2));
    Ok(())
}

#[test]
fn compile_says_that_the_prune_flag_is_not_an_option() -> TestResult {
    let dir = directory("prune-flag-message")?;
    let (refused, _) = compile_with_prune(&dir)?;
    assert!(String::from_utf8_lossy(&refused.stderr).contains("unexpected argument '--prune'"));
    Ok(())
}

#[test]
fn compile_writes_no_payload_when_it_refuses_the_prune_flag() -> TestResult {
    let dir = directory("prune-flag-output")?;
    let (_, out) = compile_with_prune(&dir)?;
    assert!(!out.exists());
    Ok(())
}

/// A workbook whose only formula is `TODAY()`.
fn today_book(path: &Path) -> TestResult {
    today_book_of(path, sheetrs_core::DateSystem::Date1900)
}

/// A workbook of `date_system` whose only formula is `TODAY()`.
fn today_book_of(path: &Path, date_system: sheetrs_core::DateSystem) -> TestResult {
    let mut workbook = Workbook::new();
    workbook.set_date_system(date_system);
    let mut builder = workbook.sheet_builder("T");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(0.0),
            formula: Some(Formula::Text("TODAY()".to_owned())),
            stale: true,
        },
    )?;
    builder.finish();
    sheetrs_xlsx::write(&workbook, std::fs::File::create(path)?)?;
    Ok(())
}

/// The serial date of the day that is `offset` minutes east of UTC now.
fn today(offset: i64) -> Result<f64, Box<dyn std::error::Error>> {
    let seconds = i64::try_from(
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)?
            .as_secs(),
    )?;
    Ok(f64::from(i32::try_from(
        (seconds + offset * 60).div_euclid(86_400) + 25_569,
    )?))
}

/// The value of `T!A1` in the outputs that a command prints.
fn today_of(output: &Output) -> Result<f64, Box<dyn std::error::Error>> {
    let value: serde_json::Value = serde_json::from_str(&ok(output))?;
    Ok(value["outputs"]["T!A1"].as_f64().expect("a number"))
}

/// The value of `T!A1` that `sheetrs run` prints on a system whose time zone is `zone`.
fn run_today(zone: &str, arguments: &[&str]) -> Result<f64, Box<dyn std::error::Error>> {
    today_of(&sheetrs_in(zone, arguments)?)
}

/// The value of `T!A1` that the runtime prints for the payload at `payload`, on a system whose time zone is `zone`.
fn payload_today(
    zone: &str,
    payload: &str,
    arguments: &[&str],
) -> Result<f64, Box<dyn std::error::Error>> {
    let mut all = vec!["--payload", payload];
    all.extend(arguments);
    today_of(&runtime_in(zone, &all)?)
}

/// The day that is `offset` minutes east of UTC now, between the readings before and after `read`.
fn is_today(
    offset: i64,
    read: impl FnOnce() -> Result<f64, Box<dyn std::error::Error>>,
) -> TestResult {
    let before = today(offset)?;
    let got = read()?;
    assert!((before..=today(offset)?).contains(&got), "{got}");
    Ok(())
}

/// A system 14 hours east of UTC, as a POSIX `TZ` rule.
const EAST: &str = "XXX-14";
/// A system 12 hours west of UTC, as a POSIX `TZ` rule.
const WEST: &str = "XXX12";

/// The path, in `dir`, of a workbook of the 1904 date system whose only formula is `TODAY()`.
fn today_book_1904(dir: &Directory) -> Result<String, Box<dyn std::error::Error>> {
    let book = dir.join("today-1904.xlsx");
    today_book_of(&book, sheetrs_core::DateSystem::Date1904)?;
    Ok(book.to_str().expect("path").to_owned())
}

/// The path, in `dir`, of a workbook whose only formula is `TODAY()`.
fn today_book_in(dir: &Directory) -> Result<String, Box<dyn std::error::Error>> {
    let book = dir.join("today.xlsx");
    today_book(&book)?;
    Ok(book.to_str().expect("path").to_owned())
}

/// Compiles `book` to a payload named `name` in `dir` on a system of the zone `EAST`, with `now` when it is given, and
/// returns the path of the payload.
fn compile_today(
    dir: &Directory,
    book: &str,
    name: &str,
    now: Option<&str>,
) -> Result<String, Box<dyn std::error::Error>> {
    let payload = dir.join(format!("{name}.payload"));
    let payload_arg = payload.to_str().expect("path").to_owned();
    let mut arguments = vec!["compile", book, "--payload", "-o", &payload_arg];
    if let Some(now) = now {
        arguments.extend(["--now", now]);
    }
    ok(&sheetrs_in(EAST, &arguments)?);
    Ok(payload_arg)
}

/// The value of `T!A1` that `sheetrs run` prints for `book` in `zone`, with `now` when it is given.
fn run_today_now(
    zone: &str,
    book: &str,
    now: Option<&str>,
) -> Result<f64, Box<dyn std::error::Error>> {
    let mut arguments = vec!["run", book];
    if let Some(now) = now {
        arguments.extend(["--now", now]);
    }
    run_today(zone, &arguments)
}

/// A timestamp given to `run --now` is a day of the date system of the workbook: the same moment is 1462 days earlier
/// in a workbook of the 1904 system.
#[test]
fn a_timestamp_given_to_run_is_a_day_of_the_date_system_of_the_workbook() -> TestResult {
    let dir = directory("now-1904-timestamp")?;
    let book = today_book_1904(&dir)?;
    for now in ["2023-03-15T12:00", "2023-03-15T23:00:00-05:00"] {
        assert_eq!(
            run_today_now("XXX0", &book, Some(now))?,
            45_000.0 - 1462.0,
            "{now}"
        );
    }
    Ok(())
}

/// A serial given to `run --now` is the serial that the workbook has, in whichever date system it is.
#[test]
fn a_serial_given_to_run_is_the_serial_of_the_workbook() -> TestResult {
    let dir = directory("now-1904-serial")?;
    let book = today_book_1904(&dir)?;
    assert_eq!(run_today_now("XXX0", &book, Some("43538.5"))?, 43_538.0);
    Ok(())
}

#[test]
fn a_timestamp_given_to_compile_is_a_day_of_the_date_system_of_the_workbook() -> TestResult {
    let dir = directory("now-1904-compile")?;
    let book = today_book_1904(&dir)?;
    let payload = compile_today(&dir, &book, "today-1904", Some("2023-03-15T12:00"))?;
    assert_eq!(payload_today("XXX0", &payload, &[])?, 45_000.0 - 1462.0);
    Ok(())
}

/// With no `--now` the clock is the local one of the system that runs.
#[test]
fn run_without_now_reads_the_local_clock_of_the_system() -> TestResult {
    let dir = directory("now-default")?;
    let book = today_book_in(&dir)?;
    is_today(840, || run_today_now(EAST, &book, None))?;
    is_today(-720, || run_today_now(WEST, &book, None))
}

#[test]
fn now_local_reads_the_local_clock_of_the_system() -> TestResult {
    let dir = directory("now-local")?;
    let book = today_book_in(&dir)?;
    is_today(840, || run_today_now(EAST, &book, Some("local")))
}

#[test]
fn now_utc_reads_the_clock_of_utc_whatever_the_zone_of_the_system() -> TestResult {
    let dir = directory("now-utc")?;
    let book = today_book_in(&dir)?;
    is_today(0, || run_today_now(EAST, &book, Some("utc")))?;
    is_today(0, || run_today_now(WEST, &book, Some("utc")))
}

#[test]
fn now_with_an_offset_reads_the_clock_of_that_offset_whatever_the_zone_of_the_system() -> TestResult
{
    let dir = directory("now-offset")?;
    let book = today_book_in(&dir)?;
    is_today(330, || run_today_now(WEST, &book, Some("+05:30")))?;
    is_today(-180, || run_today_now(EAST, &book, Some("-03:00")))
}

/// A timestamp is the date and the time that it writes, whatever its offset and the zone of the system, and a serial
/// is its day.
#[test]
fn now_with_a_timestamp_or_a_serial_is_that_moment_whatever_the_zone_of_the_system() -> TestResult {
    let dir = directory("now-moment")?;
    let book = today_book_in(&dir)?;
    for now in ["45000.5", "2023-03-15T12:00", "2023-03-15T23:00:00-05:00"] {
        assert_eq!(run_today_now(EAST, &book, Some(now))?, 45_000.0, "{now}");
    }
    Ok(())
}

/// A clock compiled in is read again in each run, in the zone where it runs: the local one in that zone.
#[test]
fn a_compiled_local_clock_is_read_in_the_zone_of_each_run() -> TestResult {
    let dir = directory("now-compiled-local")?;
    let book = today_book_in(&dir)?;
    let local = compile_today(&dir, &book, "local", None)?;
    is_today(-720, || payload_today(WEST, &local, &[]))
}

#[test]
fn a_compiled_utc_clock_is_read_in_utc_in_each_run() -> TestResult {
    let dir = directory("now-compiled-utc")?;
    let book = today_book_in(&dir)?;
    let utc = compile_today(&dir, &book, "utc", Some("utc"))?;
    is_today(0, || payload_today(WEST, &utc, &[]))
}

#[test]
fn a_compiled_offset_is_read_with_that_offset_in_each_run() -> TestResult {
    let dir = directory("now-compiled-offset")?;
    let book = today_book_in(&dir)?;
    let offset = compile_today(&dir, &book, "offset", Some("+05:30"))?;
    is_today(330, || payload_today(WEST, &offset, &[]))
}

#[test]
fn a_compiled_timestamp_is_the_moment_of_every_run() -> TestResult {
    let dir = directory("now-compiled-stamp")?;
    let book = today_book_in(&dir)?;
    let stamp = compile_today(&dir, &book, "stamp", Some("2023-03-15T23:00:00-05:00"))?;
    assert_eq!(payload_today(WEST, &stamp, &[])?, 45_000.0);
    Ok(())
}

#[test]
fn a_compiled_serial_date_is_the_moment_of_every_run() -> TestResult {
    let dir = directory("now-compiled-serial")?;
    let book = today_book_in(&dir)?;
    let serial = compile_today(&dir, &book, "serial", Some("50000.5"))?;
    assert_eq!(payload_today(WEST, &serial, &[])?, 50_000.0);
    Ok(())
}

/// What a payload or an artifact takes is fixed by its compilation: the options of the calculation are not its own.
#[test]
fn the_options_that_the_compilation_fixes_are_not_options_of_a_payload() -> TestResult {
    let dir = directory("payload-fixed-options")?;
    let book = today_book_in(&dir)?;
    let payload = compile_today(&dir, &book, "fixed", None)?;
    for option in ["--now", "--seed", "--all", "--template"] {
        let refused = runtime_in(WEST, &["--payload", &payload, option])?;
        assert_eq!(refused.status.code(), Some(2), "{option}");
    }
    Ok(())
}

/// The manifest of a payload states the `--now` that was given to compile it.
#[test]
fn the_manifest_of_a_payload_states_the_now_it_was_compiled_with() -> TestResult {
    let dir = directory("now-compiled-manifest")?;
    let book = today_book_in(&dir)?;
    let manifest = |now: &str| -> Result<String, Box<dyn std::error::Error>> {
        let payload = compile_today(&dir, &book, "stated", Some(now))?;
        Ok(ok(&runtime_in(
            WEST,
            &["--payload", &payload, "--manifest"],
        )?))
    };
    for (given, stated) in [
        ("utc", r#""now": "utc""#),
        ("+05:30", r#""now": "+05:30""#),
        (
            "2023-03-15T23:00:00-05:00",
            r#""now": "2023-03-15T23:00:00""#,
        ),
        ("50000.5", r#""now": 50000.5"#),
    ] {
        assert!(manifest(given)?.contains(stated), "{given}");
    }
    Ok(())
}

#[test]
fn the_manifest_of_a_payload_compiled_without_now_states_none() -> TestResult {
    let dir = directory("now-compiled-no-manifest")?;
    let book = today_book_in(&dir)?;
    let local = compile_today(&dir, &book, "local", None)?;
    let manifest = ok(&runtime_in(WEST, &["--payload", &local, "--manifest"])?);
    assert!(!manifest.contains("now"), "{manifest}");
    Ok(())
}

/// The arguments of a compilation of the `TODAY()` book in `dir` for WebAssembly.
fn compile_for_webassembly(dir: &Directory) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let book = dir.join("today.xlsx");
    today_book(&book)?;
    let payload = dir.join("wasm.payload");
    Ok([
        "compile",
        book.to_str().expect("path"),
        "--payload",
        "--target",
        "wasm32-wasip1",
        "-o",
        payload.to_str().expect("path"),
    ]
    .map(str::to_owned)
    .to_vec())
}

#[test]
fn compile_for_webassembly_takes_no_now() -> TestResult {
    let dir = directory("now-wasm-target")?;
    let base = compile_for_webassembly(&dir)?;
    ok(&sheetrs(
        &base.iter().map(String::as_str).collect::<Vec<_>>(),
    )?);
    Ok(())
}

/// A compilation for WebAssembly takes any `--now`, the local clock included.
#[test]
fn compile_for_webassembly_takes_the_local_clock() -> TestResult {
    let dir = directory("now-wasm-target-local")?;
    let mut arguments = compile_for_webassembly(&dir)?;
    arguments.extend(["--now".to_owned(), "local".to_owned()]);
    ok(&sheetrs(
        &arguments.iter().map(String::as_str).collect::<Vec<_>>(),
    )?);
    Ok(())
}

/// `--local` is not an option of `run` or of `compile`.
#[test]
fn local_is_not_an_option() -> TestResult {
    let dir = directory("now-no-local")?;
    let book = today_book_in(&dir)?;
    for arguments in [
        vec!["run", &book, "--local"],
        vec!["compile", &book, "--local", "-o", "unused"],
    ] {
        assert!(!sheetrs(&arguments)?.status.success(), "{arguments:?}");
    }
    Ok(())
}

/// A `--now` that is not a clock, an offset, a timestamp or a serial date is refused by `run`.
#[test]
fn run_refuses_a_now_that_does_not_read() -> TestResult {
    let dir = directory("now-refused-run")?;
    let book = today_book_in(&dir)?;
    for now in ["x", "Local", "+25:00", "2023-13-45"] {
        let refused = sheetrs(&["run", &book, "--now", now])?;
        assert!(!refused.status.success(), "{now}");
    }
    Ok(())
}

#[test]
fn compile_refuses_a_now_that_does_not_read() -> TestResult {
    let dir = directory("now-refused-compile")?;
    let book = today_book_in(&dir)?;
    let refused = sheetrs(&["compile", &book, "--now", "x", "-o", "unused"])?;
    assert!(!refused.status.success());
    Ok(())
}

/// The help of each command that takes `--now` names each form of it.
#[test]
fn help_names_the_forms_of_now() -> TestResult {
    for command in ["run", "compile", "lint"] {
        let help = ok(&sheetrs(&[command, "--help"])?);
        for word in [
            "--now <MOMENT>",
            "local",
            "utc",
            "+05:30",
            "2026-11-27T14:30:00",
            "serial",
        ] {
            assert!(help.contains(word), "{command}: {word}");
        }
    }
    Ok(())
}

#[test]
fn help_does_not_name_a_local_option() -> TestResult {
    for command in ["run", "compile", "lint"] {
        let help = ok(&sheetrs(&[command, "--help"])?);
        assert!(
            !help
                .split_whitespace()
                .any(|word| word.trim_matches(['[', ']']) == "--local"),
            "{command}"
        );
    }
    Ok(())
}

/// The path of `model.xlsx` in `dir`, written from `book`.
fn model_in(dir: &Directory) -> Result<String, Box<dyn std::error::Error>> {
    let xlsx = dir.join("model.xlsx");
    book(&xlsx)?;
    Ok(xlsx.to_str().expect("path").to_owned())
}

/// Compiles `model.xlsx` in `dir` to the artifact `program`, with the workbook embedded when `embed_book`, and
/// returns its path.
fn compile_artifact(
    dir: &Directory,
    embed_book: bool,
) -> Result<std::path::PathBuf, Box<dyn std::error::Error>> {
    let xlsx = model_in(dir)?;
    let program = dir.join("program");
    let mut arguments = vec!["compile", &xlsx];
    if embed_book {
        arguments.push("--embed-book");
    }
    arguments.extend(["-o", program.to_str().expect("path")]);
    ok(&sheetrs(&arguments)?);
    Ok(program)
}

/// The path of `in.json` in `dir`, which sets the inputs `Model!A1:A2` to 5 and 7.
fn inputs_in(dir: &Directory) -> Result<String, Box<dyn std::error::Error>> {
    let input = dir.join("in.json");
    std::fs::write(&input, r#"{"Model!A1:A2": [5, 7]}"#)?;
    Ok(input.to_str().expect("path").to_owned())
}

#[test]
fn manifest_detects_the_formula_as_output_and_the_constants_it_reads_as_inputs() -> TestResult {
    let dir = directory("manifest-detected")?;
    let xlsx = model_in(&dir)?;
    let manifest = dir.join("m.json");
    ok(&sheetrs(&[
        "manifest",
        &xlsx,
        "-o",
        manifest.to_str().expect("path"),
    ])?);
    let detected = std::fs::read_to_string(&manifest)?;
    assert!(
        detected.contains("Model!B1") && detected.contains("Model!A1:A2"),
        "{detected}"
    );
    Ok(())
}

#[test]
fn an_artifact_compiled_with_a_manifest_file_carries_that_manifest() -> TestResult {
    let dir = directory("artifact-manifest")?;
    let xlsx = model_in(&dir)?;
    let (manifest, program) = (dir.join("m.json"), dir.join("program"));
    ok(&sheetrs(&[
        "manifest",
        &xlsx,
        "-o",
        manifest.to_str().expect("path"),
    ])?);
    ok(&sheetrs(&[
        "compile",
        &xlsx,
        "--manifest",
        manifest.to_str().expect("path"),
        "-o",
        program.to_str().expect("path"),
    ])?);
    assert!(ok(&Command::new(&program).arg("--manifest").output()?).contains("Model!B1"));
    Ok(())
}

/// The artifact runs by itself: inputs from a file, outputs on the standard output.
#[test]
fn an_artifact_reads_its_inputs_from_a_file_and_prints_its_outputs() -> TestResult {
    let dir = directory("artifact-file-input")?;
    let program = compile_artifact(&dir, true)?;
    let input = inputs_in(&dir)?;
    let output = Command::new(&program).args(["--input", &input]).output()?;
    assert!(ok(&output).contains(r#""Model!B1":35.0"#));
    Ok(())
}

#[test]
fn an_artifact_reads_its_inputs_from_the_standard_input() -> TestResult {
    let dir = directory("artifact-stdin")?;
    let program = compile_artifact(&dir, true)?;
    let output = with_stdin(
        Command::new(&program).args(["--input", "-"]),
        br#"{"Model!A1:A2": [1, 1]}"#,
    )?;
    assert!(ok(&output).contains(r#""Model!B1":1.0"#));
    Ok(())
}

#[test]
fn an_artifact_writes_its_outputs_to_a_file() -> TestResult {
    let dir = directory("artifact-output-file")?;
    let program = compile_artifact(&dir, true)?;
    let input = inputs_in(&dir)?;
    let out = dir.join("out.json");
    ok(&Command::new(&program)
        .args(["--input", &input, "--output", out.to_str().expect("path")])
        .output()?);
    assert!(std::fs::read_to_string(&out)?.contains(r#""Model!B1":35.0"#));
    Ok(())
}

/// An artifact with the workbook embedded writes a whole workbook with the inputs applied and calculated again.
#[test]
fn an_artifact_with_the_book_writes_the_workbook_with_the_inputs_calculated() -> TestResult {
    let dir = directory("artifact-output-book")?;
    let program = compile_artifact(&dir, true)?;
    let input = inputs_in(&dir)?;
    let whole = dir.join("whole.xlsx");
    ok(&Command::new(&program)
        .args(["--input", &input, "--output-book"])
        .arg(&whole)
        .output()?);
    assert_eq!(model_value(&whole, 0, 1)?, Some(Value::Number(35.0)));
    Ok(())
}

#[test]
fn an_artifact_without_the_book_refuses_to_write_one() -> TestResult {
    let dir = directory("artifact-bare")?;
    let bare = compile_artifact(&dir, false)?;
    let whole = dir.join("whole.xlsx");
    let refused = Command::new(&bare)
        .arg("--output-book")
        .arg(&whole)
        .output()?;
    assert!(!refused.status.success());
    Ok(())
}

#[test]
fn an_artifact_without_the_book_says_which_option_embeds_it() -> TestResult {
    let dir = directory("artifact-bare-message")?;
    let bare = compile_artifact(&dir, false)?;
    let refused = Command::new(&bare)
        .arg("--output-book")
        .arg(dir.join("whole.xlsx"))
        .output()?;
    assert!(String::from_utf8_lossy(&refused.stderr).contains("--embed-book"));
    Ok(())
}

#[test]
fn the_manifest_prints_to_the_standard_output_without_an_output_option() -> TestResult {
    let dir = directory("manifest-stdout")?;
    let xlsx = model_in(&dir)?;
    let printed = ok(&sheetrs(&["manifest", &xlsx])?);
    assert!(printed.contains("Model!B1"), "{printed}");
    Ok(())
}

/// `-o -` prints to the standard output, as the outputs of a run do.
#[test]
fn the_manifest_with_a_dash_as_output_prints_to_the_standard_output() -> TestResult {
    let dir = directory("manifest-dash")?;
    let xlsx = model_in(&dir)?;
    let printed = ok(&sheetrs(&["manifest", &xlsx])?);
    let dash = Command::new(env!("CARGO_BIN_EXE_sheetrs"))
        .args(["manifest", &xlsx, "-o", "-"])
        .current_dir(&*dir)
        .output()?;
    assert_eq!(ok(&dash), printed);
    Ok(())
}

#[test]
fn the_manifest_with_a_dash_as_output_writes_no_file() -> TestResult {
    let dir = directory("manifest-dash-file")?;
    let xlsx = model_in(&dir)?;
    ok(&Command::new(env!("CARGO_BIN_EXE_sheetrs"))
        .args(["manifest", &xlsx, "-o", "-"])
        .current_dir(&*dir)
        .output()?);
    assert!(!dir.join("-").exists(), "a file named - was written");
    Ok(())
}

#[test]
fn payload_file_runs_under_runtime() -> TestResult {
    let dir = directory("payload")?;
    let (xlsx, payload) = (dir.join("model.xlsx"), dir.join("model.shrc"));
    book(&xlsx)?;
    ok(&sheetrs(&[
        "compile",
        xlsx.to_str().expect("path"),
        "--payload",
        "-o",
        payload.to_str().expect("path"),
    ])?);
    let output = Command::new(env!("CARGO_BIN_EXE_sheetrs-runtime"))
        .args(["--payload", payload.to_str().expect("path")])
        .output()?;
    assert!(ok(&output).contains(r#""Model!B1":6.0"#));
    Ok(())
}

#[test]
fn a_runtime_without_a_payload_fails() -> TestResult {
    let output = Command::new(env!("CARGO_BIN_EXE_sheetrs-runtime")).output()?;
    assert!(!output.status.success());
    Ok(())
}

#[test]
fn a_runtime_without_a_payload_says_that_it_has_no_compiled_workbook() -> TestResult {
    let output = Command::new(env!("CARGO_BIN_EXE_sheetrs-runtime")).output()?;
    assert!(String::from_utf8_lossy(&output.stderr).contains("no compiled workbook"));
    Ok(())
}

#[test]
fn an_unknown_command_exits_with_a_usage_code() -> TestResult {
    assert_eq!(sheetrs(&["nothing"])?.status.code(), Some(2));
    Ok(())
}

/// The command that `--help` of each command gives the usage of, and a word that only another command's usage has.
const HELP_OF: [(&str, &str); 4] = [
    ("manifest", "sheetrs run"),
    ("compile", "sheetrs run"),
    ("run", "sheetrs compile"),
    ("lint", "sheetrs compile"),
];

#[test]
fn the_help_of_a_command_is_its_usage_alone() -> TestResult {
    for (command, other) in HELP_OF {
        let output = sheetrs(&[command, "--help"])?;
        let help = ok(&output);
        assert!(help.contains(&format!("sheetrs {command}")), "{command}");
        assert!(!help.contains(other), "{command}");
    }
    Ok(())
}

#[test]
fn the_help_of_a_command_is_not_an_error() -> TestResult {
    for (command, _) in HELP_OF {
        let output = sheetrs(&[command, "-h"])?;
        assert!(output.stderr.is_empty(), "{command}");
    }
    Ok(())
}

#[test]
fn help_followed_by_a_command_gives_the_usage_of_that_command() -> TestResult {
    let help = ok(&sheetrs(&["help", "run"])?);
    assert!(help.contains("sheetrs run") && !help.contains("sheetrs compile"));
    Ok(())
}

#[test]
fn an_option_that_does_not_exist_is_an_error_of_use_with_exit_code_two() -> TestResult {
    let dir = directory("use-unknown-option")?;
    let book = model_in(&dir)?;
    for arguments in [
        vec!["run", &book, "--nothing"],
        vec!["manifest", &book, "--nothing"],
        vec!["compile", &book, "--nothing"],
    ] {
        assert_eq!(sheetrs(&arguments)?.status.code(), Some(2), "{arguments:?}");
    }
    Ok(())
}

#[test]
fn a_missing_book_is_an_error_of_use_with_exit_code_two() -> TestResult {
    for arguments in [vec!["run"], vec!["manifest"], vec!["compile", "-o", "x"]] {
        assert_eq!(sheetrs(&arguments)?.status.code(), Some(2), "{arguments:?}");
    }
    Ok(())
}

#[test]
fn an_option_without_its_value_is_an_error_of_use_with_exit_code_two() -> TestResult {
    let dir = directory("use-missing-value")?;
    let book = model_in(&dir)?;
    let refused = sheetrs(&["run", &book, "--input"])?;
    assert_eq!(refused.status.code(), Some(2));
    Ok(())
}

#[test]
fn an_error_of_use_shows_the_usage_of_its_command_alone() -> TestResult {
    let refused = sheetrs(&["run", "--nothing"])?;
    let text = String::from_utf8_lossy(&refused.stderr);
    assert!(text.contains("sheetrs run") && !text.contains("sheetrs compile"));
    Ok(())
}

#[test]
fn the_usage_of_a_command_without_its_book_shows_its_options() -> TestResult {
    for command in ["manifest", "compile", "run", "lint"] {
        let refused = sheetrs(&[command])?;
        let text = String::from_utf8_lossy(&refused.stderr);
        assert!(
            text.contains(&format!("sheetrs {command} [OPTIONS]")),
            "{command}: {text}"
        );
    }
    Ok(())
}

#[test]
fn a_failure_that_is_not_of_use_keeps_exit_code_one() -> TestResult {
    let dir = directory("use-exit-one")?;
    let missing = dir.join("missing.xlsx");
    let refused = sheetrs(&["run", missing.to_str().expect("path")])?;
    assert_eq!(refused.status.code(), Some(1));
    Ok(())
}

#[test]
fn a_value_of_lint_that_does_not_read_is_an_error_of_use_that_names_the_option() -> TestResult {
    let dir = directory("use-lint-value")?;
    let book = model_in(&dir)?;
    for (option, value) in [("--format", "bad"), ("--severity", "bad"), ("--now", "bad")] {
        let refused = sheetrs(&["lint", &book, option, value])?;
        assert_eq!(refused.status.code(), Some(2), "{option}");
        assert!(
            String::from_utf8_lossy(&refused.stderr).contains(option),
            "{option}"
        );
    }
    Ok(())
}

#[test]
fn the_runtime_takes_an_option_that_does_not_exist_as_an_error_of_use() -> TestResult {
    let dir = directory("use-runtime")?;
    let artifact = compile_artifact(&dir, false)?;
    let refused = Command::new(&artifact).arg("--nothing").output()?;
    assert_eq!(refused.status.code(), Some(2));
    Ok(())
}

#[test]
fn the_help_of_an_artifact_is_not_an_error() -> TestResult {
    let dir = directory("use-runtime-help")?;
    let artifact = compile_artifact(&dir, false)?;
    ok(&Command::new(&artifact).arg("--help").output()?);
    Ok(())
}

/// What `sheetrs` with `arguments` says on the standard error.
fn refusal(arguments: &[&str]) -> Result<String, Box<dyn std::error::Error>> {
    let refused = sheetrs(arguments)?;
    assert!(!refused.status.success(), "{arguments:?}");
    Ok(String::from_utf8_lossy(&refused.stderr).into_owned())
}

#[test]
fn a_book_that_does_not_exist_is_named_by_the_error() -> TestResult {
    for command in ["run", "manifest", "lint"] {
        assert!(
            refusal(&[command, "absent.xlsx"])?.contains("absent.xlsx"),
            "{command}"
        );
    }
    assert!(refusal(&["compile", "absent.xlsx", "-o", "x"])?.contains("absent.xlsx"));
    Ok(())
}

#[test]
fn a_manifest_that_does_not_exist_is_named_by_the_error() -> TestResult {
    let dir = directory("named-manifest")?;
    let book = model_in(&dir)?;
    assert!(refusal(&["run", &book, "--manifest", "absent.json"])?.contains("absent.json"));
    Ok(())
}

#[test]
fn an_input_file_that_does_not_exist_is_named_by_the_error() -> TestResult {
    let dir = directory("named-input")?;
    let book = model_in(&dir)?;
    assert!(
        refusal(&["run", &book, "--input", "absent-input.json"])?.contains("absent-input.json")
    );
    Ok(())
}

#[test]
fn an_output_file_that_cannot_be_created_is_named_by_the_error() -> TestResult {
    let dir = directory("named-output")?;
    let book = model_in(&dir)?;
    assert!(
        refusal(&["run", &book, "--output", "no-such-dir/out.json"])?
            .contains("no-such-dir/out.json")
    );
    Ok(())
}

#[test]
fn compile_of_a_missing_book_fails() -> TestResult {
    assert!(
        !sheetrs(&["compile", "missing.xlsx", "-o", "x"])?
            .status
            .success()
    );
    Ok(())
}

/// An ODS package with a Basic library and one formula, `formula`, in `A1` next to the constant
/// in `B1`.
fn macro_book(path: &Path, formula: &str) -> TestResult {
    use std::io::Write;
    use zip::CompressionMethod;
    use zip::write::{SimpleFileOptions, ZipWriter};
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    let mut writer = ZipWriter::new(std::fs::File::create(path)?);
    let mut part = |name: &str, body: &str| -> TestResult {
        writer.start_file(name, options)?;
        writer.write_all(body.as_bytes())?;
        Ok(())
    };
    part("mimetype", "application/vnd.oasis.opendocument.spreadsheet")?;
    part(
        "content.xml",
        &format!(
            r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.3"><office:body><office:spreadsheet><table:table table:name="S1"><table:table-row><table:table-cell table:formula="of:={formula}" office:value-type="float" office:value="0"/><table:table-cell office:value-type="float" office:value="2"/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
        ),
    )?;
    part(
        "Basic/script-lc.xml",
        r#"<?xml version="1.0" encoding="UTF-8"?><library:libraries xmlns:library="http://openoffice.org/2000/library"><library:library library:name="Standard" library:link="false"/></library:libraries>"#,
    )?;
    part(
        "Basic/Standard/script-lb.xml",
        r#"<?xml version="1.0" encoding="UTF-8"?><library:library xmlns:library="http://openoffice.org/2000/library" library:name="Standard"><library:element library:name="Module1"/></library:library>"#,
    )?;
    part(
        "Basic/Standard/Module1.xml",
        r#"<?xml version="1.0" encoding="UTF-8"?><script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">Sub Main
End Sub
</script:module>"#,
    )?;
    part(
        "META-INF/manifest.xml",
        r#"<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#,
    )?;
    writer.finish()?;
    Ok(())
}

/// The text that a macro warning writes on the standard error.
fn warned(output: &Output) -> bool {
    String::from_utf8_lossy(&output.stderr).contains(
        "warning: Macros disabled: Macros are disabled due to the Macro Security settings.",
    )
}

/// The path of an ODS package in `dir` whose cell `A1` is the `formula`: a macro call for `used`, and a plain
/// formula otherwise.
fn macro_book_in(dir: &Directory, used: bool) -> Result<String, Box<dyn std::error::Error>> {
    let path = dir.join("book.ods");
    macro_book(&path, if used { "MYMACRO([.B1])" } else { "[.B1]*2" })?;
    Ok(path.to_str().expect("path").to_owned())
}

#[test]
fn compile_warns_when_a_cell_that_stays_uses_a_macro() -> TestResult {
    let dir = directory("macro-compile-used")?;
    let book = macro_book_in(&dir, true)?;
    let payload = dir.join("used.shrc");
    let output = sheetrs(&[
        "compile",
        &book,
        "--payload",
        "-o",
        payload.to_str().expect("path"),
    ])?;
    ok(&output);
    assert!(warned(&output));
    Ok(())
}

#[test]
fn compile_does_not_warn_when_no_cell_uses_a_macro() -> TestResult {
    let dir = directory("macro-compile-plain")?;
    let book = macro_book_in(&dir, false)?;
    let payload = dir.join("plain.shrc");
    let output = sheetrs(&[
        "compile",
        &book,
        "--payload",
        "-o",
        payload.to_str().expect("path"),
    ])?;
    ok(&output);
    assert!(!warned(&output));
    Ok(())
}

#[test]
fn run_of_a_book_warns_when_a_cell_uses_a_macro() -> TestResult {
    let dir = directory("macro-run-used")?;
    let book = macro_book_in(&dir, true)?;
    assert!(warned(&sheetrs(&["run", &book])?));
    Ok(())
}

#[test]
fn run_of_a_book_does_not_warn_when_no_cell_uses_a_macro() -> TestResult {
    let dir = directory("macro-run-plain")?;
    let book = macro_book_in(&dir, false)?;
    assert!(!warned(&sheetrs(&["run", &book])?));
    Ok(())
}

#[test]
fn the_runtime_of_a_payload_warns_when_a_cell_uses_a_macro() -> TestResult {
    let dir = directory("macro-runtime-used")?;
    let book = macro_book_in(&dir, true)?;
    let payload = dir.join("used.shrc");
    let payload_arg = payload.to_str().expect("path");
    ok(&sheetrs(&[
        "compile",
        &book,
        "--payload",
        "-o",
        payload_arg,
    ])?);
    let output = Command::new(env!("CARGO_BIN_EXE_sheetrs-runtime"))
        .args(["--payload", payload_arg])
        .output()?;
    ok(&output);
    assert!(warned(&output));
    Ok(())
}

/// The artifact and `sheetrs run` of the book it was compiled from give the same data output.
#[test]
fn an_artifact_and_a_run_of_its_book_give_the_same_outputs() -> TestResult {
    let dir = directory("artifact-and-run")?;
    let (xlsx, program) = (dir.join("model.xlsx"), dir.join("program"));
    book(&xlsx)?;
    let xlsx_arg = xlsx.to_str().expect("path");
    ok(&sheetrs(&[
        "compile",
        xlsx_arg,
        "-o",
        program.to_str().expect("path"),
    ])?);
    let input = dir.join("in.json");
    std::fs::write(&input, r#"{"Model!A1:A2": [5, 7]}"#)?;
    let input_arg = input.to_str().expect("path");
    let artifact = ok(&Command::new(&program)
        .args(["--input", input_arg])
        .output()?);
    let run = ok(&sheetrs(&["run", xlsx_arg, "--input", input_arg])?);
    assert_eq!(artifact, run);
    Ok(())
}

#[test]
fn run_gives_the_outputs_of_the_inputs_it_is_given() -> TestResult {
    let dir = directory("run-inputs")?;
    let xlsx = model_in(&dir)?;
    let input = inputs_in(&dir)?;
    assert_eq!(
        ok(&sheetrs(&["run", &xlsx, "--input", &input])?),
        "{\"version\":1,\"outputs\":{\"Model!B1\":35.0}}\n"
    );
    Ok(())
}

#[test]
fn run_calculates_a_book_with_the_detected_manifest() -> TestResult {
    let dir = directory("run-book")?;
    let xlsx = model_in(&dir)?;
    // The detected manifest has the formula as its output and the constants that it reads as its inputs.
    assert_eq!(
        ok(&sheetrs(&["run", &xlsx])?),
        "{\"version\":1,\"outputs\":{\"Model!B1\":6.0}}\n"
    );
    Ok(())
}

#[test]
fn run_reads_the_inputs_from_the_standard_input() -> TestResult {
    let dir = directory("run-stdin")?;
    let xlsx = model_in(&dir)?;
    let output = with_stdin(
        Command::new(env!("CARGO_BIN_EXE_sheetrs")).args(["run", &xlsx, "--input", "-"]),
        br#"{"Model!A1:A2": [4, 4]}"#,
    )?;
    assert_eq!(
        ok(&output),
        "{\"version\":1,\"outputs\":{\"Model!B1\":16.0}}\n"
    );
    Ok(())
}

#[test]
fn run_writes_the_outputs_to_a_file() -> TestResult {
    let dir = directory("run-output-file")?;
    let xlsx = model_in(&dir)?;
    let input = inputs_in(&dir)?;
    let out = dir.join("out.json");
    ok(&sheetrs(&[
        "run",
        &xlsx,
        "--input",
        &input,
        "--output",
        out.to_str().expect("path"),
    ])?);
    assert_eq!(
        std::fs::read_to_string(&out)?,
        "{\"version\":1,\"outputs\":{\"Model!B1\":35.0}}\n"
    );
    Ok(())
}

#[test]
fn a_declared_manifest_gives_the_inputs_and_outputs_of_a_run() -> TestResult {
    let dir = directory("run-manifest")?;
    let (xlsx, manifest) = (dir.join("model.xlsx"), dir.join("m.json"));
    book(&xlsx)?;
    let xlsx_arg = xlsx.to_str().expect("path");
    // `Model!A1` alone is the input, `Model!A2` stays as the file has it, and the outputs are the formula and an input.
    std::fs::write(
        &manifest,
        r#"{"version": 1, "inputs": {"refs": ["Model!A1"]}, "outputs": {"refs": ["Model!B1", "Model!A1"]}}"#,
    )?;
    let input = dir.join("in.json");
    std::fs::write(&input, r#"{"Model!A1": 10}"#)?;
    let declared = ok(&sheetrs(&[
        "run",
        xlsx_arg,
        "--manifest",
        manifest.to_str().expect("path"),
        "--input",
        input.to_str().expect("path"),
    ])?);
    assert_eq!(
        declared,
        "{\"version\":1,\"outputs\":{\"Model!B1\":30.0,\"Model!A1\":10.0}}\n"
    );
    Ok(())
}

/// `run` of `model.xlsx` with the inputs `A1:A2` = 5, 7 and `--output-book` at `book`, and `--output` at `outputs` when
/// it is given.
fn run_with_book(
    dir: &Directory,
    book_name: &str,
    outputs: Option<&Path>,
) -> Result<Output, Box<dyn std::error::Error>> {
    let xlsx = dir.join("model.xlsx");
    book(&xlsx)?;
    let input = dir.join("in.json");
    std::fs::write(&input, r#"{"Model!A1:A2": [5, 7]}"#)?;
    let written = dir.join(book_name);
    let mut arguments = vec![
        "run",
        xlsx.to_str().expect("path"),
        "--input",
        input.to_str().expect("path"),
        "--output-book",
        written.to_str().expect("path"),
    ];
    if let Some(outputs) = outputs {
        arguments.extend(["--output", outputs.to_str().expect("path")]);
    }
    sheetrs(&arguments)
}

/// The value at (`row`, `col`) of `Model` in the XLSX file at `path`.
fn model_value(
    path: &Path,
    row: u32,
    col: u32,
) -> Result<Option<Value>, Box<dyn std::error::Error>> {
    let back = sheetrs_xlsx::read(std::fs::File::open(path)?)?;
    Ok(back
        .sheet("Model")
        .and_then(|model| model.get(CellPos { row, col }))
        .map(|cell| cell.to_cell().value))
}

#[test]
fn the_book_that_run_writes_has_the_calculated_values() -> TestResult {
    let dir = directory("run-output-book")?;
    ok(&run_with_book(&dir, "written.xlsx", None)?);
    assert_eq!(
        model_value(&dir.join("written.xlsx"), 0, 1)?,
        Some(Value::Number(35.0))
    );
    Ok(())
}

#[test]
fn the_book_that_run_writes_has_the_inputs_applied() -> TestResult {
    let dir = directory("run-output-book-inputs")?;
    ok(&run_with_book(&dir, "written.xlsx", None)?);
    assert_eq!(
        model_value(&dir.join("written.xlsx"), 0, 0)?,
        Some(Value::Number(5.0))
    );
    Ok(())
}

/// The label that no formula reads is in the book, which is not pruned.
#[test]
fn the_book_that_run_writes_is_the_whole_workbook() -> TestResult {
    let dir = directory("run-output-book-whole")?;
    ok(&run_with_book(&dir, "written.xlsx", None)?);
    assert_eq!(
        model_value(&dir.join("written.xlsx"), 5, 5)?,
        Some(Value::Text("label".into()))
    );
    Ok(())
}

#[test]
fn the_data_output_of_a_run_that_writes_a_book_is_the_one_of_the_calculation() -> TestResult {
    let dir = directory("run-book-and-outputs")?;
    let outputs = dir.join("written.json");
    ok(&run_with_book(&dir, "written.xlsx", Some(&outputs))?);
    assert_eq!(
        std::fs::read_to_string(&outputs)?,
        "{\"version\":1,\"outputs\":{\"Model!B1\":35.0}}\n"
    );
    Ok(())
}

#[test]
fn the_book_of_a_run_that_writes_a_data_output_has_the_value_of_that_output() -> TestResult {
    let dir = directory("run-book-and-outputs-book")?;
    let outputs = dir.join("written.json");
    ok(&run_with_book(&dir, "written.xlsx", Some(&outputs))?);
    assert_eq!(
        model_value(&dir.join("written.xlsx"), 0, 1)?,
        Some(Value::Number(35.0))
    );
    Ok(())
}

#[test]
fn run_with_only_an_output_book_prints_no_data() -> TestResult {
    let dir = directory("run-only-book")?;
    let run = run_with_book(&dir, "written.xlsx", None)?;
    assert_eq!(ok(&run), "");
    Ok(())
}

#[test]
fn run_with_only_an_output_book_writes_the_book() -> TestResult {
    let dir = directory("run-only-book-file")?;
    ok(&run_with_book(&dir, "written.xlsx", None)?);
    assert!(dir.join("written.xlsx").is_file());
    Ok(())
}

#[test]
fn an_output_book_of_another_format_than_the_book_is_refused() -> TestResult {
    let dir = directory("run-book-other-format")?;
    for name in ["written.ods", "written.csv", "written.dat"] {
        let refused = run_with_book(&dir, name, None)?;
        assert!(!refused.status.success(), "{name}");
        assert!(!dir.join(name).exists(), "{name}");
    }
    Ok(())
}

#[test]
fn the_error_of_an_output_book_of_another_format_names_the_file_and_the_format_of_the_book()
-> TestResult {
    let dir = directory("run-book-other-format-message")?;
    let refused = run_with_book(&dir, "written.ods", None)?;
    let text = String::from_utf8_lossy(&refused.stderr);
    assert!(
        text.contains("written.ods") && text.contains(".xlsx"),
        "{text}"
    );
    Ok(())
}

#[test]
fn an_artifact_refuses_an_output_book_of_another_format_than_its_book() -> TestResult {
    let dir = directory("artifact-book-other-format")?;
    let program = compile_artifact(&dir, true)?;
    let refused = Command::new(&program)
        .arg("--output-book")
        .arg(dir.join("written.ods"))
        .output()?;
    assert!(!refused.status.success());
    assert!(!dir.join("written.ods").exists());
    Ok(())
}

#[test]
fn an_option_of_run_takes_its_value_after_an_equals_sign() -> TestResult {
    let dir = directory("run-equals")?;
    let path = cached_book_in(&dir)?;
    let written = dir.join("out.json");
    ok(&sheetrs(&[
        "run",
        &path,
        "--locale=es-CO",
        &format!("--output={}", written.display()),
    ])?);
    assert_eq!(
        std::fs::read_to_string(written)?,
        "{\"version\":1,\"outputs\":{\"S!A1\":2.0}}\n"
    );
    Ok(())
}

#[test]
fn an_option_of_an_artifact_takes_its_value_after_an_equals_sign() -> TestResult {
    let dir = directory("artifact-equals")?;
    let program = compile_artifact(&dir, true)?;
    let written = dir.join("written.xlsx");
    let output = Command::new(&program)
        .arg(format!("--output-book={}", written.display()))
        .output()?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    assert!(written.exists());
    Ok(())
}

/// `run` of the model in `dir` with a manifest whose output is no place of the book, and the path where it would write the
/// book.
fn run_with_an_output_out_of_the_book(
    dir: &Directory,
) -> Result<(Output, std::path::PathBuf), Box<dyn std::error::Error>> {
    let (xlsx, manifest, written) = (
        dir.join("model.xlsx"),
        dir.join("m.json"),
        dir.join("written.xlsx"),
    );
    book(&xlsx)?;
    std::fs::write(
        &manifest,
        r#"{"version": 1, "outputs": {"refs": ["Nowhere!A1"]}}"#,
    )?;
    let refused = sheetrs(&[
        "run",
        xlsx.to_str().expect("path"),
        "--manifest",
        manifest.to_str().expect("path"),
        "--output-book",
        written.to_str().expect("path"),
    ])?;
    Ok((refused, written))
}

#[test]
fn an_output_that_is_no_place_of_the_book_fails() -> TestResult {
    let dir = directory("run-bad-output")?;
    let (refused, _) = run_with_an_output_out_of_the_book(&dir)?;
    assert_eq!(refused.status.code(), Some(1));
    Ok(())
}

#[test]
fn an_output_that_is_no_place_of_the_book_is_named_in_the_error() -> TestResult {
    let dir = directory("run-bad-output-message")?;
    let (refused, _) = run_with_an_output_out_of_the_book(&dir)?;
    assert!(
        String::from_utf8_lossy(&refused.stderr).contains("Nowhere"),
        "{}",
        String::from_utf8_lossy(&refused.stderr)
    );
    Ok(())
}

#[test]
fn an_output_that_is_no_place_of_the_book_writes_no_book() -> TestResult {
    let dir = directory("run-bad-output-book")?;
    let (_, written) = run_with_an_output_out_of_the_book(&dir)?;
    assert!(!written.exists());
    Ok(())
}

#[test]
fn run_reads_a_csv_book() -> TestResult {
    let dir = directory("run-csv")?;
    let (csv, manifest, input) = (
        dir.join("model.csv"),
        dir.join("m.json"),
        dir.join("in.json"),
    );
    std::fs::write(&csv, "2,3\n")?;
    std::fs::write(
        &manifest,
        r#"{"version": 1, "inputs": {"refs": ["model!A1"]}, "outputs": {"refs": ["model!A1", "model!B1"]}}"#,
    )?;
    std::fs::write(&input, r#"{"model!A1": 10}"#)?;
    assert_eq!(
        ok(&sheetrs(&[
            "run",
            csv.to_str().expect("path"),
            "--manifest",
            manifest.to_str().expect("path"),
            "--input",
            input.to_str().expect("path"),
        ])?),
        "{\"version\":1,\"outputs\":{\"model!A1\":10.0,\"model!B1\":3.0}}\n"
    );
    Ok(())
}

/// A workbook whose `S!A1` is `body`, a formula.
fn formula_book(path: &Path, body: &str) -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(0.0),
            formula: Some(Formula::Text(body.to_owned())),
            stale: true,
        },
    )?;
    builder.finish();
    sheetrs_xlsx::write(&workbook, std::fs::File::create(path)?)?;
    Ok(())
}

/// The text that `run` prints for `S!A1` of a book whose formula is `body`, with `extra` options.
fn run_formula(body: &str, extra: &[&str]) -> Result<String, Box<dyn std::error::Error>> {
    let dir = directory("run-formula")?;
    let xlsx = dir.join("f.xlsx");
    formula_book(&xlsx, body)?;
    let mut arguments = vec!["run", xlsx.to_str().expect("path")];
    arguments.extend(extra);
    Ok(ok(&sheetrs(&arguments)?))
}

#[test]
fn the_same_seed_repeats_the_result_of_rand() -> TestResult {
    assert_eq!(
        run_formula("RAND()", &["--seed", "7"])?,
        run_formula("RAND()", &["--seed", "7"])?
    );
    Ok(())
}

#[test]
fn another_seed_changes_the_result_of_rand() -> TestResult {
    assert_ne!(
        run_formula("RAND()", &["--seed", "7"])?,
        run_formula("RAND()", &["--seed", "8"])?
    );
    Ok(())
}

#[test]
fn the_seed_seven_gives_the_result_of_rand_of_its_sequence() -> TestResult {
    assert_eq!(
        run_formula("RAND()", &["--seed", "7"])?,
        "{\"version\":1,\"outputs\":{\"S!A1\":0.3898297483912715}}\n"
    );
    Ok(())
}

/// The text that the artifact compiled from a book whose formula is `body`, with the `extra` options of `compile`, prints
/// for `S!A1`.
fn artifact_of_formula(
    dir: &Directory,
    body: &str,
    extra: &[&str],
) -> Result<String, Box<dyn std::error::Error>> {
    let (xlsx, program) = (dir.join("f.xlsx"), dir.join("program"));
    formula_book(&xlsx, body)?;
    let mut arguments = vec![
        "compile",
        xlsx.to_str().expect("path"),
        "-o",
        program.to_str().expect("path"),
    ];
    arguments.extend(extra);
    ok(&sheetrs(&arguments)?);
    Ok(ok(&Command::new(&program).output()?))
}

#[test]
fn a_seed_given_to_compile_is_the_seed_of_every_run_of_the_artifact() -> TestResult {
    let dir = directory("compile-seed")?;
    assert_eq!(
        artifact_of_formula(&dir, "RAND()", &["--seed", "7"])?,
        "{\"version\":1,\"outputs\":{\"S!A1\":0.3898297483912715}}\n"
    );
    Ok(())
}

#[test]
fn compile_refuses_a_seed_that_is_no_number() -> TestResult {
    let dir = directory("compile-seed-refused")?;
    let book = model_in(&dir)?;
    let refused = sheetrs(&["compile", &book, "--seed", "x", "-o", "unused"])?;
    assert_eq!(refused.status.code(), Some(2));
    Ok(())
}

#[test]
fn max_cells_above_the_ceiling_is_an_error_of_use() -> TestResult {
    let dir = directory("max-cells-refused")?;
    let book = model_in(&dir)?;
    let refused = sheetrs(&["run", &book, "--max-cells", "134217729"])?;
    assert_eq!(refused.status.code(), Some(2));
    Ok(())
}

#[test]
fn max_cells_is_the_limit_of_a_command_and_of_an_artifact() -> TestResult {
    let dir = directory("max-cells-limit")?;
    let xlsx = dir.join("array.xlsx");
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S");
    builder.fill_array(
        CellPos { row: 0, col: 0 },
        CellPos { row: 1, col: 0 },
        "1+1",
    )?;
    builder.finish();
    sheetrs_xlsx::write(&workbook, std::fs::File::create(&xlsx)?)?;
    let book = xlsx.to_str().expect("path");
    let program = dir.join("program");
    let artifact = program.to_str().expect("path");
    ok(&sheetrs(&["compile", book, "-o", artifact])?);
    assert!(
        !sheetrs(&["run", book, "--max-cells", "1"])?
            .status
            .success()
    );
    let refused = Command::new(&program).args(["--max-cells", "1"]).output()?;
    assert!(!refused.status.success());
    Ok(())
}

#[test]
fn all_given_to_compile_calculates_the_formulas_whose_cached_value_the_file_is_trusted_for()
-> TestResult {
    let dir = directory("compile-all")?;
    let book = cached_book_in(&dir)?;
    let program = dir.join("program");
    ok(&sheetrs(&[
        "compile",
        &book,
        "--all",
        "-o",
        program.to_str().expect("path"),
    ])?);
    assert_eq!(
        ok(&Command::new(&program).output()?),
        "{\"version\":1,\"outputs\":{\"S!A1\":2.0}}\n"
    );
    Ok(())
}

#[test]
fn all_given_to_compile_does_not_make_the_artifact_calculate_every_formula() -> TestResult {
    let dir = directory("compile-all-manifest")?;
    let book = cached_book_in(&dir)?;
    let program = dir.join("program");
    ok(&sheetrs(&[
        "compile",
        &book,
        "--all",
        "-o",
        program.to_str().expect("path"),
    ])?);
    let manifest = ok(&Command::new(&program).arg("--manifest").output()?);
    assert!(!manifest.contains("all"), "{manifest}");
    Ok(())
}

/// `model.xlsx` of [`book`] with the names `Entrada` (`Model!A1`) and `Resultado` (`Model!B1`) defined.
fn named_book_in(dir: &Directory) -> Result<String, Box<dyn std::error::Error>> {
    let xlsx = dir.join("named.xlsx");
    book(&xlsx)?;
    let mut workbook = sheetrs_xlsx::read(std::fs::File::open(&xlsx)?)?;
    for (name, expression) in [("Entrada", "Model!$A$1"), ("Resultado", "Model!$B$1")] {
        workbook.define_name(sheetrs_core::NamedExpression {
            name: name.to_owned(),
            scope: None,
            expression: expression.to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
    }
    sheetrs_xlsx::write(&workbook, std::fs::File::create(&xlsx)?)?;
    Ok(xlsx.to_str().expect("path").to_owned())
}

#[test]
fn run_takes_the_names_that_the_workbook_defines_as_inputs_and_outputs() -> TestResult {
    let dir = directory("run-defined-names")?;
    let xlsx = named_book_in(&dir)?;
    let manifest = dir.join("manifest.json");
    std::fs::write(
        &manifest,
        r#"{"version": 1, "inputs": {"names": ["Entrada"]}, "outputs": {"names": ["Resultado"]}}"#,
    )?;
    let input = dir.join("in.json");
    std::fs::write(&input, r#"{"Entrada": 10}"#)?;
    assert_eq!(
        ok(&sheetrs(&[
            "run",
            &xlsx,
            "--manifest",
            manifest.to_str().expect("path"),
            "--input",
            input.to_str().expect("path"),
        ])?),
        "{\"version\":1,\"outputs\":{\"Resultado\":30.0}}\n"
    );
    Ok(())
}

#[test]
fn run_takes_the_names_that_an_ods_workbook_defines() -> TestResult {
    let dir = directory("run-defined-names-ods")?;
    let named = named_book_in(&dir)?;
    let workbook = sheetrs_xlsx::read(std::fs::File::open(&named)?)?;
    let ods = dir.join("named.ods");
    sheetrs_ods::write(&workbook, std::fs::File::create(&ods)?)?;
    let manifest = dir.join("manifest.json");
    std::fs::write(
        &manifest,
        r#"{"version": 1, "inputs": {"names": ["Entrada"]}, "outputs": {"names": ["Resultado"]}}"#,
    )?;
    let input = dir.join("in.json");
    std::fs::write(&input, r#"{"Entrada": 10}"#)?;
    assert_eq!(
        ok(&sheetrs(&[
            "run",
            ods.to_str().expect("path"),
            "--manifest",
            manifest.to_str().expect("path"),
            "--input",
            input.to_str().expect("path"),
        ])?),
        "{\"version\":1,\"outputs\":{\"Resultado\":30.0}}\n"
    );
    Ok(())
}

#[test]
fn an_artifact_compiled_with_the_names_of_the_workbook_states_their_references() -> TestResult {
    let dir = directory("compile-defined-names")?;
    let xlsx = named_book_in(&dir)?;
    let manifest = dir.join("manifest.json");
    std::fs::write(
        &manifest,
        r#"{"version": 1, "inputs": {"names": ["Entrada"]}, "outputs": {"names": ["Resultado"]}}"#,
    )?;
    let program = dir.join("program");
    ok(&sheetrs(&[
        "compile",
        &xlsx,
        "--manifest",
        manifest.to_str().expect("path"),
        "-o",
        program.to_str().expect("path"),
    ])?);
    let stated = ok(&Command::new(&program).arg("--manifest").output()?);
    assert!(
        stated.contains(r#""Entrada": "Model!A1""#)
            && stated.contains(r#""Resultado": "Model!B1""#),
        "{stated}"
    );
    Ok(())
}

#[test]
fn a_name_that_the_workbook_does_not_define_is_an_error_that_names_the_manifest() -> TestResult {
    let dir = directory("run-undefined-name")?;
    let xlsx = named_book_in(&dir)?;
    let manifest = dir.join("manifest.json");
    std::fs::write(
        &manifest,
        r#"{"version": 1, "outputs": {"names": ["Ausente"]}}"#,
    )?;
    let refused = sheetrs(&["run", &xlsx, "--manifest", manifest.to_str().expect("path")])?;
    assert_eq!(refused.status.code(), Some(1));
    let message = String::from_utf8_lossy(&refused.stderr);
    assert!(
        message.starts_with(&format!("error: {}", manifest.display()))
            && message.contains("Ausente"),
        "{message}"
    );
    Ok(())
}

/// A run of an artifact with the book embedded that writes the book and the outputs, and their paths.
fn artifact_run_writing_both(
    dir: &Directory,
) -> Result<(std::path::PathBuf, std::path::PathBuf), Box<dyn std::error::Error>> {
    let (xlsx, program) = (dir.join("model.xlsx"), dir.join("program"));
    book(&xlsx)?;
    ok(&sheetrs(&[
        "compile",
        xlsx.to_str().expect("path"),
        "--embed-book",
        "-o",
        program.to_str().expect("path"),
    ])?);
    let input = dir.join("in.json");
    std::fs::write(&input, r#"{"Model!A1:A2": [5, 7]}"#)?;
    let (written, outputs) = (dir.join("written.xlsx"), dir.join("written.json"));
    ok(&Command::new(&program)
        .args([
            "--input",
            input.to_str().expect("path"),
            "--output-book",
            written.to_str().expect("path"),
            "--output",
            outputs.to_str().expect("path"),
        ])
        .output()?);
    Ok((written, outputs))
}

#[test]
fn an_artifact_writes_the_outputs_of_a_run_that_writes_the_book() -> TestResult {
    let dir = directory("artifact-book-and-outputs")?;
    let (_, outputs) = artifact_run_writing_both(&dir)?;
    assert_eq!(
        std::fs::read_to_string(&outputs)?,
        "{\"version\":1,\"outputs\":{\"Model!B1\":35.0}}\n"
    );
    Ok(())
}

#[test]
fn an_artifact_writes_the_book_of_a_run_that_writes_the_outputs() -> TestResult {
    let dir = directory("artifact-book-and-outputs-book")?;
    let (written, _) = artifact_run_writing_both(&dir)?;
    assert_eq!(model_value(&written, 0, 1)?, Some(Value::Number(35.0)));
    Ok(())
}

/// The artifact and the payload in `dir` that `sheetrs run` refuses.
fn artifact_and_payload(
    dir: &Directory,
) -> Result<[std::path::PathBuf; 2], Box<dyn std::error::Error>> {
    let artifact = compile_artifact(dir, false)?;
    let xlsx = model_in(dir)?;
    let payload = dir.join("model.shrc");
    ok(&sheetrs(&[
        "compile",
        &xlsx,
        "--payload",
        "-o",
        payload.to_str().expect("path"),
    ])?);
    Ok([artifact, payload])
}

/// What `sheetrs run` writes on the standard error when it refuses `file`.
fn refusal_of_run(file: &Path) -> Result<String, Box<dyn std::error::Error>> {
    let refused = sheetrs(&["run", file.to_str().expect("path")])?;
    assert!(!refused.status.success(), "{}", file.display());
    Ok(String::from_utf8_lossy(&refused.stderr).into_owned())
}

#[test]
fn run_refuses_an_artifact() -> TestResult {
    let dir = directory("run-refuses-artifact")?;
    let [artifact, _] = artifact_and_payload(&dir)?;
    let refused = sheetrs(&["run", artifact.to_str().expect("path")])?;
    assert!(!refused.status.success());
    Ok(())
}

#[test]
fn run_refuses_a_payload() -> TestResult {
    let dir = directory("run-refuses-payload")?;
    let [_, payload] = artifact_and_payload(&dir)?;
    let refused = sheetrs(&["run", payload.to_str().expect("path")])?;
    assert!(!refused.status.success());
    Ok(())
}

#[test]
fn run_says_that_it_executes_a_book_when_it_refuses_an_artifact_or_a_payload() -> TestResult {
    let dir = directory("run-refusal-book")?;
    for file in artifact_and_payload(&dir)? {
        let text = refusal_of_run(&file)?;
        assert!(
            text.contains("`sheetrs run` executes a book"),
            "{}: {text}",
            file.display()
        );
    }
    Ok(())
}

#[test]
fn run_says_that_an_artifact_runs_itself_when_it_refuses_an_artifact_or_a_payload() -> TestResult {
    let dir = directory("run-refusal-artifact")?;
    for file in artifact_and_payload(&dir)? {
        let text = refusal_of_run(&file)?;
        assert!(
            text.contains("an artifact runs itself"),
            "{}: {text}",
            file.display()
        );
    }
    Ok(())
}

#[test]
fn run_says_how_the_runtime_runs_a_payload_when_it_refuses_an_artifact_or_a_payload() -> TestResult
{
    let dir = directory("run-refusal-payload")?;
    for file in artifact_and_payload(&dir)? {
        let text = refusal_of_run(&file)?;
        assert!(
            text.contains("sheetrs-runtime --payload FILE"),
            "{}: {text}",
            file.display()
        );
    }
    Ok(())
}

#[test]
fn the_template_option_of_an_artifact_is_not_an_option_of_run() -> TestResult {
    let dir = directory("run-option-template")?;
    let xlsx = model_in(&dir)?;
    assert!(!sheetrs(&["run", &xlsx, "--template"])?.status.success());
    Ok(())
}

#[test]
fn the_payload_option_of_the_runtime_is_not_an_option_of_run() -> TestResult {
    let dir = directory("run-option-payload")?;
    let xlsx = model_in(&dir)?;
    assert!(
        !sheetrs(&["run", &xlsx, "--payload", "p.shrc"])?
            .status
            .success()
    );
    Ok(())
}

/// A book whose `L!B1` joins the number of `L!A1`, 1.5, to a text, so that it shows the decimal
/// separator of the locale: an XLSX one without a locale, or an ODS one whose document says
/// `locale`.
fn locale_book(path: &Path, locale: Option<&str>) -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("L");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(1.5),
            formula: None,
            stale: false,
        },
    )?;
    builder.set(
        CellPos { row: 0, col: 1 },
        &Cell {
            value: Value::Text("".into()),
            formula: Some(Formula::Text("A1&\"\"".to_owned())),
            stale: true,
        },
    )?;
    builder.finish();
    if let Some(tag) = locale {
        let settings = sheetrs_core::Settings {
            locale: Some(sheetrs_core::Locale::from_tag(tag)?),
            ..workbook.settings().clone()
        };
        workbook.set_settings(settings);
        sheetrs_ods::write(&workbook, std::fs::File::create(path)?)?;
    } else {
        sheetrs_xlsx::write(&workbook, std::fs::File::create(path)?)?;
    }
    Ok(())
}

/// The text of `L!B1` that a command prints, run with the locale variables of the environment
/// set to `es_CO`.
fn joined_text(command: &mut Command) -> Result<String, Box<dyn std::error::Error>> {
    let output = command
        .env("LC_ALL", "es_CO.UTF-8")
        .env("LC_NUMERIC", "es_CO.UTF-8")
        .env("LANG", "es_CO.UTF-8")
        .output()?;
    let value: serde_json::Value = serde_json::from_str(&ok(&output))?;
    Ok(value["outputs"]["L!B1"]
        .as_str()
        .ok_or("L!B1 is not a text")?
        .to_owned())
}

/// The text of `L!B1` that `sheetrs` prints with `arguments`, under an environment that says `es_CO`.
fn joined_by_sheetrs(arguments: &[&str]) -> Result<String, Box<dyn std::error::Error>> {
    let mut command = Command::new(env!("CARGO_BIN_EXE_sheetrs"));
    command.args(arguments);
    joined_text(&mut command)
}

/// The path of the book in `dir` that `locale_book` writes, an XLSX one without a locale or an ODS one that says
/// `es-CO`.
fn locale_book_in(dir: &Directory, ods: bool) -> Result<String, Box<dyn std::error::Error>> {
    let path = dir.join(if ods { "es.ods" } else { "plain.xlsx" });
    locale_book(&path, ods.then_some("es-CO"))?;
    Ok(path.to_str().expect("path").to_owned())
}

/// Without an option, the locale is `en_US`, whatever the environment says.
#[test]
fn a_run_without_a_locale_option_calculates_in_en_us_whatever_the_environment() -> TestResult {
    let dir = directory("locale-default")?;
    let xlsx = locale_book_in(&dir, false)?;
    assert_eq!(joined_by_sheetrs(&["run", &xlsx])?, "1.5");
    Ok(())
}

/// A locale given to a run calculates again only what is pending, so the runs with one calculate all.
#[test]
fn the_locale_option_sets_the_locale_of_a_run() -> TestResult {
    let dir = directory("locale-option")?;
    let xlsx = locale_book_in(&dir, false)?;
    assert_eq!(
        joined_by_sheetrs(&["run", &xlsx, "--locale", "es-CO", "--all"])?,
        "1,5"
    );
    Ok(())
}

/// The language of the text that an ODS book names is not a locale of the calculation.
#[test]
fn the_language_that_an_ods_book_names_is_not_the_locale_of_a_run() -> TestResult {
    let dir = directory("locale-ods")?;
    let ods = locale_book_in(&dir, true)?;
    assert_eq!(joined_by_sheetrs(&["run", &ods])?, "1.5");
    Ok(())
}

#[test]
fn the_locale_option_sets_the_locale_of_a_run_of_an_ods_book() -> TestResult {
    let dir = directory("locale-ods-option")?;
    let ods = locale_book_in(&dir, true)?;
    assert_eq!(
        joined_by_sheetrs(&["run", &ods, "--locale", "es-CO", "--all"])?,
        "1,5"
    );
    Ok(())
}

#[test]
fn an_artifact_compiled_without_a_locale_calculates_in_en_us_whatever_the_environment() -> TestResult
{
    let dir = directory("locale-artifact")?;
    let xlsx = locale_book_in(&dir, false)?;
    let program = dir.join("program");
    ok(&sheetrs(&[
        "compile",
        &xlsx,
        "-o",
        program.to_str().expect("path"),
    ])?);
    assert_eq!(joined_text(&mut Command::new(&program))?, "1.5");
    Ok(())
}

/// Compiles the book at `xlsx` to `program` with the `extra` options.
fn compile_locale(
    xlsx: &str,
    program: &Path,
    extra: &[&str],
) -> Result<Output, Box<dyn std::error::Error>> {
    let mut arguments = vec!["compile", xlsx, "-o", program.to_str().expect("path")];
    arguments.extend_from_slice(extra);
    sheetrs(&arguments)
}

/// The path of a manifest in `dir` that detects what `xlsx` has and says the locale `es-CO`.
fn manifest_with_locale(dir: &Directory, xlsx: &str) -> Result<String, Box<dyn std::error::Error>> {
    let declared = sheetrs(&["manifest", xlsx])?;
    let text = String::from_utf8(declared.stdout)?.replacen('{', "{\"locale\": \"es-CO\",", 1);
    let manifest = dir.join("manifest.json");
    std::fs::write(&manifest, text)?;
    Ok(manifest.to_str().expect("path").to_owned())
}

#[test]
fn a_locale_given_to_compile_is_fixed_in_the_artifact() -> TestResult {
    let dir = directory("locale-compiled")?;
    let xlsx = locale_book_in(&dir, false)?;
    let program = dir.join("program");
    ok(&compile_locale(&xlsx, &program, &["--locale", "es-CO"])?);
    assert_eq!(joined_text(&mut Command::new(&program))?, "1,5");
    Ok(())
}

#[test]
fn the_locale_of_the_manifest_is_fixed_in_the_artifact() -> TestResult {
    let dir = directory("locale-compiled-manifest")?;
    let xlsx = locale_book_in(&dir, false)?;
    let manifest = manifest_with_locale(&dir, &xlsx)?;
    let program = dir.join("program");
    ok(&compile_locale(
        &xlsx,
        &program,
        &["--manifest", &manifest],
    )?);
    assert_eq!(joined_text(&mut Command::new(&program))?, "1,5");
    Ok(())
}

#[test]
fn the_locale_option_of_compile_wins_over_the_locale_of_the_manifest() -> TestResult {
    let dir = directory("locale-compiled-wins")?;
    let xlsx = locale_book_in(&dir, false)?;
    let manifest = manifest_with_locale(&dir, &xlsx)?;
    let program = dir.join("program");
    ok(&compile_locale(
        &xlsx,
        &program,
        &["--manifest", &manifest, "--locale", "en-US"],
    )?);
    assert_eq!(joined_text(&mut Command::new(&program))?, "1.5");
    Ok(())
}

/// A workbook of `S!A1` = `1+1` whose cached value, 99, is trusted unless `--all` says otherwise.
fn cached_book_in(dir: &Directory) -> Result<String, Box<dyn std::error::Error>> {
    let xlsx = dir.join("cached.xlsx");
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(99.0),
            formula: Some(Formula::Text("1+1".into())),
            stale: false,
        },
    )?;
    builder.finish();
    sheetrs_xlsx::write(&workbook, std::fs::File::create(&xlsx)?)?;
    Ok(xlsx.to_str().expect("path").to_owned())
}

#[test]
fn run_trusts_the_cached_value_of_a_formula_the_file_is_trusted_for() -> TestResult {
    let dir = directory("run-cached")?;
    let path = cached_book_in(&dir)?;
    assert_eq!(
        ok(&sheetrs(&["run", &path])?),
        "{\"version\":1,\"outputs\":{\"S!A1\":99.0}}\n"
    );
    Ok(())
}

#[test]
fn all_calculates_the_formulas_whose_cached_value_the_file_is_trusted_for() -> TestResult {
    let dir = directory("run-all")?;
    let path = cached_book_in(&dir)?;
    assert_eq!(
        ok(&sheetrs(&["run", &path, "--all"])?),
        "{\"version\":1,\"outputs\":{\"S!A1\":2.0}}\n"
    );
    Ok(())
}

#[test]
fn run_with_a_locale_calculates_every_formula() -> TestResult {
    let dir = directory("run-locale-all")?;
    let path = cached_book_in(&dir)?;
    assert_eq!(
        ok(&sheetrs(&["run", &path, "--locale", "es-CO"])?),
        "{\"version\":1,\"outputs\":{\"S!A1\":2.0}}\n"
    );
    Ok(())
}

/// The text of `L!B1` of a run of a book with a manifest that says the locale `es-CO`, with the `extra` options.
fn run_with_locale_manifest(extra: &[&str]) -> Result<String, Box<dyn std::error::Error>> {
    let dir = directory("run-locale-manifest")?;
    let xlsx = locale_book_in(&dir, false)?;
    let manifest = manifest_with_locale(&dir, &xlsx)?;
    let mut arguments = vec!["run", &xlsx, "--manifest", &manifest];
    arguments.extend_from_slice(extra);
    joined_by_sheetrs(&arguments)
}

#[test]
fn the_locale_of_the_manifest_of_a_run_is_the_one_of_the_calculation() -> TestResult {
    assert_eq!(run_with_locale_manifest(&[])?, "1,5");
    Ok(())
}

#[test]
fn the_locale_option_wins_over_the_locale_of_the_manifest_of_a_run() -> TestResult {
    assert_eq!(run_with_locale_manifest(&["--locale", "en-US"])?, "1.5");
    Ok(())
}

#[test]
fn now_takes_an_offset_that_starts_with_a_hyphen_in_every_command_that_has_it() -> TestResult {
    let dir = directory("now-negative-offset")?;
    let path = cached_book_in(&dir)?;
    let artifact = dir.join("a.bin");
    let artifact = artifact.to_str().expect("path");
    for arguments in [
        vec!["run", &path, "--now", "-05:00"],
        vec!["run", &path, "--now=-05:00"],
        vec!["lint", &path, "--now", "-05:00"],
        vec!["compile", &path, "-o", artifact, "--now", "-05:00"],
    ] {
        let output = sheetrs(&arguments)?;
        assert!(
            output.status.success(),
            "{arguments:?}: {}",
            String::from_utf8_lossy(&output.stderr)
        );
    }
    Ok(())
}

#[test]
fn a_value_that_starts_with_a_hyphen_is_the_value_of_the_option_before_it() -> TestResult {
    let dir = directory("hyphen-value")?;
    let path = cached_book_in(&dir)?;
    let written = dir.join("-out.json");
    let output = Command::new(env!("CARGO_BIN_EXE_sheetrs"))
        .args(["run", &path, "--output", "-out.json"])
        .current_dir(&*dir)
        .output()?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    assert!(written.exists());
    Ok(())
}

#[test]
fn an_artifact_names_the_argument_it_refuses_as_it_was_written() -> TestResult {
    let dir = directory("artifact-names-argument")?;
    let program = compile_artifact(&dir, false)?;
    for (argument, named) in [
        ("--now=1", "--now=1 is not an option"),
        ("--manifest=x", "--manifest=x is not an option"),
    ] {
        let refused = Command::new(&program).arg(argument).output()?;
        assert_eq!(refused.status.code(), Some(2), "{argument}");
        assert!(
            String::from_utf8_lossy(&refused.stderr).contains(named),
            "{argument}"
        );
    }
    Ok(())
}

#[test]
fn an_artifact_takes_the_short_options_with_their_value_attached() -> TestResult {
    let dir = directory("artifact-short-attached")?;
    let program = compile_artifact(&dir, false)?;
    let written = dir.join("short.json");
    for argument in [
        format!("-o{}", written.display()),
        format!("-o={}", written.display()),
    ] {
        std::fs::remove_file(&written).ok();
        let output = Command::new(&program).arg(&argument).output()?;
        assert!(
            output.status.success(),
            "{argument}: {}",
            String::from_utf8_lossy(&output.stderr)
        );
        assert!(written.exists(), "{argument}");
    }
    Ok(())
}

/// A compilation of the model in `dir` for `target`, with the directory of runtimes `runtimes` in the environment when
/// it is given.
fn compile_for(
    dir: &Directory,
    target: &str,
    runtimes: Option<&std::path::Path>,
) -> Result<Output, Box<dyn std::error::Error>> {
    let xlsx = model_in(dir)?;
    let mut command = Command::new(env!("CARGO_BIN_EXE_sheetrs"));
    command
        .args(["compile", &xlsx, "--target", target, "-o"])
        .arg(dir.join("program"));
    if let Some(runtimes) = runtimes {
        command.env("SHEETRS_RUNTIME_DIR", runtimes);
    }
    Ok(command.output()?)
}

#[test]
fn the_runtime_of_a_target_is_the_one_in_the_directory_of_runtimes_of_that_triple() -> TestResult {
    let dir = directory("runtime-of-target")?;
    let triple = dir.join("runtimes").join("x86_64-unknown-linux-musl");
    std::fs::create_dir_all(&triple)?;
    std::fs::copy(
        env!("CARGO_BIN_EXE_sheetrs-runtime"),
        triple.join("sheetrs-runtime"),
    )?;
    let output = compile_for(
        &dir,
        "x86_64-unknown-linux-musl",
        Some(&dir.join("runtimes")),
    )?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    assert!(dir.join("program").is_file());
    Ok(())
}

#[test]
fn a_target_without_a_runtime_says_where_to_put_it() -> TestResult {
    let dir = directory("runtime-missing")?;
    let output = compile_for(&dir, "aarch64-unknown-linux-gnu", Some(&dir.join("none")))?;
    assert_eq!(output.status.code(), Some(1));
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert!(
        stderr.contains("no runtime for aarch64-unknown-linux-gnu")
            && stderr.contains("$SHEETRS_RUNTIME_DIR/aarch64-unknown-linux-gnu/sheetrs-runtime"),
        "{stderr}"
    );
    Ok(())
}

#[test]
fn compile_has_no_runtime_option() -> TestResult {
    let dir = directory("no-runtime-option")?;
    let xlsx = model_in(&dir)?;
    let refused = sheetrs(&["compile", &xlsx, "--runtime", "x", "-o", "y"])?;
    assert_eq!(refused.status.code(), Some(2));
    Ok(())
}
