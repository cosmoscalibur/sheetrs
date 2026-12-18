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

#[test]
fn compile_prunes_what_no_formula_reads() -> TestResult {
    let dir = directory("prune")?;
    let (xlsx, out) = (dir.join("model.xlsx"), dir.join("out.bin"));
    book(&xlsx)?;
    let (xlsx_arg, out_arg) = (xlsx.to_str().expect("path"), out.to_str().expect("path"));
    let done = sheetrs(&["compile", xlsx_arg, "--payload-only", "-o", out_arg])?;
    ok(&done);
    // The label that no formula reads goes: 3 of the 4 cells stay.
    let text = String::from_utf8_lossy(&done.stderr);
    assert!(text.contains("3 of 4 cells kept"), "{text}");
    Ok(())
}

#[test]
fn compile_refuses_the_prune_flag() -> TestResult {
    let dir = directory("prune-flag")?;
    let (xlsx, out) = (dir.join("model.xlsx"), dir.join("out.bin"));
    book(&xlsx)?;
    let refused = sheetrs(&[
        "compile",
        xlsx.to_str().expect("path"),
        "--prune",
        "--payload-only",
        "-o",
        out.to_str().expect("path"),
    ])?;
    assert_eq!(refused.status.code(), Some(1));
    assert!(String::from_utf8_lossy(&refused.stderr).contains("--prune is not an option"));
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

/// A timestamp given to `--now` is a day of the date system of the workbook: the same moment is 1462 days earlier in a
/// workbook of the 1904 system, and a serial is the one that the workbook has.
#[test]
fn a_timestamp_of_now_is_a_serial_of_the_date_system_of_the_workbook() -> TestResult {
    let dir = directory("now-1904")?;
    let book = dir.join("today-1904.xlsx");
    today_book_of(&book, sheetrs_core::DateSystem::Date1904)?;
    let book_arg = book.to_str().expect("path");
    for now in ["2023-03-15T12:00", "2023-03-15T23:00:00-05:00"] {
        assert_eq!(
            run_today("XXX0", &["run", book_arg, "--now", now])?,
            45_000.0 - 1462.0,
            "{now}"
        );
    }
    assert_eq!(
        run_today("XXX0", &["run", book_arg, "--now", "43538.5"])?,
        43_538.0
    );
    // The compilation takes the moment in the same system.
    let payload = dir.join("today-1904.payload");
    let payload_arg = payload.to_str().expect("path");
    ok(&sheetrs(&[
        "compile",
        book_arg,
        "--payload-only",
        "--now",
        "2023-03-15T12:00",
        "-o",
        payload_arg,
    ])?);
    assert_eq!(payload_today("XXX0", payload_arg, &[])?, 45_000.0 - 1462.0);
    assert_eq!(
        payload_today("XXX0", payload_arg, &["--now", "2023-03-16"])?,
        45_001.0 - 1462.0
    );
    Ok(())
}

/// With no `--now` the clock is the local one of the system that runs, with each of the forms of `--now` that are a
/// clock, and a timestamp is the date and the time that it writes, whatever its offset and the zone of the system.
#[test]
fn now_is_the_local_clock_unless_it_says_otherwise() -> TestResult {
    let dir = directory("now-forms")?;
    let book = dir.join("today.xlsx");
    today_book(&book)?;
    let book_arg = book.to_str().expect("path");
    let (east, west) = ("XXX-14", "XXX12");
    let run = |zone: &str, now: Option<&str>| {
        let mut arguments = vec!["run", book_arg];
        if let Some(now) = now {
            arguments.extend(["--now", now]);
        }
        run_today(zone, &arguments)
    };
    is_today(840, || run(east, None))?;
    is_today(-720, || run(west, None))?;
    is_today(840, || run(east, Some("local")))?;
    is_today(0, || run(east, Some("utc")))?;
    is_today(0, || run(west, Some("utc")))?;
    is_today(330, || run(west, Some("+05:30")))?;
    is_today(-180, || run(east, Some("-03:00")))?;
    for now in ["45000.5", "2023-03-15T12:00", "2023-03-15T23:00:00-05:00"] {
        assert_eq!(run(east, Some(now))?, 45_000.0, "{now}");
    }
    Ok(())
}

/// A compiled workbook keeps the `--now` it was compiled with unresolved: a clock is read again in each run, in the
/// zone where it runs, and a timestamp or a serial date is the moment of every run. The `--now` of a run wins.
#[test]
fn a_compiled_workbook_keeps_the_now_it_was_compiled_with() -> TestResult {
    let dir = directory("now-compiled")?;
    let book = dir.join("today.xlsx");
    today_book(&book)?;
    let book_arg = book.to_str().expect("path");
    let (east, west) = ("XXX-14", "XXX12");
    let compile = |name: &str, now: Option<&str>| -> Result<String, Box<dyn std::error::Error>> {
        let payload = dir.join(format!("{name}.payload"));
        let payload_arg = payload.to_str().expect("path").to_owned();
        let mut arguments = vec!["compile", book_arg, "--payload-only", "-o", &payload_arg];
        if let Some(now) = now {
            arguments.extend(["--now", now]);
        }
        ok(&sheetrs_in(east, &arguments)?);
        Ok(payload_arg)
    };
    let local = compile("local", None)?;
    let utc = compile("utc", Some("utc"))?;
    let offset = compile("offset", Some("+05:30"))?;
    let stamp = compile("stamp", Some("2023-03-15T23:00:00-05:00"))?;
    let serial = compile("serial", Some("50000.5"))?;
    is_today(-720, || payload_today(west, &local, &[]))?;
    is_today(0, || payload_today(west, &utc, &[]))?;
    is_today(330, || payload_today(west, &offset, &[]))?;
    assert_eq!(payload_today(west, &stamp, &[])?, 45_000.0);
    assert_eq!(payload_today(west, &serial, &[])?, 50_000.0);
    is_today(-720, || payload_today(west, &utc, &["--now", "local"]))?;
    is_today(0, || payload_today(west, &local, &["--now", "utc"]))?;
    assert_eq!(payload_today(west, &utc, &["--now", "50000.5"])?, 50_000.0);
    // The payload states what was given, and nothing when nothing was.
    let manifest =
        |payload: &str| ok(&runtime_in(west, &["--payload", payload, "--manifest"]).expect("runs"));
    assert!(manifest(&utc).contains(r#""now": "utc""#));
    assert!(manifest(&offset).contains(r#""now": "+05:30""#));
    assert!(manifest(&stamp).contains(r#""now": "2023-03-15T23:00:00""#));
    assert!(manifest(&serial).contains(r#""now": 50000.5"#));
    assert!(!manifest(&local).contains("now"));
    Ok(())
}

/// A compilation for WebAssembly takes any `--now`, the local clock included.
#[test]
fn compile_for_webassembly_takes_the_local_clock() -> TestResult {
    let dir = directory("now-wasm-target")?;
    let book = dir.join("today.xlsx");
    today_book(&book)?;
    let payload = dir.join("wasm.payload");
    let base = [
        "compile",
        book.to_str().expect("path"),
        "--payload-only",
        "--target",
        "wasm32-wasip1",
        "-o",
        payload.to_str().expect("path"),
    ];
    ok(&sheetrs(&base)?);
    ok(&sheetrs(&[&base[..], &["--now", "local"]].concat())?);
    Ok(())
}

/// `--local` is not an option, and a `--now` that is not a clock, an offset, a timestamp or a serial date is refused.
#[test]
fn an_option_that_does_not_exist_or_a_now_that_does_not_read_is_refused() -> TestResult {
    let dir = directory("now-refused")?;
    let book = dir.join("today.xlsx");
    today_book(&book)?;
    let book_arg = book.to_str().expect("path");
    for arguments in [
        vec!["run", book_arg, "--local"],
        vec!["compile", book_arg, "--local", "-o", "unused"],
        vec!["run", book_arg, "--now", "x"],
        vec!["run", book_arg, "--now", "Local"],
        vec!["run", book_arg, "--now", "+25:00"],
        vec!["run", book_arg, "--now", "2023-13-45"],
        vec!["compile", book_arg, "--now", "x", "-o", "unused"],
    ] {
        assert!(!sheetrs(&arguments)?.status.success(), "{arguments:?}");
    }
    Ok(())
}

/// The help of the command names the forms of `--now`.
#[test]
fn help_names_the_forms_of_now() -> TestResult {
    let help = ok(&sheetrs(&["--help"])?);
    for word in [
        "--now MOMENT",
        "local",
        "utc",
        "+05:30",
        "2026-11-27T14:30:00",
        "serial",
    ] {
        assert!(help.contains(word), "{word}");
    }
    assert!(
        !help
            .split_whitespace()
            .any(|word| word.trim_matches(['[', ']']) == "--local")
    );
    Ok(())
}

#[test]
fn a_manifest_and_a_compile_make_an_artifact_that_runs() -> TestResult {
    let dir = directory("flow")?;
    let (xlsx, manifest, program) = (
        dir.join("model.xlsx"),
        dir.join("m.json"),
        dir.join("program"),
    );
    book(&xlsx)?;
    let xlsx_arg = xlsx.to_str().expect("path");
    ok(&sheetrs(&[
        "manifest",
        xlsx_arg,
        "-o",
        manifest.to_str().expect("path"),
    ])?);
    let detected = std::fs::read_to_string(&manifest)?;
    assert!(
        detected.contains("Model!B1") && detected.contains("Model!A1:A2"),
        "{detected}"
    );

    let runtime = env!("CARGO_BIN_EXE_sheetrs-runtime");
    ok(&sheetrs(&[
        "compile",
        xlsx_arg,
        "--manifest",
        manifest.to_str().expect("path"),
        "--embed-book",
        "--runtime",
        runtime,
        "-o",
        program.to_str().expect("path"),
    ])?);

    // The artifact runs by itself: inputs from a file, outputs on the standard output.
    let input = dir.join("in.json");
    std::fs::write(&input, r#"{"Model!A1:A2": [5, 7]}"#)?;
    let output = Command::new(&program)
        .args(["--input", input.to_str().expect("path")])
        .output()?;
    assert!(ok(&output).contains(r#""Model!B1":35.0"#));

    // Inputs on the standard input, outputs in a file.
    let out = dir.join("out.json");
    let mut child = Command::new(&program)
        .args(["--input", "-", "--output", out.to_str().expect("path")])
        .stdin(Stdio::piped())
        .spawn()?;
    std::io::Write::write_all(
        &mut child.stdin.take().expect("stdin"),
        br#"{"Model!A1:A2": [1, 1]}"#,
    )?;
    assert!(child.wait()?.success());
    assert!(std::fs::read_to_string(&out)?.contains(r#""Model!B1":1.0"#));

    // A whole workbook with the inputs applied and calculated again.
    let whole = dir.join("whole.xlsx");
    ok(&Command::new(&program)
        .args([
            "--input",
            input.to_str().expect("path"),
            "--output-book",
            whole.to_str().expect("path"),
        ])
        .output()?);
    let back = sheetrs_xlsx::read(std::fs::File::open(&whole)?)?;
    let cell = back
        .sheet("Model")
        .and_then(|s| s.get(CellPos { row: 0, col: 1 }))
        .map(|c| c.to_cell().value);
    assert_eq!(cell, Some(Value::Number(35.0)));

    // Without the embedded workbook there is no book to write.
    let bare = dir.join("bare");
    ok(&sheetrs(&[
        "compile",
        xlsx_arg,
        "--runtime",
        runtime,
        "-o",
        bare.to_str().expect("path"),
    ])?);
    let refused = Command::new(&bare)
        .args(["--output-book", whole.to_str().expect("path")])
        .output()?;
    assert!(!refused.status.success());
    assert!(String::from_utf8_lossy(&refused.stderr).contains("--embed-book"));

    // The values of the inputs, as input data.
    let template = ok(&Command::new(&program).arg("--template").output()?);
    assert!(
        template.contains(r#""Model!A1:A2":[[2.0],[3.0]]"#),
        "{template}"
    );
    // The manifest is part of the program.
    assert!(ok(&Command::new(&program).arg("--manifest").output()?).contains("Model!B1"));
    Ok(())
}

/// The manifest goes to the standard output without `-o` and with `-o -`, as the outputs of a run do,
/// and to the file that `-o` names.
#[test]
fn manifest_goes_to_stdout_unless_a_file_is_named() -> TestResult {
    let dir = directory("manifest-output")?;
    let xlsx = dir.join("model.xlsx");
    book(&xlsx)?;
    let xlsx_arg = xlsx.to_str().expect("path");
    let printed = ok(&sheetrs(&["manifest", xlsx_arg])?);
    assert!(printed.contains("Model!B1"), "{printed}");
    let dash = Command::new(env!("CARGO_BIN_EXE_sheetrs"))
        .args(["manifest", xlsx_arg, "-o", "-"])
        .current_dir(&*dir)
        .output()?;
    assert_eq!(ok(&dash), printed);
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
        "--payload-only",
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
fn a_runtime_without_payload_and_bad_arguments_fail() -> TestResult {
    let output = Command::new(env!("CARGO_BIN_EXE_sheetrs-runtime")).output()?;
    assert!(!output.status.success());
    assert!(String::from_utf8_lossy(&output.stderr).contains("no compiled workbook"));
    assert_eq!(sheetrs(&["nothing"])?.status.code(), Some(2));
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

#[test]
fn macro_warning_on_stderr_when_a_cell_uses_a_macro() -> TestResult {
    let dir = directory("macro-warning")?;
    let (used, plain, payload) = (
        dir.join("used.ods"),
        dir.join("plain.ods"),
        dir.join("used.shrc"),
    );
    macro_book(&used, "MYMACRO([.B1])")?;
    macro_book(&plain, "[.B1]*2")?;
    let warned = |output: &Output| {
        String::from_utf8_lossy(&output.stderr).contains(
            "warning: Macros disabled: Macros are disabled due to the Macro Security settings.",
        )
    };
    let path = |path: &Path| path.to_str().expect("path").to_owned();

    // Compiling gives the warning when a cell that stays uses a macro, and not otherwise.
    let output = sheetrs(&[
        "compile",
        &path(&used),
        "--payload-only",
        "-o",
        &path(&payload),
    ])?;
    assert!(output.status.success() && warned(&output));
    let output = sheetrs(&[
        "compile",
        &path(&plain),
        "--payload-only",
        "-o",
        &path(&payload),
    ])?;
    assert!(output.status.success() && !warned(&output));

    // Running gives it too, from a book and from a payload.
    assert!(warned(&sheetrs(&["run", &path(&used)])?));
    assert!(!warned(&sheetrs(&["run", &path(&plain)])?));
    sheetrs(&[
        "compile",
        &path(&used),
        "--payload-only",
        "-o",
        &path(&payload),
    ])?;
    let output = Command::new(env!("CARGO_BIN_EXE_sheetrs-runtime"))
        .args(["--payload", &path(&payload)])
        .output()?;
    assert!(output.status.success() && warned(&output));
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
        "--runtime",
        env!("CARGO_BIN_EXE_sheetrs-runtime"),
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
    assert_eq!(run, "{\"version\":1,\"outputs\":{\"Model!B1\":35.0}}\n");
    Ok(())
}

#[test]
fn run_calculates_a_book_with_the_inputs_it_is_given() -> TestResult {
    let dir = directory("run-book")?;
    let xlsx = dir.join("model.xlsx");
    book(&xlsx)?;
    let xlsx_arg = xlsx.to_str().expect("path");
    // The detected manifest has the formula as its output and the constants that it reads as its inputs.
    assert_eq!(
        ok(&sheetrs(&["run", xlsx_arg])?),
        "{\"version\":1,\"outputs\":{\"Model!B1\":6.0}}\n"
    );
    // The input comes from the standard input and the outputs go to a file.
    let out = dir.join("out.json");
    let mut child = Command::new(env!("CARGO_BIN_EXE_sheetrs"))
        .args(["run", xlsx_arg, "--input", "-", "--output"])
        .arg(&out)
        .stdin(Stdio::piped())
        .spawn()?;
    std::io::Write::write_all(
        &mut child.stdin.take().expect("stdin"),
        br#"{"Model!A1:A2": [4, 4]}"#,
    )?;
    assert!(child.wait()?.success());
    assert_eq!(
        std::fs::read_to_string(&out)?,
        "{\"version\":1,\"outputs\":{\"Model!B1\":16.0}}\n"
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
        r#"{"version": 2, "inputs": [{"ref": "Model!A1"}], "outputs": [{"ref": "Model!B1"}, {"ref": "Model!A1"}]}"#,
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
fn the_book_that_run_writes_has_the_calculated_values_and_the_whole_workbook() -> TestResult {
    let dir = directory("run-output-book")?;
    ok(&run_with_book(&dir, "written.xlsx", None)?);
    let written = dir.join("written.xlsx");
    assert_eq!(model_value(&written, 0, 1)?, Some(Value::Number(35.0)));
    assert_eq!(model_value(&written, 0, 0)?, Some(Value::Number(5.0)));
    // The label that no formula reads is in the book, which is not pruned.
    assert_eq!(
        model_value(&written, 5, 5)?,
        Some(Value::Text("label".into()))
    );
    Ok(())
}

#[test]
fn the_data_output_of_a_run_that_writes_a_book_is_the_one_of_the_book() -> TestResult {
    let dir = directory("run-book-and-outputs")?;
    let outputs = dir.join("written.json");
    ok(&run_with_book(&dir, "written.xlsx", Some(&outputs))?);
    assert_eq!(
        std::fs::read_to_string(&outputs)?,
        "{\"version\":1,\"outputs\":{\"Model!B1\":35.0}}\n"
    );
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
    assert!(dir.join("written.xlsx").is_file());
    Ok(())
}

#[test]
fn an_output_book_with_an_extension_that_is_no_format_has_the_format_of_the_book() -> TestResult {
    let dir = directory("run-book-format")?;
    ok(&run_with_book(&dir, "written.dat", None)?);
    assert_eq!(
        model_value(&dir.join("written.dat"), 0, 1)?,
        Some(Value::Number(35.0))
    );
    Ok(())
}

#[test]
fn an_output_that_is_no_place_of_the_book_fails_and_writes_no_book() -> TestResult {
    let dir = directory("run-bad-output")?;
    let (xlsx, manifest, written) = (
        dir.join("model.xlsx"),
        dir.join("m.json"),
        dir.join("written.xlsx"),
    );
    book(&xlsx)?;
    std::fs::write(
        &manifest,
        r#"{"version": 2, "outputs": [{"ref": "Nowhere!A1"}]}"#,
    )?;
    let refused = sheetrs(&[
        "run",
        xlsx.to_str().expect("path"),
        "--manifest",
        manifest.to_str().expect("path"),
        "--output-book",
        written.to_str().expect("path"),
    ])?;
    assert_eq!(refused.status.code(), Some(1));
    assert!(
        String::from_utf8_lossy(&refused.stderr).contains("Nowhere"),
        "{}",
        String::from_utf8_lossy(&refused.stderr)
    );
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
        r#"{"version": 2, "inputs": [{"ref": "model!A1"}], "outputs": [{"ref": "model!A1"}, {"ref": "model!B1"}]}"#,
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
fn the_seed_fixes_the_result_of_rand() -> TestResult {
    let seven = run_formula("RAND()", &["--seed", "7"])?;
    assert_eq!(seven, run_formula("RAND()", &["--seed", "7"])?);
    assert_ne!(seven, run_formula("RAND()", &["--seed", "8"])?);
    assert_eq!(
        seven,
        "{\"version\":1,\"outputs\":{\"S!A1\":0.3898297483912715}}\n"
    );
    Ok(())
}

#[test]
fn an_artifact_writes_the_book_and_the_outputs_of_one_run() -> TestResult {
    let dir = directory("artifact-book-and-outputs")?;
    let (xlsx, program) = (dir.join("model.xlsx"), dir.join("program"));
    book(&xlsx)?;
    ok(&sheetrs(&[
        "compile",
        xlsx.to_str().expect("path"),
        "--embed-book",
        "--runtime",
        env!("CARGO_BIN_EXE_sheetrs-runtime"),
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
    assert_eq!(
        std::fs::read_to_string(&outputs)?,
        "{\"version\":1,\"outputs\":{\"Model!B1\":35.0}}\n"
    );
    assert_eq!(model_value(&written, 0, 1)?, Some(Value::Number(35.0)));
    Ok(())
}

#[test]
fn run_refuses_an_artifact_and_a_payload_and_says_how_they_run() -> TestResult {
    let dir = directory("run-refuses")?;
    let (xlsx, artifact, payload) = (
        dir.join("model.xlsx"),
        dir.join("program"),
        dir.join("model.shrc"),
    );
    book(&xlsx)?;
    let xlsx_arg = xlsx.to_str().expect("path");
    ok(&sheetrs(&[
        "compile",
        xlsx_arg,
        "--runtime",
        env!("CARGO_BIN_EXE_sheetrs-runtime"),
        "-o",
        artifact.to_str().expect("path"),
    ])?);
    ok(&sheetrs(&[
        "compile",
        xlsx_arg,
        "--payload-only",
        "-o",
        payload.to_str().expect("path"),
    ])?);
    for file in [&artifact, &payload] {
        let refused = sheetrs(&["run", file.to_str().expect("path")])?;
        assert!(!refused.status.success(), "{}", file.display());
        let text = String::from_utf8_lossy(&refused.stderr);
        assert!(
            text.contains("`sheetrs run` executes a book")
                && text.contains("an artifact runs itself")
                && text.contains("sheetrs-runtime --payload FILE"),
            "{text}"
        );
    }
    Ok(())
}

#[test]
fn the_options_of_an_artifact_are_not_options_of_run() -> TestResult {
    let dir = directory("run-options")?;
    let xlsx = dir.join("model.xlsx");
    book(&xlsx)?;
    let xlsx_arg = xlsx.to_str().expect("path");
    for extra in [vec!["--template"], vec!["--payload", "p.shrc"]] {
        let mut arguments = vec!["run", xlsx_arg];
        arguments.extend(&extra);
        assert!(!sheetrs(&arguments)?.status.success(), "{extra:?}");
    }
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

#[test]
fn the_locale_comes_from_the_option_and_never_from_the_book_or_the_environment() -> TestResult {
    let dir = directory("locale")?;
    let (xlsx, ods, program) = (
        dir.join("plain.xlsx"),
        dir.join("es.ods"),
        dir.join("program"),
    );
    locale_book(&xlsx, None)?;
    locale_book(&ods, Some("es-CO"))?;
    let (xlsx_arg, ods_arg) = (xlsx.to_str().expect("path"), ods.to_str().expect("path"));
    let run = |arguments: &[&str]| {
        let mut command = Command::new(env!("CARGO_BIN_EXE_sheetrs"));
        command.args(arguments);
        joined_text(&mut command)
    };
    // Without an option, `en_US`, whatever the environment says. A locale
    // given to a run calculates again only what is pending, so the runs with one calculate all.
    assert_eq!(run(&["run", xlsx_arg])?, "1.5");
    assert_eq!(
        run(&["run", xlsx_arg, "--locale", "es-CO", "--all"])?,
        "1,5"
    );
    // The language of the text that an ODS book names is not a locale of the calculation.
    assert_eq!(run(&["run", ods_arg])?, "1.5");
    assert_eq!(run(&["run", ods_arg, "--locale", "es-CO", "--all"])?, "1,5");
    // An artifact under the same environment.
    ok(&sheetrs(&[
        "compile",
        xlsx_arg,
        "--runtime",
        env!("CARGO_BIN_EXE_sheetrs-runtime"),
        "-o",
        program.to_str().expect("path"),
    ])?);
    assert_eq!(joined_text(&mut Command::new(&program))?, "1.5");
    Ok(())
}

#[test]
fn a_locale_given_to_compile_is_fixed_in_the_artifact() -> TestResult {
    let dir = directory("locale_compiled")?;
    let (xlsx, program, manifest) = (
        dir.join("plain.xlsx"),
        dir.join("program"),
        dir.join("manifest.json"),
    );
    locale_book(&xlsx, None)?;
    let xlsx_arg = xlsx.to_str().expect("path");
    let compile = |extra: &[&str]| {
        let mut arguments = vec![
            "compile",
            xlsx_arg,
            "--runtime",
            env!("CARGO_BIN_EXE_sheetrs-runtime"),
            "-o",
            program.to_str().expect("path"),
        ];
        arguments.extend_from_slice(extra);
        sheetrs(&arguments)
    };
    ok(&compile(&["--locale", "es-CO"])?);
    assert_eq!(joined_text(&mut Command::new(&program))?, "1,5");
    // The manifest says it too, and the option wins over it.
    let declared = sheetrs(&["manifest", xlsx_arg])?;
    let text = String::from_utf8(declared.stdout)?.replacen('{', "{\"locale\": \"es-CO\",", 1);
    std::fs::write(&manifest, text)?;
    ok(&compile(&["--manifest", manifest.to_str().expect("path")])?);
    assert_eq!(joined_text(&mut Command::new(&program))?, "1,5");
    ok(&compile(&[
        "--manifest",
        manifest.to_str().expect("path"),
        "--locale",
        "en-US",
    ])?);
    assert_eq!(joined_text(&mut Command::new(&program))?, "1.5");
    Ok(())
}

#[test]
fn all_calculates_the_formulas_whose_cached_value_the_file_is_trusted_for() -> TestResult {
    let dir = directory("run-all")?;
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
    let path = xlsx.to_str().expect("path");
    assert_eq!(
        ok(&sheetrs(&["run", path])?),
        "{\"version\":1,\"outputs\":{\"S!A1\":99.0}}\n"
    );
    assert_eq!(
        ok(&sheetrs(&["run", path, "--all"])?),
        "{\"version\":1,\"outputs\":{\"S!A1\":2.0}}\n"
    );
    Ok(())
}

#[test]
fn the_locale_option_wins_over_the_locale_of_the_manifest_of_a_run() -> TestResult {
    let dir = directory("run-locale-manifest")?;
    let (xlsx, manifest) = (dir.join("plain.xlsx"), dir.join("manifest.json"));
    locale_book(&xlsx, None)?;
    let xlsx_arg = xlsx.to_str().expect("path");
    let detected = sheetrs(&["manifest", xlsx_arg])?;
    let text = String::from_utf8(detected.stdout)?.replacen('{', "{\"locale\": \"es-CO\",", 1);
    std::fs::write(&manifest, text)?;
    let manifest_arg = manifest.to_str().expect("path");
    let run = |extra: &[&str]| {
        let mut command = Command::new(env!("CARGO_BIN_EXE_sheetrs"));
        command.args(["run", xlsx_arg, "--manifest", manifest_arg]);
        command.args(extra);
        joined_text(&mut command)
    };
    assert_eq!(run(&[])?, "1,5");
    assert_eq!(run(&["--locale", "en-US"])?, "1.5");
    Ok(())
}
