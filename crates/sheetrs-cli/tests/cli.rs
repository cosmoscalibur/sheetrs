//! The commands, run as the processes they are.
#![cfg(not(target_family = "wasm"))]

use std::path::{Path, PathBuf};
use std::process::{Command, Output, Stdio};

use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn directory(name: &str) -> Result<PathBuf, Box<dyn std::error::Error>> {
    let path = std::env::temp_dir().join(format!("sheetrs-cli-{name}"));
    std::fs::create_dir_all(&path)?;
    Ok(path)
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

fn ok(output: &Output) -> String {
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    String::from_utf8_lossy(&output.stdout).into_owned()
}

#[test]
fn compile_prunes_no_prune_flag() -> TestResult {
    let dir = directory("prune")?;
    let (xlsx, out) = (dir.join("model.xlsx"), dir.join("out.bin"));
    book(&xlsx)?;
    let (xlsx_arg, out_arg) = (xlsx.to_str().expect("path"), out.to_str().expect("path"));
    let done = sheetrs(&["compile", xlsx_arg, "--payload-only", "-o", out_arg])?;
    ok(&done);
    // The label that no formula reads goes: 3 of the 4 cells stay.
    let text = String::from_utf8_lossy(&done.stderr);
    assert!(text.contains("3 of 4 cells kept"), "{text}");
    let refused = sheetrs(&["compile", xlsx_arg, "--prune", "-o", out_arg])?;
    assert!(!refused.status.success());
    assert!(String::from_utf8_lossy(&refused.stderr).contains("--prune is not an option"));
    Ok(())
}

/// A workbook whose only formula is `TODAY()`.
fn today_book(path: &Path) -> TestResult {
    let mut workbook = Workbook::new();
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

/// The value of `T!A1` that `sheetrs run` prints on a system whose time zone is `zone`.
fn run_today(zone: &str, arguments: &[&str]) -> Result<f64, Box<dyn std::error::Error>> {
    let text = ok(&sheetrs_in(zone, arguments)?);
    let value: serde_json::Value = serde_json::from_str(&text)?;
    Ok(value["outputs"]["T!A1"].as_f64().expect("a number"))
}

/// The value of `T!A1` that a payload compiled with `extra` holds.
fn compiled_today(
    dir: &Path,
    book: &Path,
    extra: &[&str],
) -> Result<f64, Box<dyn std::error::Error>> {
    let out = dir.join("today.payload");
    let mut arguments = vec![
        "compile",
        book.to_str().expect("path"),
        "--payload-only",
        "-o",
        out.to_str().expect("path"),
    ];
    arguments.extend_from_slice(extra);
    ok(&sheetrs(&arguments)?);
    let payload = sheetrs_compile::Payload::from_bytes(&std::fs::read(&out)?)?;
    let kept = sheetrs_compile::decode(&payload.model)?;
    let cell = kept
        .sheet("T")
        .and_then(|view| view.get(CellPos { row: 0, col: 0 }))
        .map(|cell| cell.to_cell().value);
    match cell {
        Some(Value::Number(number)) => Ok(number),
        other => Err(format!("{other:?}").into()),
    }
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

#[test]
fn clock_is_local_time_or_utc() -> TestResult {
    let dir = directory("clock")?;
    let book = dir.join("today.xlsx");
    today_book(&book)?;
    let book_arg = book.to_str().expect("path");
    let (east, west) = ("XXX-14", "XXX12");
    // Local time is the default, and a book that runs follows the zone of the system it runs on; `--utc` leaves the zone out.
    is_today(840, || run_today(east, &["run", book_arg]))?;
    is_today(-720, || run_today(west, &["run", book_arg]))?;
    is_today(0, || run_today(east, &["run", book_arg, "--utc"]))?;
    is_today(0, || {
        run_today(east, &["run", book_arg, "--uncompiled", "--utc"])
    })?;
    is_today(840, || run_today(east, &["run", book_arg, "--uncompiled"]))?;
    // An explicit moment wins over either clock.
    assert_eq!(
        run_today(east, &["run", book_arg, "--now", "45000.5"])?,
        45_000.0
    );
    assert_eq!(
        run_today(east, &["run", book_arg, "--utc", "--now", "45000.5"])?,
        45_000.0
    );
    assert_eq!(
        run_today(
            east,
            &["run", book_arg, "--now", "2023-03-15T07:00:00-05:00"]
        )?,
        45_000.0
    );
    // A compiled workbook has the choice that it was compiled with, and local time is the one of the system where it runs.
    let (local, utc) = (dir.join("local.payload"), dir.join("utc.payload"));
    for (payload, extra) in [(&local, vec![]), (&utc, vec!["--utc"])] {
        let mut arguments = vec![
            "compile",
            book_arg,
            "--payload-only",
            "-o",
            payload.to_str().expect("path"),
        ];
        arguments.extend(extra);
        ok(&sheetrs_in(east, &arguments)?);
    }
    is_today(-720, || {
        run_today(west, &["run", local.to_str().expect("path")])
    })?;
    is_today(0, || run_today(west, &["run", utc.to_str().expect("path")]))?;
    assert_eq!(
        run_today(
            west,
            &["run", utc.to_str().expect("path"), "--now", "50000.5"]
        )?,
        50_000.0
    );
    assert_eq!(
        compiled_today(&dir, &book, &["--now", "50000.5"])?,
        50_000.0
    );
    // What is chosen when compiling does not change when running, and a value that does not read is refused.
    for arguments in [
        vec!["run", utc.to_str().expect("path"), "--utc"],
        vec!["run", local.to_str().expect("path"), "--utc"],
        vec!["run", book_arg, "--utc-offset", "0"],
        vec!["compile", book_arg, "--utc-offset", "0"],
        vec!["run", book_arg, "--now", "x"],
        vec!["compile", book_arg, "--now", "x"],
    ] {
        assert!(!sheetrs(&arguments)?.status.success(), "{arguments:?}");
    }
    Ok(())
}

#[test]
fn manifest_compile_run_artifact() -> TestResult {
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
    // `run` compiles a workbook in memory.
    let direct = ok(&sheetrs(&[
        "run",
        xlsx_arg,
        "--input",
        input.to_str().expect("path"),
    ])?);
    assert!(direct.contains(r#""Model!B1":35.0"#));
    std::fs::remove_dir_all(dir)?;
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
    std::fs::remove_dir_all(dir)?;
    Ok(())
}

#[test]
fn no_payload_bad_arguments_fail() -> TestResult {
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

    // Running gives it too, from a book compiled in memory and from a payload.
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
    std::fs::remove_dir_all(dir)?;
    Ok(())
}

/// The flow without compiling is `sheetrs run --uncompiled`, and the artifact that carries the file
/// writes the book and the outputs of one run.
#[test]
fn uncompiled_flow_is_a_run_of_sheetrs() -> TestResult {
    let dir = directory("uncompiled")?;
    let (xlsx, program) = (dir.join("model.xlsx"), dir.join("program"));
    book(&xlsx)?;
    let xlsx_arg = xlsx.to_str().expect("path");
    ok(&sheetrs(&[
        "compile",
        xlsx_arg,
        "--embed-book",
        "--runtime",
        env!("CARGO_BIN_EXE_sheetrs-runtime"),
        "-o",
        program.to_str().expect("path"),
    ])?);
    let input = dir.join("in.json");
    std::fs::write(&input, r#"{"Model!A1:A2": [5, 7]}"#)?;
    let input_arg = input.to_str().expect("path");

    let compiled = ok(&Command::new(&program)
        .args(["--input", input_arg])
        .output()?);
    let uncompiled = ok(&sheetrs(&[
        "run",
        xlsx_arg,
        "--uncompiled",
        "--input",
        input_arg,
    ])?);
    assert_eq!(compiled, uncompiled);
    // The uncompiled flow gives JSON only: the flags that write a book or print an artifact's parts are refused.
    for flag in [["--output-book", "out.xlsx"], ["--payload", "p.shrc"]] {
        assert!(
            !sheetrs(&["run", xlsx_arg, "--uncompiled", flag[0], flag[1]])?
                .status
                .success(),
            "{flag:?}"
        );
    }
    for flag in ["--manifest", "--template"] {
        assert!(
            !sheetrs(&["run", xlsx_arg, "--uncompiled", flag])?
                .status
                .success(),
            "{flag}"
        );
    }
    // With the manifest of the artifact, the detection is not part of the run.
    let manifest = dir.join("m.json");
    std::fs::write(
        &manifest,
        ok(&Command::new(&program).arg("--manifest").output()?),
    )?;
    let declared = ok(&sheetrs(&[
        "run",
        xlsx_arg,
        "--uncompiled",
        "--manifest-file",
        manifest.to_str().expect("path"),
        "--input",
        input_arg,
    ])?);
    assert_eq!(compiled, declared);
    let alone = sheetrs(&[
        "run",
        xlsx_arg,
        "--manifest-file",
        manifest.to_str().expect("path"),
    ])?;
    assert!(!alone.status.success());

    // The book and the outputs come from one run.
    let (written, outputs) = (dir.join("written.xlsx"), dir.join("written.json"));
    ok(&Command::new(&program)
        .args([
            "--input",
            input_arg,
            "--output-book",
            written.to_str().expect("path"),
            "--output",
            outputs.to_str().expect("path"),
        ])
        .output()?);
    assert_eq!(std::fs::read_to_string(&outputs)?, compiled);
    let back = sheetrs_xlsx::read(std::fs::File::open(&written)?)?;
    let model = back.sheet("Model").expect("sheet");
    assert_eq!(
        model
            .get(CellPos { row: 0, col: 1 })
            .map(|cell| cell.to_cell().value),
        Some(Value::Number(35.0))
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
    assert_eq!(run(&["run", xlsx_arg, "--uncompiled"])?, "1.5");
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
