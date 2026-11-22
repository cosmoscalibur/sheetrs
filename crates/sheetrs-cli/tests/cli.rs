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

fn ok(output: &Output) -> String {
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    String::from_utf8_lossy(&output.stdout).into_owned()
}

#[test]
fn inspect_compile_run_artifact() -> TestResult {
    let dir = directory("flow")?;
    let (xlsx, manifest, program) = (
        dir.join("model.xlsx"),
        dir.join("m.json"),
        dir.join("program"),
    );
    book(&xlsx)?;
    let xlsx_arg = xlsx.to_str().expect("path");
    ok(&sheetrs(&[
        "inspect",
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
