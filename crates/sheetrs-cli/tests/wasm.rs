//! The runtime compiled for WebAssembly gives what the native one gives, bit by bit.
#![cfg(not(target_family = "wasm"))]

use std::path::PathBuf;
use std::process::Command;

use sheetrs_compile::{
    Book, BookFormat, Document, Now, Program, RunOptions, Values, compile, read_book, write_book,
};
use sheetrs_core::{Cell, CellPos, CellRef, Formula, NamedExpression, Value, Workbook};

mod scratch;

use scratch::Directory;

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn at(address: &str) -> Result<CellPos, Box<dyn std::error::Error>> {
    let reference = CellRef::from_a1(address)?;
    Ok(CellPos {
        row: reference.row.index,
        col: reference.col.index,
    })
}

/// A workbook with numbers and texts, formulas of several families, errors, a name, an array
/// formula and a chain across sheets.
fn synthetic() -> Result<Workbook, Box<dyn std::error::Error>> {
    let number = |value: f64| Cell {
        value: Value::Number(value),
        formula: None,
        stale: false,
    };
    let text = |value: &str| Cell {
        value: Value::Text(value.into()),
        formula: None,
        stale: false,
    };
    let formula = |body: &str| Cell {
        value: Value::Number(0.0),
        formula: Some(Formula::Text(body.to_owned())),
        stale: true,
    };
    let mut workbook = Workbook::new();
    let mut inputs = workbook.sheet_builder("Inputs");
    for (address, value) in [
        ("A1", 0.05),
        ("A2", 10.0),
        ("A3", 1000.0),
        ("A4", -4.0),
        ("A5", 2.5),
    ] {
        inputs.set(at(address)?, &number(value))?;
    }
    for (address, value) in [("B1", "alpha"), ("B2", "beta"), ("B3", "gamma")] {
        inputs.set(at(address)?, &text(value))?;
    }
    inputs.finish();
    let mut out = workbook.sheet_builder("Out");
    out.fill_array(at("D1")?, at("D3")?, "Inputs!A3:A5*2")?;
    let formulas = [
        ("A1", "PMT(Inputs!A1/12,Inputs!A2*12,-Inputs!A3)"),
        ("A2", "FV(Inputs!A1,Inputs!A2,-100,-Inputs!A3)"),
        ("A3", "SQRT(Inputs!A4)"),
        ("A4", "IFERROR(SQRT(Inputs!A4),-1)"),
        ("A5", "EXP(Inputs!A5)+LN(Inputs!A2)+SIN(Inputs!A1)"),
        ("A6", "Inputs!A2^Inputs!A1"),
        ("A7", "VLOOKUP(Inputs!B2,Inputs!B1:B3,1,0)"),
        ("A8", "MATCH(\"gamma\",Inputs!B1:B3,0)"),
        ("A9", "CONCATENATE(Inputs!B1,\"-\",Inputs!B3)"),
        ("A10", "TEXT(Inputs!A5,\"0.00\")"),
        ("A11", "DATE(2024,2,29)+Inputs!A2"),
        ("A12", "STDEV(Inputs!A1:A5)"),
        ("A13", "SUM(D1:D3)*Rate"),
        ("A14", "1/(Inputs!A2-Inputs!A2)"),
        ("A15", "NOW()-TODAY()"),
        ("A16", "RAND()"),
    ];
    for (address, body) in formulas {
        out.set(at(address)?, &formula(body))?;
    }
    out.finish();
    workbook.define_name(NamedExpression {
        name: "Rate".to_owned(),
        scope: None,
        expression: "Inputs!$A$1".to_owned(),
        hidden: false,
    });
    Ok(workbook)
}

fn run(command: &mut Command) -> TestResult {
    let output = command.output()?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    Ok(())
}

/// The module of the runtime for WebAssembly, built next to the native one: `<target>/debug/` and
/// `<target>/wasm32-wasip1/debug/`.
fn runtime_module() -> Result<PathBuf, Box<dyn std::error::Error>> {
    let cargo = std::env::var("CARGO")?;
    run(Command::new(&cargo).args([
        "build",
        "--locked",
        "--target",
        "wasm32-wasip1",
        "-p",
        "sheetrs-cli",
        "--bin",
        "sheetrs-runtime",
    ]))?;
    let native = PathBuf::from(env!("CARGO_BIN_EXE_sheetrs-runtime"));
    let profile = native.parent().ok_or("no profile directory")?;
    Ok(profile
        .parent()
        .ok_or("no target directory")?
        .join("wasm32-wasip1")
        .join(profile.file_name().ok_or("no profile name")?)
        .join("sheetrs-runtime.wasm"))
}

/// The command that runs a module under Wasmtime in `directory`, mapped as the working one.
fn host(directory: &std::path::Path, module: &std::path::Path) -> Result<Command, std::io::Error> {
    let mut host = Command::new("wasmtime");
    host.current_dir(directory)
        .args(["run", "-S", "inherit-env"])
        .args(["-W", "max-memory-size=2147483648"])
        .args(["-W", "max-wasm-stack=268435456"])
        .args(["--dir", "."]);
    host.arg(module.canonicalize()?);
    Ok(host)
}

#[test]
#[ignore = "needs wasmtime and the wasm32-wasip1 target"]
fn wasm_writes_the_book_the_native_runtime_writes() -> TestResult {
    let wasm = runtime_module()?;
    let directory = Directory::new("wasm-book")?;
    let original = directory.join("original.xlsx");
    write_book(&synthetic()?, BookFormat::Xlsx, &original)?;
    let book = Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: std::fs::read(&original)?,
    };
    let compiled = compile(&mut read_book(&book)?, None, Some(book))?;
    let artifact = directory.join("book.wasm");
    std::fs::write(
        &artifact,
        sheetrs_compile::artifact(&std::fs::read(&wasm)?, &compiled.payload.to_bytes()?),
    )?;
    let scenario = r#"{"Inputs!A1": 0.07, "Inputs!A3": 2500}"#;
    std::fs::write(directory.join("in.json"), scenario)?;
    let options = RunOptions {
        now: Some(Now::Serial(46_000.75)),
        seed: Some(11),
        all: false,
    };
    let whole = Program::load(&compiled.payload)?
        .run_book(&Values::from_json(scenario.as_bytes())?, &options)?;
    write_book(&whole, BookFormat::Xlsx, &directory.join("native.xlsx"))?;
    let mut command = host(&directory, &artifact)?;
    command.args(["--now", "46000.75", "--seed", "11"]);
    command.args(["--input", "in.json", "--output-book", "wasm.xlsx"]);
    run(&mut command)?;
    assert!(
        std::fs::read(directory.join("wasm.xlsx"))?
            == std::fs::read(directory.join("native.xlsx"))?,
        "the book written under WebAssembly is not the one the native runtime writes"
    );
    Ok(())
}

/// Each scenario of inputs gives under WebAssembly the outputs that the native runtime gives: from an artifact when
/// `artifact_module`, and from the module of the runtime that reads the payload otherwise.
fn scenarios_match_native(directory_name: &str, artifact_module: bool) -> TestResult {
    let wasm = runtime_module()?;

    let directory = Directory::new(directory_name)?;
    let compiled = compile(&mut synthetic()?, None, None)?;
    let payload = directory.join("synthetic.shrc");
    std::fs::write(&payload, compiled.payload.to_bytes()?)?;
    let artifact = directory.join("synthetic.wasm");
    let bytes = sheetrs_compile::artifact(&std::fs::read(&wasm)?, &compiled.payload.to_bytes()?);
    std::fs::write(&artifact, bytes)?;

    let scenarios = [
        "{}",
        r#"{"Inputs!A1": 0.07, "Inputs!A3": 2500, "Inputs!B2": "gamma"}"#,
        r#"{"Inputs!A2": 0, "Inputs!A4": 16, "Inputs!B1": "zeta", "Inputs!A5": -1.5}"#,
    ];
    let options = RunOptions {
        now: Some(Now::Serial(46_000.75)),
        seed: Some(11),
        all: false,
    };
    let module = if artifact_module { &artifact } else { &wasm };
    for (index, scenario) in scenarios.iter().enumerate() {
        let input = directory.join(format!("in{index}.json"));
        std::fs::write(&input, scenario)?;
        let mut program = Program::load(&compiled.payload)?;
        let outputs = program.run(&Values::from_json(scenario.as_bytes())?, &options)?;
        let mut expected = serde_json::to_vec(&Document(&outputs))?;
        expected.push(b'\n');
        let mut command = host(&directory, module)?;
        command.args(["--now", "46000.75", "--seed", "11"]);
        command.args(["--input", &format!("in{index}.json")]);
        command.args(["--output", &format!("out{index}.json")]);
        if !artifact_module {
            command.args(["--payload", "synthetic.shrc"]);
        }
        run(&mut command)?;
        assert_eq!(
            std::fs::read(directory.join(format!("out{index}.json")))?,
            expected,
            "scenario {index} under {}",
            module.display()
        );
    }
    Ok(())
}

#[test]
#[ignore = "needs wasmtime and the wasm32-wasip1 target"]
fn a_wasm_artifact_gives_the_outputs_the_native_runtime_gives() -> TestResult {
    scenarios_match_native("wasm-artifact", true)
}

#[test]
#[ignore = "needs wasmtime and the wasm32-wasip1 target"]
fn the_wasm_runtime_gives_the_outputs_the_native_runtime_gives_for_a_payload() -> TestResult {
    scenarios_match_native("wasm-payload", false)
}

/// The module of the runtime for WebAssembly and a directory, with the payloads that `payload` writes.
struct Clock {
    wasm: PathBuf,
    directory: Directory,
}

impl Clock {
    fn new(name: &str) -> Result<Self, Box<dyn std::error::Error>> {
        Ok(Self {
            wasm: runtime_module()?,
            directory: Directory::new(name)?,
        })
    }

    /// The payload of a workbook whose `S!A1` is the formula `body`, compiled with the `now` of its manifest.
    fn payload(
        &self,
        name: &str,
        body: &str,
        now: &str,
    ) -> Result<String, Box<dyn std::error::Error>> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S");
        sheet.set(
            at("A1")?,
            &Cell {
                value: Value::Number(0.0),
                formula: Some(Formula::Text(body.to_owned())),
                stale: true,
            },
        )?;
        sheet.finish();
        let manifest = sheetrs_compile::Manifest::from_json(
            format!(r#"{{"version": 2, "outputs": [{{"ref": "S!A1"}}], "now": "{now}"}}"#)
                .as_bytes(),
        )?;
        let compiled = compile(&mut workbook, Some(&manifest), None)?;
        let file = format!("{name}.shrc");
        std::fs::write(self.directory.join(&file), compiled.payload.to_bytes()?)?;
        Ok(file)
    }

    /// The run of the payload `file` under WebAssembly, with `now` when it is given.
    fn attempt(
        &self,
        file: &str,
        now: Option<&str>,
    ) -> Result<std::process::Output, Box<dyn std::error::Error>> {
        let mut command = host(&self.directory, &self.wasm)?;
        command.args(["--payload", file]);
        if let Some(now) = now {
            command.args(["--now", now]);
        }
        Ok(command.output()?)
    }
}

fn warns(output: &std::process::Output) -> bool {
    String::from_utf8_lossy(&output.stderr).contains("warning: the platform has no local time zone")
}

/// The local clock reads UTC under WebAssembly, which has no time zone to read, and the runtime says so on the standard
/// error when a formula reads the clock.
#[test]
#[ignore = "needs wasmtime and the wasm32-wasip1 target"]
fn wasm_warns_that_the_local_clock_reads_utc() -> TestResult {
    let clock = Clock::new("wasm-clock-local")?;
    let local = clock.payload("local", "NOW()", "local")?;
    let output = clock.attempt(&local, None)?;
    assert!(output.status.success());
    assert!(
        warns(&output),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    Ok(())
}

#[test]
#[ignore = "needs wasmtime and the wasm32-wasip1 target"]
fn wasm_gives_no_warning_for_a_workbook_compiled_with_the_utc_clock() -> TestResult {
    let clock = Clock::new("wasm-clock-utc")?;
    let utc = clock.payload("utc", "NOW()", "utc")?;
    let output = clock.attempt(&utc, None)?;
    assert!(output.status.success());
    assert!(!warns(&output));
    Ok(())
}

#[test]
#[ignore = "needs wasmtime and the wasm32-wasip1 target"]
fn wasm_gives_no_warning_when_the_run_sets_the_utc_clock() -> TestResult {
    let clock = Clock::new("wasm-clock-run-utc")?;
    let local = clock.payload("local", "NOW()", "local")?;
    let output = clock.attempt(&local, Some("utc"))?;
    assert!(output.status.success());
    assert!(!warns(&output));
    Ok(())
}

#[test]
#[ignore = "needs wasmtime and the wasm32-wasip1 target"]
fn wasm_gives_no_warning_when_the_run_sets_a_serial_date() -> TestResult {
    let clock = Clock::new("wasm-clock-run-serial")?;
    let local = clock.payload("local", "NOW()", "local")?;
    let output = clock.attempt(&local, Some("45000.5"))?;
    assert!(output.status.success());
    assert!(!warns(&output));
    Ok(())
}

#[test]
#[ignore = "needs wasmtime and the wasm32-wasip1 target"]
fn wasm_gives_no_warning_for_a_workbook_that_reads_no_clock() -> TestResult {
    let clock = Clock::new("wasm-clock-none")?;
    let reads_no_clock = clock.payload("none", "1+1", "local")?;
    let output = clock.attempt(&reads_no_clock, None)?;
    assert!(output.status.success());
    assert!(!warns(&output));
    Ok(())
}
