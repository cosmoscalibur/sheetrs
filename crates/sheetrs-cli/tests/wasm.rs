//! The runtime compiled for WebAssembly gives what the native one gives, bit by bit.
#![cfg(not(target_family = "wasm"))]

use std::path::PathBuf;
use std::process::Command;

use sheetrs_compile::{Clock, Document, Program, RunOptions, Values, compile};
use sheetrs_core::{Cell, CellPos, CellRef, Formula, NamedExpression, Value, Workbook};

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

#[test]
#[ignore = "needs wasmtime and the wasm32-wasip1 target"]
fn wasm_matches_native() -> TestResult {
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
    // The wasm build is next to the native one: `<target>/debug/` and `<target>/wasm32-wasip1/debug/`.
    let native = PathBuf::from(env!("CARGO_BIN_EXE_sheetrs-runtime"));
    let profile = native.parent().ok_or("no profile directory")?;
    let wasm = profile
        .parent()
        .ok_or("no target directory")?
        .join("wasm32-wasip1")
        .join(profile.file_name().ok_or("no profile name")?)
        .join("sheetrs-runtime.wasm");

    let directory = PathBuf::from("/tmp/sheetrs-cli-wasm");
    std::fs::create_dir_all(&directory)?;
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
        now: Clock::Fixed(46_000.75),
        seed: Some(11),
        locale: None,
        all: false,
    };
    for (index, scenario) in scenarios.iter().enumerate() {
        let input = directory.join(format!("in{index}.json"));
        std::fs::write(&input, scenario)?;
        let mut program = Program::load(&compiled.payload)?;
        let outputs = program.run(&Values::from_json(scenario.as_bytes())?, &options)?;
        let mut expected = serde_json::to_vec(&Document(&outputs))?;
        expected.push(b'\n');
        for module in [&artifact, &wasm] {
            let mut host = Command::new("wasmtime");
            host.current_dir(&directory)
                .args(["run", "-S", "inherit-env"])
                .args(["-W", "max-memory-size=2147483648"])
                .args(["-W", "max-wasm-stack=268435456"])
                .args(["--dir", "."]);
            host.arg(module.canonicalize()?);
            host.args(["--now", "46000.75", "--seed", "11"]);
            host.args(["--input", &format!("in{index}.json")]);
            host.args(["--output", &format!("out{index}.json")]);
            if module == &wasm {
                host.args(["--payload", "synthetic.shrc"]);
            }
            run(&mut host)?;
            assert_eq!(
                std::fs::read(directory.join(format!("out{index}.json")))?,
                expected,
                "scenario {index} under {}",
                module.display()
            );
        }
    }
    std::fs::remove_dir_all(directory)?;
    Ok(())
}
