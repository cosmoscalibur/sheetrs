//! A compiled workbook gives what the workbook gives without compiling it: the same inputs put in
//! the same workbook, with what is pending calculated, are the same bytes as the compiled run.

use std::collections::BTreeMap;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_compile::{
    Book, BookFormat, Data, Manifest, Now, Program, RunOptions, Scalar, Target, Values, compile,
    detect, read_book, reference_run, write_book,
};
use sheetrs_core::{
    Cell, CellPos, CellRef, Formula, LineAttrs, LineVisibility, NamedExpression, Value, Workbook,
};

mod paths;

type TestResult = Result<(), Box<dyn std::error::Error>>;

/// What a cell of a test workbook holds.
#[derive(Clone)]
enum CellInput {
    Number(f64),
    /// Text, or a formula when it starts with `=`.
    Text(String),
}

/// A sheet of the tests: its name and its cells by address.
struct SheetSpec {
    name: String,
    cells: BTreeMap<String, CellInput>,
}

/// A workbook of the tests, with formulas in the grammar `;` between arguments and `$Sheet.A1`.
struct Spec {
    sheets: Vec<SheetSpec>,
    /// A name and its expression.
    names: Vec<(&'static str, &'static str)>,
    /// An array formula: sheet, range and formula.
    arrays: Vec<(&'static str, &'static str, &'static str)>,
    /// Rows hidden by hand: sheet and the rows from one.
    hidden: Vec<(&'static str, &'static str)>,
    /// What each scenario puts in: sheet, cell and value.
    scenarios: Vec<Vec<(&'static str, &'static str, CellInput)>>,
}

fn sheet(name: &str, cells: &[(&str, CellInput)]) -> SheetSpec {
    SheetSpec {
        name: name.to_owned(),
        cells: cells
            .iter()
            .map(|(address, content)| ((*address).to_owned(), content.clone()))
            .collect::<BTreeMap<_, _>>(),
    }
}

fn n(value: f64) -> CellInput {
    CellInput::Number(value)
}

fn t(value: &str) -> CellInput {
    CellInput::Text(value.to_owned())
}

fn at(address: &str) -> Result<CellPos, Box<dyn std::error::Error>> {
    let reference = CellRef::from_a1(address)?;
    Ok(CellPos {
        row: reference.row.index,
        col: reference.col.index,
    })
}

/// A formula of the grammar of the oracle as XLSX writes it.
fn to_xlsx(body: &str) -> String {
    let mut out = String::new();
    let mut chars = body.chars().peekable();
    while let Some(c) = chars.next() {
        match c {
            ';' => out.push(','),
            '$' if chars.peek().is_some_and(char::is_ascii_uppercase) => {
                let mut name = String::new();
                while let Some(next) = chars.next_if(char::is_ascii_alphanumeric) {
                    name.push(next);
                }
                if chars.next_if_eq(&'.').is_some() {
                    out.push_str(&name);
                    out.push('!');
                } else {
                    out.push('$');
                    out.push_str(&name);
                }
            }
            other => out.push(other),
        }
    }
    out
}

fn rows_of(rows: &str) -> (u32, u32) {
    let (first, last) = rows.split_once(':').unwrap_or((rows, rows));
    (
        first.parse::<u32>().unwrap_or(1) - 1,
        last.parse::<u32>().unwrap_or(1) - 1,
    )
}

impl Spec {
    /// The workbook of the engine, with the formulas as the file holds them.
    fn workbook(&self) -> Result<Workbook, Box<dyn std::error::Error>> {
        let mut workbook = Workbook::new();
        for spec in &self.sheets {
            let mut builder = workbook.sheet_builder(spec.name.clone());
            for (name, range, body) in &self.arrays {
                if *name == spec.name {
                    let (first, last) = range.split_once(':').unwrap_or((range, range));
                    builder.fill_array(
                        at(first)?,
                        at(last)?,
                        &to_xlsx(body.trim_start_matches('=')),
                    )?;
                }
            }
            for (name, rows) in &self.hidden {
                if *name == spec.name {
                    let (first, last) = rows_of(rows);
                    builder.set_row_run(
                        first,
                        last,
                        &LineAttrs {
                            visibility: LineVisibility::Hidden,
                            ..LineAttrs::default()
                        },
                    );
                }
            }
            for (address, content) in &spec.cells {
                let cell = match content {
                    CellInput::Number(number) => Cell {
                        value: Value::Number(*number),
                        formula: None,
                        stale: false,
                    },
                    CellInput::Text(text) => match text.strip_prefix('=') {
                        Some(body) => Cell {
                            value: Value::Number(0.0),
                            formula: Some(Formula::Text(to_xlsx(body))),
                            stale: true,
                        },
                        None => Cell {
                            value: Value::Text(text.as_str().into()),
                            formula: None,
                            stale: false,
                        },
                    },
                };
                builder.set(at(address)?, &cell)?;
            }
            builder.finish();
        }
        for (name, expression) in &self.names {
            workbook.define_name(NamedExpression {
                name: (*name).to_owned(),
                scope: None,
                expression: to_xlsx(expression),
                base: sheetrs_core::CellPos { row: 0, col: 0 },
                base_sheet: 0,
                hidden: false,
            });
        }
        Ok(workbook)
    }
}

fn scenario_inputs(scenario: &[(&str, &str, CellInput)]) -> Values {
    Values(
        scenario
            .iter()
            .map(|(sheet_name, address, value)| {
                let scalar = match value {
                    CellInput::Number(number) => Scalar::Number(*number),
                    CellInput::Text(text) if text.is_empty() => Scalar::Empty,
                    CellInput::Text(text) => Scalar::Text(text.clone()),
                };
                (format!("{sheet_name}!{address}"), Data::Cell(scalar))
            })
            .collect(),
    )
}

fn options() -> RunOptions {
    RunOptions {
        now: Some(Now::Serial(46_000.5)),
        seed: Some(1),
        all: false,
    }
}

/// The cells of an output as the rows of scalars that a run gives.
fn rows_of_data(data: &Data) -> Vec<Vec<Scalar>> {
    match data {
        Data::Cell(scalar) => vec![vec![scalar.clone()]],
        Data::Table(rows) => rows.clone(),
    }
}

/// The cells of an output read from a workbook.
fn rows_of_workbook(workbook: &Workbook, target: &Target) -> Vec<Vec<Scalar>> {
    (target.first.row..=target.last.row)
        .map(|row| {
            (target.first.col..=target.last.col)
                .map(|col| {
                    workbook
                        .sheet(&target.sheet)
                        .and_then(|view| view.get(CellPos { row, col }))
                        .map_or(Scalar::Empty, |cell| Scalar::of(&cell.value))
                })
                .collect()
        })
        .collect()
}

/// Where the workbook that is compiled comes from.
#[derive(Clone, Copy)]
enum Source {
    /// The engine builds it.
    Built,
    /// The engine writes it in a format with its results cached, and a reader reads the file.
    Saved(BookFormat),
}

/// Writes the workbook in `format` with the results it calculates; returns the file.
fn save(book: &Spec, label: &str, format: BookFormat) -> Result<Book, Box<dyn std::error::Error>> {
    let mut workbook = book.workbook()?;
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(46_000.5),
            all: true,
        },
    )?;
    let path = paths::unique_path(&format!("equiv_{label}"), format.extension());
    write_book(&workbook, format, &path)?;
    let bytes = std::fs::read(&path)?;
    std::fs::remove_file(path)?;
    Ok(Book {
        format,
        sheet: String::new(),
        bytes,
    })
}

/// What a comparison of the compiled workbook with the workbook checks.
#[derive(Clone, Copy, PartialEq)]
enum Check {
    /// The outputs of each scenario, with the formulas that are pending calculated.
    Run,
    /// The outputs of each scenario, with every formula calculated.
    Everything,
    /// The whole workbook that the compiled form writes holds the outputs that it gives.
    WholeBook,
}

/// Puts each scenario in the compiled workbook and in the workbook as it was before compiling it,
/// and compares, byte by byte, what both give for every output in the way that `check` says.
fn assert_compiled_matches_the_workbook(
    book: &Spec,
    manifest: Option<&Manifest>,
    label: &str,
    source: Source,
    check: Check,
) -> Result<(), Box<dyn std::error::Error>> {
    let (mut workbook, embedded) = match source {
        Source::Built => (book.workbook()?, None),
        Source::Saved(format) => {
            let file = save(book, label, format)?;
            (read_book(&file)?, Some(file))
        }
    };
    let compiled = compile(&mut workbook, manifest, embedded.clone())?;
    let targets: Vec<Target> = Manifest::from_json(&compiled.payload.manifest)?
        .outputs
        .places()?
        .into_iter()
        .map(|(_, target)| target)
        .collect();
    let mut scenarios: Vec<&[(&str, &str, CellInput)]> = vec![&[]];
    scenarios.extend(book.scenarios.iter().map(Vec::as_slice));
    let mut base = None;
    for (index, scenario) in scenarios.iter().enumerate() {
        let inputs = scenario_inputs(scenario);
        // Each scenario starts from the compiled workbook, not from the one before.
        let mut program = Program::load(&compiled.payload)?;
        let original = match &embedded {
            Some(file) => read_book(file)?,
            None => book.workbook()?,
        };
        match check {
            Check::Run => {
                let (want, _) =
                    reference_run(&compiled.payload.manifest, original, &inputs, &options())?;
                let want = serde_json::to_string(&want)?;
                let got = serde_json::to_string(&program.run(&inputs, &options())?)?;
                assert_eq!(got, want, "{label} scenario {index}");
                assert!(!got.contains("#NAME?"), "{label} scenario {index}: {got}");
                // A scenario that changes no output proves nothing.
                match &base {
                    None => base = Some(got),
                    Some(first) => {
                        assert_ne!(&got, first, "{label} scenario {index}: no output changes");
                    }
                }
            }
            Check::Everything => {
                let everything = RunOptions {
                    all: true,
                    ..options()
                };
                let (want, _) =
                    reference_run(&compiled.payload.manifest, original, &inputs, &everything)?;
                let got = Program::load(&compiled.payload)?.run(&inputs, &everything)?;
                assert_eq!(
                    serde_json::to_string(&got)?,
                    serde_json::to_string(&want)?,
                    "{label} scenario {index}"
                );
            }
            Check::WholeBook => {
                assert!(embedded.is_some(), "{label} has no file to write");
                let whole = program.run_book(&inputs, &options())?;
                let written: Vec<Vec<Vec<Scalar>>> = targets
                    .iter()
                    .map(|target| rows_of_workbook(&whole, target))
                    .collect();
                let given: Vec<Vec<Vec<Scalar>>> = program
                    .run(&inputs, &options())?
                    .0
                    .iter()
                    .map(|(_, data)| rows_of_data(data))
                    .collect();
                assert_eq!(written, given, "{label} scenario {index}");
            }
        }
    }
    Ok(())
}

/// The workbook built by the engine, compiled with the manifest that it detects, gives what the workbook gives.
fn assert_compiled_matches_the_workbook_built(book: &Spec, label: &str) -> TestResult {
    assert_compiled_matches_the_workbook(book, None, label, Source::Built, Check::Run)
}

/// The workbook built by the engine, compiled with only the first output of the manifest that it detects, gives what
/// the workbook gives.
fn assert_compiled_first_output_matches_the_workbook(book: &Spec, label: &str) -> TestResult {
    let mut declared = detect(&book.workbook()?)?;
    declared.outputs.refs.truncate(1);
    assert_compiled_matches_the_workbook(
        book,
        Some(&declared),
        &format!("{label}_first"),
        Source::Built,
        Check::Run,
    )
}

/// The workbook is a file that the engine wrote, which the artifact carries and writes again.
fn assert_compiled_matches_the_workbook_saved(
    book: &Spec,
    label: &str,
    format: BookFormat,
) -> TestResult {
    assert_compiled_matches_the_workbook(
        book,
        None,
        &format!("{label}_{}", format.extension()),
        Source::Saved(format),
        Check::Run,
    )
}

fn finance() -> Spec {
    Spec {
        sheets: vec![
            sheet(
                "Inputs",
                &[
                    ("A1", n(0.05)),
                    ("A2", n(10.0)),
                    ("A3", n(1000.0)),
                    ("A4", n(100.0)),
                    ("A5", n(200.0)),
                    ("A6", n(300.0)),
                    ("A7", n(400.0)),
                    ("A8", n(500.0)),
                    ("C1", t("a label nothing reads")),
                    ("D9", n(99.0)),
                ],
            ),
            sheet(
                "Calc",
                &[
                    ("B1", t("=PMT($Inputs.A1/12;$Inputs.A2*12;-$Inputs.A3)")),
                    ("B2", t("=FV($Inputs.A1;$Inputs.A2;-100;-$Inputs.A3)")),
                    ("B3", t("=NPV($Inputs.A1;$Inputs.A4:A8)")),
                    ("B4", t("=SUM($Inputs.A4:A8)*Growth")),
                    ("B5", t("=IF(B3>1000;\"rich\";\"poor\")")),
                    ("B6", t("=B1/($Inputs.A2-$Inputs.A2)")),
                    ("B7", t("=IFERROR(B6;-1)")),
                    ("B8", t("=ROUND(B3;2)")),
                    ("B9", t("=B8+B4")),
                ],
            ),
        ],
        names: vec![("Growth", "$Inputs.$A$1")],
        arrays: vec![],
        hidden: vec![],
        scenarios: vec![
            vec![("Inputs", "A1", n(0.07)), ("Inputs", "A3", n(2500.0))],
            vec![("Inputs", "A1", n(0.0)), ("Inputs", "A2", n(1.0))],
            vec![
                ("Inputs", "A4", n(-100.0)),
                ("Inputs", "A8", n(-50.5)),
                ("Inputs", "A2", n(30.0)),
            ],
            vec![("Inputs", "A2", n(0.0)), ("Inputs", "A1", n(0.123_456_789))],
        ],
    }
}

fn lookups() -> Spec {
    Spec {
        sheets: vec![
            sheet(
                "Data",
                &[
                    ("A1", n(1.0)),
                    ("A2", n(2.0)),
                    ("A3", n(3.0)),
                    ("A4", n(4.0)),
                    ("A5", n(5.0)),
                    ("B1", n(10.0)),
                    ("B2", n(20.0)),
                    ("B3", n(30.0)),
                    ("B4", n(40.0)),
                    ("B5", n(50.0)),
                    ("C1", t("alpha")),
                    ("C2", t("beta")),
                    ("C3", t("gamma")),
                    ("D1", n(1.5)),
                    ("D2", n(2.5)),
                    ("D3", n(3.5)),
                ],
            ),
            sheet(
                "Inputs",
                &[("A1", n(3.0)), ("A2", t("beta")), ("A3", n(25.0))],
            ),
            sheet(
                "Out",
                &[
                    ("A1", t("=VLOOKUP($Inputs.A1;$Data.A1:B5;2;0)")),
                    ("A2", t("=MATCH($Inputs.A2;$Data.C1:C3;0)")),
                    (
                        "A3",
                        t("=INDEX($Data.D1:D3;MATCH($Inputs.A2;$Data.C1:C3;0))"),
                    ),
                    ("A4", t("=SUMIF($Data.B1:B5;\">\"&$Inputs.A3)")),
                    ("A5", t("=COUNTIF($Data.B1:B5;\">\"&$Inputs.A3)")),
                    ("A6", t("=SUMPRODUCT($Data.A1:A5;$Data.B1:B5)")),
                    ("A7", t("=VLOOKUP(99;$Data.A1:B5;2;0)")),
                    ("A8", t("=IFERROR(A7;\"none\")")),
                    ("A9", t("=ISNA(A7)")),
                    ("A10", t("=A1&\"-\"&$Inputs.A2")),
                ],
            ),
        ],
        names: vec![],
        arrays: vec![],
        hidden: vec![],
        scenarios: vec![
            vec![("Inputs", "A1", n(5.0))],
            vec![("Inputs", "A1", n(9.0)), ("Inputs", "A2", t("zeta"))],
            vec![("Inputs", "A2", t("gamma")), ("Inputs", "A3", n(0.0))],
            vec![
                ("Data", "B2", n(-20.0)),
                ("Data", "C2", t("delta")),
                ("Inputs", "A3", n(1000.0)),
            ],
        ],
    }
}

fn text_and_dates() -> Spec {
    Spec {
        sheets: vec![
            sheet(
                "Inputs",
                &[
                    ("A1", t("Hello")),
                    ("A2", t("World")),
                    ("A3", n(2024.0)),
                    ("A4", n(2.0)),
                    ("A5", n(29.0)),
                    ("A6", n(1234.5678)),
                ],
            ),
            sheet(
                "Out",
                &[
                    ("A1", t("=CONCATENATE($Inputs.A1;\" \";$Inputs.A2)")),
                    ("A2", t("=LEFT($Inputs.A1;3)")),
                    ("A3", t("=LEN($Inputs.A1&$Inputs.A2)")),
                    ("A4", t("=UPPER($Inputs.A2)")),
                    ("A5", t("=DATE($Inputs.A3;$Inputs.A4;$Inputs.A5)")),
                    ("A6", t("=YEAR(A5)")),
                    ("A7", t("=EDATE(A5;1)")),
                    ("A8", t("=TEXT($Inputs.A6;\"0.00\")")),
                    ("A9", t("=TEXT(A5;\"yyyy-mm-dd\")")),
                    ("A10", t("=ROUND($Inputs.A6;2)")),
                    ("A11", t("=WEEKDAY(A5)")),
                    ("A12", t("=VALUE(\"12\")+$Inputs.A4")),
                    ("A13", t("=$Inputs.A1+1")),
                ],
            ),
        ],
        names: vec![],
        arrays: vec![],
        hidden: vec![],
        scenarios: vec![
            vec![("Inputs", "A1", t("Calc")), ("Inputs", "A2", t("sheet"))],
            vec![
                ("Inputs", "A3", n(2023.0)),
                ("Inputs", "A4", n(2.0)),
                ("Inputs", "A5", n(29.0)),
            ],
            vec![("Inputs", "A6", n(-0.005)), ("Inputs", "A4", n(13.0))],
            vec![("Inputs", "A1", t("")), ("Inputs", "A5", n(0.0))],
        ],
    }
}

fn math_and_arrays() -> Spec {
    Spec {
        sheets: vec![
            sheet(
                "Inputs",
                &[
                    ("A1", n(2.0)),
                    ("A2", n(3.0)),
                    ("A3", n(-4.0)),
                    ("A4", n(0.5)),
                ],
            ),
            sheet(
                "Out",
                &[
                    ("A1", t("=POWER($Inputs.A1;$Inputs.A2)")),
                    ("A2", t("=SQRT($Inputs.A3)")),
                    ("A3", t("=SQRT(ABS($Inputs.A3))")),
                    ("A4", t("=EXP($Inputs.A4)")),
                    ("A5", t("=LN($Inputs.A1)")),
                    ("A6", t("=SIN($Inputs.A4)")),
                    ("A7", t("=ATAN2($Inputs.A1;$Inputs.A2)")),
                    ("A8", t("=MOD($Inputs.A3;$Inputs.A2)")),
                    ("A9", t("=$Inputs.A1^$Inputs.A4")),
                    ("A10", t("=AVERAGE($Inputs.A1:A4)")),
                    ("A11", t("=STDEV($Inputs.A1:A4)")),
                    ("A12", t("=MAX($Inputs.A1:A4)-MIN($Inputs.A1:A4)")),
                    ("A13", t("=SUM(C1:C3)")),
                ],
            ),
        ],
        names: vec![],
        arrays: vec![("Out", "C1:C3", "=$Inputs.A1:A3*2")],
        hidden: vec![],
        scenarios: vec![
            vec![("Inputs", "A1", n(10.0)), ("Inputs", "A4", n(1.25))],
            vec![("Inputs", "A3", n(16.0)), ("Inputs", "A2", n(0.0))],
            vec![("Inputs", "A1", n(-1.0)), ("Inputs", "A4", n(-0.5))],
        ],
    }
}

fn sheets_names_and_hidden_rows() -> Spec {
    Spec {
        sheets: vec![
            sheet(
                "S1",
                &[
                    ("A1", n(1.0)),
                    ("A2", n(2.0)),
                    ("A3", n(4.0)),
                    ("A4", n(8.0)),
                    ("A5", n(16.0)),
                    ("A6", n(32.0)),
                    ("C1", n(3.0)),
                ],
            ),
            sheet(
                "S2",
                &[
                    ("B1", t("=SUBTOTAL(109;$S1.A1:A6)")),
                    ("B2", t("=SUBTOTAL(9;$S1.A1:A6)")),
                    ("B3", t("=B1*Factor")),
                ],
            ),
            sheet(
                "S3",
                &[("A1", t("=$S2.B3+$S2.B2")), ("A2", t("=A1/Factor"))],
            ),
        ],
        names: vec![("Factor", "$S1.$C$1")],
        arrays: vec![],
        hidden: vec![("S1", "2:3")],
        scenarios: vec![
            vec![("S1", "C1", n(10.0)), ("S1", "A6", n(64.0))],
            vec![("S1", "C1", n(0.0))],
        ],
    }
}

/// The first column of an output that the compiled workbook gives for the inputs it was made with.
fn output_column(
    spec: &Spec,
    key: &str,
    source: Source,
    label: &str,
) -> Result<Vec<Scalar>, Box<dyn std::error::Error>> {
    let (mut workbook, embedded) = match source {
        Source::Built => (spec.workbook()?, None),
        Source::Saved(format) => {
            let file = save(spec, label, format)?;
            (read_book(&file)?, Some(file))
        }
    };
    let compiled = compile(&mut workbook, None, embedded)?;
    let values = Program::load(&compiled.payload)?.run(&Values::default(), &options())?;
    values
        .0
        .iter()
        .find(|(name, _)| name == key)
        .map(|(_, data)| {
            rows_of_data(data)
                .into_iter()
                .map(|row| row[0].clone())
                .collect()
        })
        .ok_or_else(|| {
            format!(
                "{key} is not an output of {:?}",
                values.0.iter().map(|(name, _)| name).collect::<Vec<_>>()
            )
            .into()
        })
}

fn number(value: f64) -> Scalar {
    Scalar::Number(value)
}

fn string(value: &str) -> Scalar {
    Scalar::Text(value.to_owned())
}

fn error(code: &str) -> Scalar {
    Scalar::Error(code.to_owned())
}

/// Whether `found` is `expected` to the 9th decimal.
fn close(found: &Scalar, expected: f64) -> bool {
    matches!(found, Scalar::Number(number) if (number - expected).abs() < 1e-9)
}

/// The formula of each cell of `column` and the value that it defines; a failure names the formula.
fn assert_defined(column: &[Scalar], formulas: &[&str], defined: &[Scalar]) {
    assert_eq!(column.len(), defined.len());
    for ((found, expected), formula) in column.iter().zip(defined).zip(formulas) {
        assert_eq!(found, expected, "{formula}");
    }
}

/// Equivalence with the workbook does not tell a result that both get wrong: the lookups give the
/// values that their formulas define.
fn assert_lookups_are_defined(column: &[Scalar]) {
    assert_defined(
        column,
        &[
            "VLOOKUP of a key that is there",
            "MATCH of a text",
            "INDEX with MATCH",
            "SUMIF with a text criterion",
            "COUNTIF with a text criterion",
            "SUMPRODUCT",
            "VLOOKUP of a key that is not there",
            "IFERROR of the lookup that fails",
            "ISNA of the lookup that fails",
            "a lookup joined to a text",
        ],
        &[
            number(30.0),
            number(2.0),
            number(2.5),
            number(120.0),
            number(3.0),
            number(550.0),
            error("#N/A"),
            string("none"),
            Scalar::Bool(true),
            string("30-beta"),
        ],
    );
}

/// The texts and the dates of the workbook give the values that their formulas define: 29 February
/// 2024 is the serial 45351 of the date system of 1899-12-30 and a Thursday.
fn assert_texts_and_dates_are_defined(column: &[Scalar]) {
    assert_defined(
        column,
        &[
            "CONCATENATE",
            "LEFT",
            "LEN of a join",
            "UPPER",
            "DATE",
            "YEAR",
            "EDATE",
            "TEXT with a number format",
            "TEXT with a date format",
            "ROUND",
            "WEEKDAY",
            "VALUE added to a number",
            "a text added to a number",
        ],
        &[
            string("Hello World"),
            string("Hel"),
            number(10.0),
            string("WORLD"),
            number(45_351.0),
            number(2024.0),
            number(45_380.0),
            string("1234.57"),
            string("2024-02-29"),
            number(1234.57),
            number(5.0),
            number(14.0),
            error("#VALUE!"),
        ],
    );
}

#[test]
fn compiled_lookups_give_the_defined_values() -> TestResult {
    assert_lookups_are_defined(&output_column(&lookups(), "Out!A1:A10", Source::Built, "")?);
    Ok(())
}

#[test]
fn compiled_lookups_of_an_xlsx_file_give_the_defined_values() -> TestResult {
    assert_lookups_are_defined(&output_column(
        &lookups(),
        "Out!A1:A10",
        Source::Saved(BookFormat::Xlsx),
        "defined_lookups",
    )?);
    Ok(())
}

#[test]
fn compiled_lookups_of_an_ods_file_give_the_defined_values() -> TestResult {
    assert_lookups_are_defined(&output_column(
        &lookups(),
        "Out!A1:A10",
        Source::Saved(BookFormat::Ods),
        "defined_lookups",
    )?);
    Ok(())
}

#[test]
fn compiled_texts_and_dates_give_the_defined_values() -> TestResult {
    assert_texts_and_dates_are_defined(&output_column(
        &text_and_dates(),
        "Out!A1:A13",
        Source::Built,
        "",
    )?);
    Ok(())
}

#[test]
fn compiled_texts_and_dates_of_an_xlsx_file_give_the_defined_values() -> TestResult {
    assert_texts_and_dates_are_defined(&output_column(
        &text_and_dates(),
        "Out!A1:A13",
        Source::Saved(BookFormat::Xlsx),
        "defined_dates",
    )?);
    Ok(())
}

#[test]
fn compiled_texts_and_dates_of_an_ods_file_give_the_defined_values() -> TestResult {
    assert_texts_and_dates_are_defined(&output_column(
        &text_and_dates(),
        "Out!A1:A13",
        Source::Saved(BookFormat::Ods),
        "defined_dates",
    )?);
    Ok(())
}

/// The column of the mathematical functions of the workbook.
fn math_column() -> Result<Vec<Scalar>, Box<dyn std::error::Error>> {
    output_column(&math_and_arrays(), "Out!A1:A13", Source::Built, "")
}

/// The mathematical functions give the values of their definitions.
#[test]
fn compiled_math_gives_the_defined_values() -> TestResult {
    let column = math_column()?;
    assert_eq!(column[0], number(8.0), "row 0");
    assert_eq!(column[1], error("Err:502"), "row 1");
    assert_eq!(column[2], number(2.0), "row 2");
    let defined = [
        (3, 1.648_721_270_700_128_2),
        (4, std::f64::consts::LN_2),
        (5, 0.479_425_538_604_203),
        (6, 0.982_793_723_247_329),
        (8, std::f64::consts::SQRT_2),
        (9, 0.375),
        (10, 3.092_329_219_213_245),
    ];
    for (at, expected) in defined {
        assert!(close(&column[at], expected), "{at}: {:?}", column[at]);
    }
    assert_eq!(column[7], number(2.0), "row 7");
    assert_eq!(column[11], number(7.0), "row 11");
    Ok(())
}

/// The array formula of the workbook sums to the double of the inputs it reads.
#[test]
fn compiled_array_formula_gives_the_defined_values() -> TestResult {
    assert_eq!(math_column()?[12], number(2.0));
    Ok(())
}

/// A hidden row is out of `SUBTOTAL(109)` and in `SUBTOTAL(9)`: 1 + 8 + 16 + 32 without the rows 2 and 3, and the sum
/// of all six.
#[test]
fn compiled_subtotal_leaves_out_a_row_hidden_by_hand_only_with_109() -> TestResult {
    assert_eq!(
        output_column(
            &sheets_names_and_hidden_rows(),
            "S2!B1:B3",
            Source::Built,
            ""
        )?[..2],
        [number(57.0), number(63.0)]
    );
    Ok(())
}

/// The chain of sheets and a name calculates from the subtotals: the last cell of the second sheet.
#[test]
fn compiled_chain_gives_the_defined_value_of_the_second_sheet() -> TestResult {
    assert_eq!(
        output_column(
            &sheets_names_and_hidden_rows(),
            "S2!B1:B3",
            Source::Built,
            ""
        )?[2],
        number(171.0)
    );
    Ok(())
}

/// The chain of sheets and a name calculates from the subtotals: the third sheet.
#[test]
fn compiled_chain_gives_the_defined_values_of_the_third_sheet() -> TestResult {
    assert_eq!(
        output_column(
            &sheets_names_and_hidden_rows(),
            "S3!A1:A2",
            Source::Built,
            ""
        )?,
        [number(234.0), number(78.0)]
    );
    Ok(())
}

/// The cells that a formula only probes, in the order of the formulas.
fn probe_column() -> Result<Vec<Scalar>, Box<dyn std::error::Error>> {
    let (book, manifest) = probes()?;
    let mut workbook = book.workbook()?;
    let compiled = compile(&mut workbook, Some(&manifest), None)?;
    let values = Program::load(&compiled.payload)?.run(&Values::default(), &options())?;
    Ok(values
        .0
        .iter()
        .flat_map(|(_, data)| rows_of_data(data))
        .map(|row| row[0].clone())
        .collect())
}

#[test]
fn compiled_probe_of_a_formula_in_a_condition_gives_the_branch_it_defines() -> TestResult {
    assert_eq!(probe_column()?[0], number(5.0));
    Ok(())
}

#[test]
fn compiled_isformula_of_a_formula_is_true() -> TestResult {
    assert_eq!(probe_column()?[1], Scalar::Bool(true));
    Ok(())
}

#[test]
fn compiled_isformula_of_a_constant_is_false() -> TestResult {
    assert_eq!(probe_column()?[2], Scalar::Bool(false));
    Ok(())
}

#[test]
fn compiled_row_of_an_empty_cell_gives_its_row() -> TestResult {
    assert_eq!(probe_column()?[3], number(10.0));
    Ok(())
}

#[test]
fn compiled_formulatext_gives_the_text_of_the_formula() -> TestResult {
    let column = probe_column()?;
    assert!(
        matches!(&column[4], Scalar::Text(text) if text.starts_with('=') && text.ends_with("A1+1")),
        "{:?}",
        column[4]
    );
    Ok(())
}

#[test]
fn compiled_rows_of_a_range_only_probed_gives_its_rows() -> TestResult {
    assert_eq!(probe_column()?[5], number(15.0));
    Ok(())
}

/// The column of the financial formulas of the workbook: 1000 over 120 months at 5 % a year, 1000 compounded 10 years
/// with 100 paid in each year, the net present value of 100 to 500 at 5 %, the sum of them times 5 %, and the same value
/// rounded.
fn finance_column() -> Result<Vec<Scalar>, Box<dyn std::error::Error>> {
    output_column(&finance(), "Calc!B1:B9", Source::Built, "")
}

#[test]
fn compiled_pmt_gives_the_defined_annuity() -> TestResult {
    let column = finance_column()?;
    assert!(close(&column[0], 10.606_551_523_907_555), "{:?}", column[0]);
    Ok(())
}

#[test]
fn compiled_fv_gives_the_defined_future_value() -> TestResult {
    let column = finance_column()?;
    assert!(close(&column[1], 2_886.683_880_332_326), "{:?}", column[1]);
    Ok(())
}

#[test]
fn compiled_npv_gives_the_defined_net_present_value() -> TestResult {
    let column = finance_column()?;
    assert!(
        close(&column[2], 1_256.639_343_640_130_2),
        "{:?}",
        column[2]
    );
    Ok(())
}

#[test]
fn compiled_sum_times_a_name_gives_the_defined_value() -> TestResult {
    assert_eq!(finance_column()?[3], number(75.0));
    Ok(())
}

#[test]
fn compiled_if_gives_the_branch_that_the_condition_picks() -> TestResult {
    assert_eq!(finance_column()?[4], string("rich"));
    Ok(())
}

#[test]
fn compiled_division_by_zero_gives_the_error() -> TestResult {
    assert_eq!(finance_column()?[5], error("#DIV/0!"));
    Ok(())
}

#[test]
fn compiled_iferror_replaces_the_error_of_a_formula() -> TestResult {
    assert_eq!(finance_column()?[6], number(-1.0));
    Ok(())
}

#[test]
fn compiled_round_gives_the_defined_value() -> TestResult {
    assert_eq!(finance_column()?[7], number(1_256.64));
    Ok(())
}

#[test]
fn compiled_sum_of_a_rounded_value_and_a_sum_gives_the_defined_value() -> TestResult {
    let column = finance_column()?;
    assert!(close(&column[8], 1_331.64), "{:?}", column[8]);
    Ok(())
}

#[test]
fn financial_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_built(&finance(), "finance")
}

#[test]
fn lookups_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_built(&lookups(), "lookups")
}

#[test]
fn texts_and_dates_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_built(&text_and_dates(), "text_dates")
}

#[test]
fn math_and_arrays_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_built(&math_and_arrays(), "math_arrays")
}

#[test]
fn chains_names_and_hidden_rows_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_built(&sheets_names_and_hidden_rows(), "chain")
}

#[test]
fn financial_xlsx_file_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_saved(&finance(), "finance", BookFormat::Xlsx)
}

#[test]
fn financial_ods_file_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_saved(&finance(), "finance", BookFormat::Ods)
}

#[test]
fn lookups_xlsx_file_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_saved(&lookups(), "lookups", BookFormat::Xlsx)
}

#[test]
fn lookups_ods_file_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_saved(&lookups(), "lookups", BookFormat::Ods)
}

#[test]
fn texts_and_dates_xlsx_file_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_saved(&text_and_dates(), "text_dates", BookFormat::Xlsx)
}

#[test]
fn texts_and_dates_ods_file_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_saved(&text_and_dates(), "text_dates", BookFormat::Ods)
}

#[test]
fn chains_xlsx_file_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_saved(
        &sheets_names_and_hidden_rows(),
        "chain",
        BookFormat::Xlsx,
    )
}

#[test]
fn chains_ods_file_compiled_run_matches_the_workbook() -> TestResult {
    assert_compiled_matches_the_workbook_saved(
        &sheets_names_and_hidden_rows(),
        "chain",
        BookFormat::Ods,
    )
}

/// A workbook of the tests, the manifest that declares its outputs when it has one, and its label.
type Case = (Spec, Option<Manifest>, &'static str);

/// The workbooks of the tests that the engine builds, with their labels and the manifest that each one declares.
fn built_cases() -> Result<Vec<Case>, Box<dyn std::error::Error>> {
    let (probe_book, probe_manifest) = probes()?;
    Ok(vec![
        (finance(), None, "finance"),
        (lookups(), None, "lookups"),
        (text_and_dates(), None, "text_dates"),
        (math_and_arrays(), None, "math_arrays"),
        (sheets_names_and_hidden_rows(), None, "chain"),
        (probe_book, Some(probe_manifest), "probes"),
    ])
}

/// A compiled workbook that declares only its first output gives what the workbook gives.
#[test]
fn compiled_run_with_only_the_first_output_matches_the_workbook() -> TestResult {
    for (book, manifest, label) in built_cases()? {
        if manifest.is_none() {
            assert_compiled_first_output_matches_the_workbook(&book, label)?;
        }
    }
    Ok(())
}

/// Calculating every formula in the compiled run gives the same bytes as in the workbook, whatever the source of the
/// workbook.
#[test]
fn calculating_everything_in_the_compiled_run_matches_the_workbook() -> TestResult {
    for (book, manifest, label) in built_cases()? {
        for source in [
            Source::Built,
            Source::Saved(BookFormat::Xlsx),
            Source::Saved(BookFormat::Ods),
        ] {
            let label = match source {
                Source::Built => format!("{label}_everything"),
                Source::Saved(format) => format!("{label}_everything_{}", format.extension()),
            };
            assert_compiled_matches_the_workbook(
                &book,
                manifest.as_ref(),
                &label,
                source,
                Check::Everything,
            )?;
        }
    }
    Ok(())
}

/// The whole workbook that the compiled form writes out of a file holds what the compiled run gives.
#[test]
fn the_whole_workbook_written_holds_what_the_compiled_run_gives() -> TestResult {
    for (book, manifest, label) in built_cases()? {
        for format in [BookFormat::Xlsx, BookFormat::Ods] {
            assert_compiled_matches_the_workbook(
                &book,
                manifest.as_ref(),
                &format!("{label}_whole_{}", format.extension()),
                Source::Saved(format),
                Check::WholeBook,
            )?;
        }
    }
    Ok(())
}

/// Formulas that look at other cells for their place or their formula (`ISFORMULA`, `FORMULATEXT`,
/// `ROW`, `ROWS`), with the outputs declared so that nothing but those formulas names the cells they
/// probe: `Calc!B1` is probed and read by no output, and `Aux` is named only by `ROWS`.
fn probes() -> Result<(Spec, Manifest), Box<dyn std::error::Error>> {
    let book = Spec {
        sheets: vec![
            sheet("Inputs", &[("A1", n(5.0))]),
            sheet("Calc", &[("B1", t("=$Inputs.A1+1")), ("C1", n(7.0))]),
            sheet(
                "Out",
                &[
                    ("A1", t("=IF(_xlfn.ISFORMULA($Calc.B1);$Inputs.A1;0)")),
                    ("A2", t("=_xlfn.ISFORMULA($Calc.B1)")),
                    ("A3", t("=_xlfn.ISFORMULA($Calc.C1)")),
                    ("A4", t("=ROW($Calc.B5)+$Inputs.A1")),
                    ("A5", t("=_xlfn.FORMULATEXT($Calc.B1)")),
                    ("A6", t("=ROWS($Aux.A1:A10)+$Inputs.A1")),
                ],
            ),
            sheet("Aux", &[("A1", t("unread"))]),
        ],
        names: vec![],
        arrays: vec![],
        hidden: vec![],
        scenarios: vec![vec![("Inputs", "A1", n(9.0))]],
    };
    let manifest = Manifest::from_json(
        br#"{"version": 1, "inputs": {"refs": ["Inputs!A1"]}, "outputs": {"refs": ["Out!A1:A6"]}}"#,
    )?;
    Ok((book, manifest))
}

#[test]
fn formula_probes_compiled_run_matches_the_workbook() -> TestResult {
    let (book, manifest) = probes()?;
    assert_compiled_matches_the_workbook(
        &book,
        Some(&manifest),
        "probes",
        Source::Built,
        Check::Run,
    )
}

#[test]
fn formula_probes_xlsx_file_compiled_run_matches_the_workbook() -> TestResult {
    let (book, manifest) = probes()?;
    assert_compiled_matches_the_workbook(
        &book,
        Some(&manifest),
        "probes_xlsx",
        Source::Saved(BookFormat::Xlsx),
        Check::Run,
    )
}

#[test]
fn formula_probes_ods_file_compiled_run_matches_the_workbook() -> TestResult {
    let (book, manifest) = probes()?;
    assert_compiled_matches_the_workbook(
        &book,
        Some(&manifest),
        "probes_ods",
        Source::Saved(BookFormat::Ods),
        Check::Run,
    )
}
