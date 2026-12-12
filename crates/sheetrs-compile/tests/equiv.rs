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

/// Puts each scenario in the compiled workbook and in the workbook as it was before compiling it,
/// and compares what both give for every output, byte by byte.
fn assert_compiled_matches_the_workbook(
    book: &Spec,
    manifest: Option<&Manifest>,
    label: &str,
    source: Source,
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
        .iter()
        .map(|output| Target::parse(&output.reference))
        .collect::<Result<_, _>>()?;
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
        let (want, _) = reference_run(&compiled.payload.manifest, original, &inputs, &options())?;
        let want = serde_json::to_string(&want)?;
        let got = serde_json::to_string(&program.run(&inputs, &options())?)?;
        assert_eq!(got, want, "{label} scenario {index}");
        assert!(!got.contains("#NAME?"), "{label} scenario {index}: {got}");
        // Calculating every formula gives the same bytes in both.
        let everything = RunOptions {
            all: true,
            ..options()
        };
        let original = match &embedded {
            Some(file) => read_book(file)?,
            None => book.workbook()?,
        };
        let (want_all, _) =
            reference_run(&compiled.payload.manifest, original, &inputs, &everything)?;
        let got_all = Program::load(&compiled.payload)?.run(&inputs, &everything)?;
        assert_eq!(
            serde_json::to_string(&got_all)?,
            serde_json::to_string(&want_all)?,
            "{label} scenario {index}: calculating everything"
        );
        if embedded.is_some() {
            // The whole workbook that is written holds what the compiled form gives.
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
            assert_eq!(written, given, "{label} scenario {index}: whole workbook");
        }
        // A scenario that changes no output proves nothing.
        match &base {
            None => base = Some(got),
            Some(first) => assert_ne!(&got, first, "{label} scenario {index}: no output changes"),
        }
    }
    Ok(())
}

/// Every output of the detected manifest, and then only the first one.
fn assert_compiled_matches_the_workbook_built(book: &Spec, label: &str) -> TestResult {
    assert_compiled_matches_the_workbook(book, None, label, Source::Built)?;
    let mut declared = detect(&book.workbook()?)?;
    declared.outputs.truncate(1);
    assert_compiled_matches_the_workbook(
        book,
        Some(&declared),
        &format!("{label}_first"),
        Source::Built,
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

/// The rows of an output that the compiled workbook gives for the inputs it was made with.
fn output_rows(spec: &Spec, key: &str) -> Result<Vec<Vec<Scalar>>, Box<dyn std::error::Error>> {
    let compiled = compile(&mut spec.workbook()?, None, None)?;
    let values = Program::load(&compiled.payload)?.run(&Values::default(), &options())?;
    values
        .0
        .iter()
        .find(|(name, _)| name == key)
        .map(|(_, data)| rows_of_data(data))
        .ok_or_else(|| {
            format!(
                "{key} is not an output of {:?}",
                values.0.iter().map(|(name, _)| name).collect::<Vec<_>>()
            )
            .into()
        })
}

/// Equivalence with the workbook does not tell a result that both get wrong: the lookups give the
/// values that their formulas define.
#[test]
fn compiled_lookups_give_the_defined_values() -> TestResult {
    let rows = output_rows(&lookups(), "Out!A1:A10")?;
    let column: Vec<Scalar> = rows.into_iter().map(|row| row[0].clone()).collect();
    assert_eq!(
        column,
        [
            Scalar::Number(30.0),
            Scalar::Number(2.0),
            Scalar::Number(2.5),
            Scalar::Number(120.0),
            Scalar::Number(3.0),
            Scalar::Number(550.0),
            Scalar::Error("#N/A".to_owned()),
            Scalar::Text("none".to_owned()),
            Scalar::Bool(true),
            Scalar::Text("30-beta".to_owned()),
        ]
    );
    Ok(())
}

/// The financial functions of the workbook give the annuity, the net present value and the future
/// value of their definitions (to the 9th decimal, the same on every platform).
#[test]
fn compiled_finance_gives_the_defined_values() -> TestResult {
    let rows = output_rows(&finance(), "Calc!B1:B9")?;
    let column: Vec<Scalar> = rows.into_iter().map(|row| row[0].clone()).collect();
    let close = |scalar: &Scalar, expected: f64| matches!(scalar, Scalar::Number(found) if (found - expected).abs() < 1e-9);
    // 1000 over 120 months at 5 % a year, 1000 compounded 10 years with 100 paid in each year, the
    // net present value of 100 to 500 at 5 %, the sum of them times 5 %, and the same value rounded.
    assert!(close(&column[0], 10.606_551_523_907_555), "{:?}", column[0]);
    assert!(close(&column[1], 2_886.683_880_332_326), "{:?}", column[1]);
    assert!(
        close(&column[2], 1_256.639_343_640_130_2),
        "{:?}",
        column[2]
    );
    assert_eq!(column[3], Scalar::Number(75.0));
    assert_eq!(column[4], Scalar::Text("rich".to_owned()));
    assert_eq!(column[5], Scalar::Error("#DIV/0!".to_owned()));
    assert_eq!(column[6], Scalar::Number(-1.0));
    assert_eq!(column[7], Scalar::Number(1_256.64));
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
        br#"{"version": 2, "inputs": [{"ref": "Inputs!A1"}], "outputs": [{"ref": "Out!A1:A6"}]}"#,
    )?;
    Ok((book, manifest))
}

#[test]
fn formula_probes_compiled_run_matches_the_workbook() -> TestResult {
    let (book, manifest) = probes()?;
    assert_compiled_matches_the_workbook(&book, Some(&manifest), "probes", Source::Built)
}

#[test]
fn formula_probes_xlsx_file_compiled_run_matches_the_workbook() -> TestResult {
    let (book, manifest) = probes()?;
    assert_compiled_matches_the_workbook(
        &book,
        Some(&manifest),
        "probes_xlsx",
        Source::Saved(BookFormat::Xlsx),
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
    )
}
