//! A compiled workbook gives what `LibreOffice` gives when the same inputs are put in the same
//! workbook and everything is calculated again.

use std::collections::BTreeMap;

use sheetrs_calc::Clock;
use sheetrs_compile::{
    BookFormat, Data, Manifest, Program, RunOptions, Scalar, Target, Values, compile, detect,
    read_book,
};
use sheetrs_core::{
    Cell, CellPos, CellRef, Formula, LineAttrs, LineVisibility, NamedExpression, Value, Workbook,
};
use sheetrs_testkit::case::{Case, CellInput, CellValue, Format, Op, Read, SheetSpec};
use sheetrs_testkit::{oracle, tolerance};

type TestResult = Result<(), Box<dyn std::error::Error>>;

/// A workbook of the tests, in the grammar of the oracle (`;` between arguments, `$Sheet.A1`).
struct Spec {
    sheets: Vec<SheetSpec>,
    /// A name and its expression.
    names: Vec<(&'static str, &'static str)>,
    /// An array formula: sheet, range and formula.
    arrays: Vec<(&'static str, &'static str, &'static str)>,
    /// Rows hidden by hand: sheet and the rows from one, as the oracle takes them.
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

    /// The case that the oracle runs for a scenario: the sheets with the values it puts in.
    fn case(
        &self,
        name: &str,
        scenario: &[(&str, &str, CellInput)],
        reads: &[Read],
        after: Vec<Op>,
    ) -> Case {
        let mut sheets = self.sheets.clone();
        for (sheet_name, address, value) in scenario {
            if let Some(found) = sheets.iter_mut().find(|spec| spec.name == *sheet_name) {
                found.cells.insert((*address).to_owned(), value.clone());
            }
        }
        let mut ops: Vec<Op> = self
            .names
            .iter()
            .map(|(name, expression)| Op::AddName {
                name: (*name).to_owned(),
                expression: (*expression).to_owned(),
                sheet: None,
            })
            .collect();
        for (sheet_name, range, formula) in &self.arrays {
            ops.push(Op::SetArray {
                sheet: (*sheet_name).to_owned(),
                range: (*range).to_owned(),
                formula: (*formula).to_owned(),
            });
        }
        for (sheet_name, rows) in &self.hidden {
            ops.push(Op::HideRows {
                sheet: (*sheet_name).to_owned(),
                rows: (*rows).to_owned(),
            });
        }
        ops.push(Op::RecalculateHard);
        ops.extend(after);
        Case {
            name: name.to_owned(),
            sheets,
            ops,
            reads: reads.to_vec(),
        }
    }
}

fn range_text(target: &Target) -> String {
    let cell = |pos: CellPos| {
        let mut col = pos.col + 1;
        let mut letters = Vec::new();
        while col > 0 {
            letters.push(char::from(b'A' + u8::try_from((col - 1) % 26).unwrap_or(0)));
            col = (col - 1) / 26;
        }
        format!(
            "{}{}",
            letters.iter().rev().collect::<String>(),
            pos.row + 1
        )
    };
    if target.range {
        format!("{}:{}", cell(target.first), cell(target.last))
    } else {
        cell(target.first)
    }
}

/// Compares what the program gave for an output with what the oracle observed, to the bit or
/// within what the table of numeric exceptions allows for the formula of the cell.
fn same(
    workbook: &Workbook,
    target: &Target,
    row: u32,
    col: u32,
    ours: &Scalar,
    theirs: &CellValue,
) -> Result<(), String> {
    let formula = workbook
        .sheet(&target.sheet)
        .and_then(|view| view.get(CellPos { row, col }))
        .and_then(|cell| match cell.formula {
            Some(sheetrs_core::FormulaRef::Text(text)) => Some(text.to_owned()),
            _ => None,
        })
        .unwrap_or_default();
    let allowed = tolerance::allowed(&formula);
    let agrees = match (ours, theirs) {
        (Scalar::Empty, CellValue::Empty) => true,
        (Scalar::Number(a), CellValue::Number { v, .. }) => {
            tolerance::ulps(*a, *v).is_some_and(|distance| distance <= allowed)
        }
        (Scalar::Bool(flag), CellValue::Number { v, .. }) => {
            tolerance::ulps(*v, f64::from(u8::from(*flag))) == Some(0)
        }
        (Scalar::Text(a), CellValue::String { v, .. }) => a == v,
        (Scalar::Error(a), CellValue::Error { text, .. }) => a == text,
        _ => false,
    };
    if agrees {
        Ok(())
    } else {
        Err(format!(
            "{} row {row} column {col}: formula {formula:?}, ours {ours:?}, oracle {theirs:?}",
            target.sheet
        ))
    }
}

/// The case that opens the file at `path`, puts the scenario in and reads the outputs.
fn opened_case(
    name: &str,
    path: &std::path::Path,
    scenario: &[(&str, &str, CellInput)],
    reads: &[Read],
) -> Case {
    let mut by_sheet: BTreeMap<&str, BTreeMap<String, CellInput>> = BTreeMap::new();
    for (sheet_name, address, value) in scenario {
        by_sheet
            .entry(sheet_name)
            .or_default()
            .insert((*address).to_owned(), value.clone());
    }
    let mut ops = vec![Op::Open {
        path: path.to_string_lossy().into_owned(),
        filter: None,
    }];
    ops.extend(by_sheet.into_iter().map(|(sheet, cells)| Op::SetCells {
        sheet: sheet.to_owned(),
        cells,
    }));
    Case {
        name: name.to_owned(),
        sheets: vec![sheet("Dummy", &[])],
        ops,
        reads: reads.to_vec(),
    }
}

/// Where the workbook that is compiled comes from.
#[derive(Clone, Copy)]
enum Source {
    /// The engine builds it.
    Built,
    /// The oracle writes it in a format, and a reader reads it.
    Saved(BookFormat),
}

fn scenario_inputs(scenario: &[(&str, &str, CellInput)]) -> Values {
    Values(
        scenario
            .iter()
            .map(|(sheet_name, address, value)| {
                let scalar = match value {
                    CellInput::Number(number) => Scalar::Number(*number),
                    // The oracle empties a cell that is given an empty text.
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
        now: Clock::Fixed(46_000.5),
        seed: Some(1),
        locale: None,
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

/// Has the oracle write the workbook in `format`; returns what a reader makes of the file, the file
/// and where it is.
fn save(
    book: &Spec,
    label: &str,
    format: BookFormat,
) -> Result<(Workbook, sheetrs_compile::Book, std::path::PathBuf), Box<dyn std::error::Error>> {
    let path = std::env::temp_dir().join(format!("compile_{label}.{}", format.extension()));
    let after = vec![Op::SaveAs {
        format: match format {
            BookFormat::Xlsx => Format::Xlsx,
            BookFormat::Ods => Format::Ods,
            BookFormat::Csv => Format::Csv,
        },
        path: path.to_string_lossy().into_owned(),
        filter_options: None,
    }];
    oracle::run(&[book.case(&format!("{label}_save"), &[], &[], after)])?;
    let embedded = sheetrs_compile::Book {
        format,
        sheet: String::new(),
        bytes: std::fs::read(&path)?,
    };
    Ok((read_book(&embedded)?, embedded, path))
}

/// Puts the scenarios in the compiled workbook, and in the workbook that the artifact carries when
/// the source is a file, and compares every output with the oracle.
fn check(
    book: &Spec,
    manifest: Option<&Manifest>,
    label: &str,
    source: Source,
) -> Result<(), Box<dyn std::error::Error>> {
    let mut saved_path = None;
    let (workbook, embedded) = match source {
        Source::Built => (book.workbook()?, None),
        Source::Saved(format) => {
            let (workbook, embedded, path) = save(book, label, format)?;
            saved_path = Some(path);
            (workbook, Some(embedded))
        }
    };
    // The formulas that tell what a cell may differ by are those of the workbook the engine builds,
    // which is written in the grammar of the table of exceptions whatever the file holds.
    let reference = book.workbook()?;
    let mut workbook = workbook;
    let compiled = compile(&mut workbook, manifest, embedded)?;
    let manifest = Manifest::from_json(&compiled.payload.manifest)?;
    let targets: Vec<Target> = manifest
        .outputs
        .iter()
        .map(|output| Target::parse(&output.reference))
        .collect::<Result<_, _>>()?;
    let reads: Vec<Read> = targets
        .iter()
        .map(|target| Read {
            sheet: target.sheet.clone(),
            range: range_text(target),
        })
        .collect();
    let mut scenarios: Vec<&[(&str, &str, CellInput)]> = vec![&[]];
    scenarios.extend(book.scenarios.iter().map(Vec::as_slice));
    // A workbook that is a file is opened by the oracle, which keeps the results the file caches, and
    // the inputs are put in the opened workbook: that is the state the compiled workbook has.
    let cases: Vec<Case> = scenarios
        .iter()
        .enumerate()
        .map(|(index, scenario)| {
            let name = format!("{label}_{index}");
            match &saved_path {
                Some(path) => opened_case(&name, path, scenario, &reads),
                None => book.case(&name, scenario, &reads, vec![]),
            }
        })
        .collect();
    let observed = oracle::run(&cases)?.into_observed()?;

    let mut differences = Vec::new();
    for (index, ((scenario, case), seen)) in scenarios.iter().zip(&cases).zip(&observed).enumerate()
    {
        let inputs = scenario_inputs(scenario);
        let program = Program::load(&compiled.payload)?;
        let mut running = Program::load(&compiled.payload)?;
        let outputs = running.run(&inputs, &options())?;
        let mut ours: Vec<Vec<Vec<Scalar>>> = outputs
            .0
            .iter()
            .map(|(_, data)| rows_of_data(data))
            .collect();
        if compiled.payload.book.is_some() {
            // The workbook that is written whole holds what the compiled form gives.
            let whole = program.run_book(&inputs, &options())?;
            let written: Vec<Vec<Vec<Scalar>>> = targets
                .iter()
                .map(|target| rows_of_workbook(&whole, target))
                .collect();
            assert_eq!(
                written, ours,
                "{}: the whole workbook differs from the compiled one",
                case.name
            );
            ours = written;
        }
        for ((target, cells), read) in targets.iter().zip(&ours).zip(&seen.reads) {
            for (r, (row_ours, row_theirs)) in cells.iter().zip(&read.cells).enumerate() {
                for (c, (ours, theirs)) in row_ours.iter().zip(row_theirs).enumerate() {
                    let row = target.first.row + u32::try_from(r)?;
                    let col = target.first.col + u32::try_from(c)?;
                    if let Err(difference) = same(&reference, target, row, col, ours, theirs) {
                        differences.push(format!("{}: {difference}", case.name));
                    }
                }
            }
        }
        // A scenario that changes no output proves nothing.
        if index > 0 {
            let changed = seen
                .reads
                .iter()
                .zip(&observed[0].reads)
                .any(|(a, b)| a.cells != b.cells);
            assert!(changed, "{}: the inputs change no output", case.name);
        }
    }
    if let Some(path) = saved_path {
        std::fs::remove_file(path)?;
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

/// Every output of the detected manifest, and then only the first one with pruning.
fn check_both(book: &Spec, label: &str) -> TestResult {
    check(book, None, label, Source::Built)?;
    let workbook = book.workbook()?;
    let mut declared = detect(&workbook)?;
    declared.outputs.truncate(1);
    declared.prune = true;
    check(
        book,
        Some(&declared),
        &format!("{label}_pruned"),
        Source::Built,
    )
}

/// The workbook is a file that the oracle wrote, which the artifact carries and writes again.
fn check_file(book: &Spec, label: &str, format: BookFormat) -> TestResult {
    check(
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

#[test]
#[ignore = "needs LibreOffice"]
fn inputs_finance() -> TestResult {
    check_both(&finance(), "finance")
}

#[test]
#[ignore = "needs LibreOffice"]
fn inputs_lookups() -> TestResult {
    check_both(&lookups(), "lookups")
}

#[test]
#[ignore = "needs LibreOffice"]
fn inputs_text_dates() -> TestResult {
    check_both(&text_and_dates(), "text_dates")
}

#[test]
#[ignore = "needs LibreOffice"]
fn inputs_math_arrays() -> TestResult {
    check_both(&math_and_arrays(), "math_arrays")
}

#[test]
#[ignore = "needs LibreOffice"]
fn inputs_chain_names_hidden() -> TestResult {
    check_both(&sheets_names_and_hidden_rows(), "chain")
}

#[test]
#[ignore = "needs LibreOffice"]
fn book_finance_xlsx() -> TestResult {
    check_file(&finance(), "finance", BookFormat::Xlsx)
}

#[test]
#[ignore = "needs LibreOffice"]
fn book_finance_ods() -> TestResult {
    check_file(&finance(), "finance", BookFormat::Ods)
}

#[test]
#[ignore = "needs LibreOffice"]
fn book_lookups_xlsx() -> TestResult {
    check_file(&lookups(), "lookups", BookFormat::Xlsx)
}

#[test]
#[ignore = "needs LibreOffice"]
fn book_lookups_ods() -> TestResult {
    check_file(&lookups(), "lookups", BookFormat::Ods)
}

#[test]
#[ignore = "needs LibreOffice"]
fn book_text_dates_xlsx() -> TestResult {
    check_file(&text_and_dates(), "text_dates", BookFormat::Xlsx)
}

#[test]
#[ignore = "needs LibreOffice"]
fn book_text_dates_ods() -> TestResult {
    check_file(&text_and_dates(), "text_dates", BookFormat::Ods)
}

#[test]
#[ignore = "needs LibreOffice"]
fn book_chain_xlsx() -> TestResult {
    check_file(&sheets_names_and_hidden_rows(), "chain", BookFormat::Xlsx)
}

#[test]
#[ignore = "needs LibreOffice"]
fn book_chain_ods() -> TestResult {
    check_file(&sheets_names_and_hidden_rows(), "chain", BookFormat::Ods)
}
