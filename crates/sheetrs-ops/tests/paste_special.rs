//! Special paste against what `LibreOffice` did (`.uno:InsertContents`), recorded in
//! `sheetrs-testkit/data/paste_special_observations.tsv` by
//! `sheetrs-testkit/oracle/observe_paste_special.py`.

use std::collections::HashMap;

use sheetrs_calc::Clock;
use sheetrs_core::{
    Cell, CellPos, ErrorKind, Formula, FormulaRef, MAX_ROWS, Value, ValueRef, Workbook,
};
use sheetrs_ops::{
    CellsRef, Clipboard, Error, Operation, PasteOperation, PasteShift, PasteSpecial, PasteWhat,
    Reference, execute_with,
};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const OBSERVATIONS: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/paste_special_observations.tsv"
));

/// A cell of the probe: where, what it holds, and its formula.
type Entry = (&'static str, Value, Option<&'static str>);

/// The first cell of a range as the probe writes it, in rows and columns from zero.
fn at(address: &str) -> (u32, u32) {
    let letters = address
        .chars()
        .take_while(char::is_ascii_alphabetic)
        .count();
    let col = address[..letters]
        .bytes()
        .fold(0, |col, letter| col * 26 + u32::from(letter - b'A') + 1);
    let row: u32 = address[letters..].parse().unwrap_or(1);
    (row - 1, col - 1)
}

fn num(address: &'static str, value: f64) -> Entry {
    (address, Value::Number(value), None)
}

fn text(address: &'static str, value: &str) -> Entry {
    (address, Value::Text(value.into()), None)
}

fn form(address: &'static str, value: Value, formula: &'static str) -> Entry {
    (address, value, Some(formula))
}

fn n(value: f64) -> Value {
    Value::Number(value)
}

fn zero_division() -> Value {
    Value::Error(ErrorKind::DivZero)
}

fn workbook_of(entries: &[Entry]) -> Result<Workbook, Box<dyn std::error::Error>> {
    workbook_of_dates(entries, &[])
}

/// A workbook with the cells of `entries` in `S1`, those at `dates` with a format of dates.
fn workbook_of_dates(
    entries: &[Entry],
    dates: &[&str],
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    workbook.set_cell_styles(vec![
        sheetrs_core::CellStyle::default(),
        sheetrs_core::CellStyle::with_format("YYYY-MM-DD"),
    ]);
    let mut sheet = workbook.sheet_builder("S1");
    for (address, value, formula) in entries {
        let (row, col) = at(address);
        sheet.set(
            CellPos { row, col },
            &Cell {
                value: value.clone(),
                formula: formula.map(|text| Formula::Text(text.to_owned())),
                stale: false,
            },
        )?;
    }
    for address in dates {
        let (row, col) = at(address);
        sheet.set_cell_style(CellPos { row, col }, 1);
    }
    sheet.finish();
    Ok(workbook)
}

/// The cells of the probe to copy: numbers, a text, an empty cell and formulas.
fn probe_source() -> Vec<Entry> {
    vec![
        num("A1", 1.0),
        num("B1", 2.0),
        num("C1", 3.0),
        num("A2", 10.0),
        text("B2", "t"),
        form("A3", n(3.0), "A1+B1"),
        form("B3", n(11.0), "SUM(A1:A2)"),
        form("C3", n(2.0), "A1*2"),
    ]
}

/// Cells with their own content to paste over.
fn probe_destination() -> Vec<Entry> {
    vec![
        num("A6", 100.0),
        num("B6", 200.0),
        num("C6", 300.0),
        num("D6", 55.0),
        num("A7", 400.0),
        text("B7", "dest"),
        num("C7", 600.0),
        num("A8", 7.0),
        num("A9", 8.0),
    ]
}

/// More cells around the destination, to see which of them move.
fn wide_extra() -> Vec<Entry> {
    vec![
        num("E6", 71.0),
        num("F7", 72.0),
        num("D9", 73.0),
        num("B12", 74.0),
        num("A10", 75.0),
        num("H7", 76.0),
        num("K6", 81.0),
        num("L8", 82.0),
    ]
}

fn probe() -> Vec<Entry> {
    [probe_source(), probe_destination()].concat()
}

fn wide() -> Vec<Entry> {
    [probe(), wide_extra()].concat()
}

/// A source and a destination with every kind of cell: numbers, texts, empty cells and formulas
/// of a number, a text and an error.
fn kinds() -> Vec<Entry> {
    vec![
        num("A1", 5.0),
        text("B1", "x"),
        form("A2", n(10.0), "A1*2"),
        form("B2", Value::Text("xy".into()), "B1&\"y\""),
        num("C2", 7.0),
        form("A3", zero_division(), "1/0"),
        num("C3", 2.0),
        num("A6", 10.0),
        num("B6", 20.0),
        num("C6", 30.0),
        text("A7", "t"),
        text("B7", "u"),
        form("A8", n(6.0), "A1+1"),
        num("B8", 4.0),
        form("C8", zero_division(), "1/0"),
    ]
}

/// Empty cells, texts and zeros against formulas, numbers and texts.
fn kinds_two() -> Vec<Entry> {
    vec![
        text("B1", "x"),
        num("C1", 0.0),
        form("A2", n(6.0), "2*3"),
        text("C2", "q"),
        text("A3", "z"),
        num("B3", 0.0),
        form("C6", n(5.0), "2+3"),
        form("A7", n(5.0), "2+3"),
        form("B7", n(5.0), "2+3"),
        form("C7", n(5.0), "2+3"),
        num("A8", 8.0),
        num("B8", 9.0),
        text("C8", "w"),
    ]
}

/// Numbers that are written in a formula, with and without a sign and an exponent.
fn kinds_three(huge: f64) -> Vec<Entry> {
    vec![
        num("A1", -2.5),
        num("B1", 0.1),
        num("C1", huge),
        num("A2", 1e-7),
        num("B2", 0.0),
        form("C2", n(6.0), "2*3"),
        num("A3", 0.0),
        form("B3", n(6.0), "2*3"),
        form("A6", n(5.0), "2+3"),
        form("B6", n(5.0), "2+3"),
        form("C6", n(5.0), "2+3"),
        form("A7", n(5.0), "2+3"),
        num("A8", -3.5),
        num("B8", 0.1),
        num("C8", 1e21),
        num("C7", -3.5),
    ]
}

/// Numbers whose sum or difference has a rounding error.
fn near() -> Vec<Entry> {
    vec![
        num("A1", 0.2),
        num("B1", 0.3),
        num("C1", 0.300_000_000_000_000_04),
        num("A2", 3.0),
        num("B2", 0.1),
        num("C2", 3.0),
        num("A3", 1.0),
        num("B3", 1e-17),
        num("C3", 0.3),
        num("A6", 0.1),
        num("B6", 0.300_000_000_000_000_04),
        num("C6", 0.3),
        num("A7", 0.1),
        num("B7", 0.3),
        num("C7", 0.9),
        num("A8", 1.000_000_000_000_000_2),
        num("B8", 0.1),
        num("C8", 0.3),
    ]
}

/// Formulas that read inside and outside the block, with relative references and with absolute
/// ones.
fn reads() -> Vec<Entry> {
    vec![
        num("A1", 1.0),
        num("B1", 2.0),
        num("C1", 3.0),
        form("A2", n(3.0), "$A$1+B1"),
        form("B2", n(6.0), "SUM(A1:C1)"),
        form("C2", n(5.0), "Z1*A1"),
        form("A3", n(12.0), "Z$9+C1"),
        form("B3", n(2.0), "B1"),
        num("Z1", 5.0),
        num("Z9", 9.0),
    ]
}

/// References with one absolute coordinate, to cells inside and outside the block.
fn mixed() -> Vec<Entry> {
    vec![
        num("A1", 1.0),
        num("B1", 2.0),
        num("C1", 3.0),
        form("A2", n(2.0), "$B1"),
        form("B2", n(2.0), "B$1"),
        form("C2", n(5.0), "$Z1"),
        form("A3", n(9.0), "Z$9+0"),
        form("B3", n(2.0), "A$1+$A1"),
        form("C3", n(2.0), "$A$2"),
        num("Z1", 5.0),
        num("Z9", 9.0),
    ]
}

/// What a special paste does and where, over the cells of a probe.
#[derive(Clone)]
struct Case {
    name: &'static str,
    cells: Vec<Entry>,
    copy: ((u32, u32), (u32, u32)),
    target: (u32, u32),
    what: PasteWhat,
    /// The cells with a format of dates.
    dates: &'static [&'static str],
    skip_empty: bool,
    operation: Option<PasteOperation>,
    transpose: bool,
    shift: Option<PasteShift>,
    window: (u32, u32),
    ignore: &'static [&'static str],
}

impl Case {
    fn new(name: &'static str, cells: Vec<Entry>) -> Self {
        Self {
            name,
            cells,
            copy: ((0, 0), (2, 2)),
            target: (5, 0),
            what: PasteWhat::ALL,
            dates: &[],
            skip_empty: false,
            operation: None,
            transpose: false,
            shift: None,
            window: (5, 6),
            ignore: &[],
        }
    }

    fn what(mut self, what: PasteWhat) -> Self {
        self.what = what;
        self
    }

    fn formatted(mut self, dates: &'static [&'static str]) -> Self {
        self.dates = dates;
        self
    }

    fn skip(mut self) -> Self {
        self.skip_empty = true;
        self
    }

    fn op(mut self, operation: PasteOperation) -> Self {
        self.operation = Some(operation);
        self
    }

    fn transposed(mut self) -> Self {
        self.transpose = true;
        self
    }

    fn shifted(mut self, shift: PasteShift) -> Self {
        self.shift = Some(shift);
        self.window = (11, 12);
        self
    }

    fn copying(mut self, last: (u32, u32)) -> Self {
        self.copy.1 = last;
        self
    }

    fn at(mut self, target: &str) -> Self {
        self.target = at(target);
        self
    }

    fn window(mut self, rows: u32, cols: u32) -> Self {
        self.window = (rows, cols);
        self
    }

    fn ignoring(mut self, addresses: &'static [&'static str]) -> Self {
        self.ignore = addresses;
        self
    }

    fn plan(&self) -> Vec<Operation> {
        vec![
            Operation::Copy {
                target: (cells(self.copy.0, self.copy.1)).into(),
            },
            Operation::PasteSpecial {
                target: (cells(self.target, self.target)).into(),
                options: PasteSpecial {
                    what: self.what,
                    operation: self.operation,
                    skip_empty: self.skip_empty,
                    transpose: self.transpose,
                    shift: self.shift,
                },
            },
        ]
    }

    /// Runs the plan and gives the workbook it leaves.
    fn run(&self) -> Result<Workbook, Box<dyn std::error::Error>> {
        let mut workbook = workbook_of_dates(&self.cells, self.dates)?;
        execute_with(
            &mut workbook,
            &self.plan(),
            Clock::Fixed(45_000.5),
            &Clipboard::new(),
        )?;
        Ok(workbook)
    }

    /// The error of the paste, which is the second operation of the plan.
    fn refused(&self) -> Result<Error, Box<dyn std::error::Error>> {
        let mut workbook = workbook_of(&self.cells)?;
        let before = workbook.fingerprint();
        let result = execute_with(
            &mut workbook,
            &self.plan(),
            Clock::Fixed(45_000.5),
            &Clipboard::new(),
        );
        assert_eq!(workbook.fingerprint(), before);
        match result {
            Err(Error::Operation(1, cause)) => Ok(*cause),
            other => Err(format!("{other:?}").into()),
        }
    }
}

fn cells(first: (u32, u32), last: (u32, u32)) -> Reference {
    Reference::Cells(CellsRef {
        sheet: "S1".to_owned(),
        first: CellPos {
            row: first.0,
            col: first.1,
        },
        last: CellPos {
            row: last.0,
            col: last.1,
        },
    })
}

/// What a cell holds, as the probe writes it: an empty cell, a number, a text or an error.
#[derive(Debug, PartialEq)]
enum Held {
    Empty,
    Number(f64),
    Text(String),
    Error(String),
}

fn parse_held(observation: &str) -> Result<Held, Box<dyn std::error::Error>> {
    if observation == "empty" {
        return Ok(Held::Empty);
    }
    let (kind, rest) = observation
        .split_once(':')
        .ok_or_else(|| observation.to_string())?;
    Ok(match kind {
        "n" => Held::Number(rest.parse()?),
        "s" => Held::Text(rest.to_owned()),
        // The code of the error comes before its text.
        "e" => Held::Error(
            rest.split_once(':')
                .map_or(rest, |(_, error)| error)
                .to_owned(),
        ),
        other => return Err(other.into()),
    })
}

/// What a cell holds, and its formula.
fn observed(workbook: &Workbook, row: u32, col: u32) -> (Held, String) {
    let Some(view) = workbook.sheet("S1") else {
        return (Held::Empty, String::new());
    };
    let Some(found) = view.get(CellPos { row, col }) else {
        return (Held::Empty, String::new());
    };
    let value = match found.value {
        ValueRef::Empty => Held::Empty,
        ValueRef::Number(number) => Held::Number(number),
        ValueRef::Text(text) => Held::Text(text.to_owned()),
        ValueRef::Bool(flag) => Held::Number(f64::from(u8::from(flag))),
        ValueRef::Error(kind) => Held::Error(kind.as_text().to_owned()),
    };
    let formula = match found.formula {
        Some(FormulaRef::Text(text)) => format!("={text}"),
        _ => String::new(),
    };
    (value, formula)
}

fn address(row: u32, col: u32) -> Result<String, Box<dyn std::error::Error>> {
    Ok(format!(
        "{}{}",
        char::from(b'A' + u8::try_from(col)?),
        row + 1
    ))
}

/// Compares the window of the workbook with what the oracle left in it.
fn matches_observed(case: &Case, workbook: &Workbook) -> TestResult {
    let mut table: HashMap<String, (String, String)> = HashMap::new();
    for line in OBSERVATIONS.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        if let [name, address, value, formula, _] = fields.as_slice()
            && *name == case.name
        {
            table.insert(
                (*address).to_owned(),
                ((*value).to_owned(), (*formula).to_owned()),
            );
        }
    }
    assert!(!table.is_empty(), "no observations of {}", case.name);
    for row in 5..5 + case.window.0 {
        for col in 0..case.window.1 {
            let place = address(row, col)?;
            if case.ignore.contains(&place.as_str()) {
                continue;
            }
            let (value, formula) = table
                .get(&place)
                .cloned()
                .unwrap_or_else(|| ("empty".to_owned(), String::new()));
            // The oracle gives a cell that holds an error as a formula with no `=`.
            let formula = if formula.starts_with('=') {
                formula
            } else {
                String::new()
            };
            assert_eq!(
                observed(workbook, row, col),
                (parse_held(&value)?, formula),
                "{} {place}",
                case.name
            );
        }
    }
    Ok(())
}

fn check(case: &Case) -> TestResult {
    matches_observed(case, &case.run()?)
}

#[test]
fn pasting_everything_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("all", probe()))
}

#[test]
fn pasting_values_without_formulas_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("values", probe()).what(PasteWhat::STRINGS | PasteWhat::NUMBERS))
}

#[test]
fn pasting_values_and_formulas_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("values_formulas", probe())
            .what(PasteWhat::STRINGS | PasteWhat::NUMBERS | PasteWhat::FORMULAS),
    )
}

#[test]
fn pasting_formulas_only_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("formulas", probe()).what(PasteWhat::FORMULAS))
}

#[test]
fn pasting_texts_only_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("text", probe()).what(PasteWhat::STRINGS))
}

#[test]
fn pasting_numbers_only_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("numbers", probe()).what(PasteWhat::NUMBERS))
}

#[test]
fn pasting_dates_alone_over_no_dates_changes_nothing_as_in_the_oracle() -> TestResult {
    check(&Case::new("dates", probe()).what(PasteWhat::DATES))
}

/// Pastes `what` of `A1:B1`, under a default style with a format of dates and `B1` with the style
/// `General`, at `A6`, and compares with the case `name` of the oracle.
fn pasting_under_a_default_of_dates(name: &'static str, what: PasteWhat) -> TestResult {
    let mut workbook = workbook_of(&[num("A1", 5.0), num("B1", 7.0)])?;
    workbook.set_default_cell_style(sheetrs_core::CellStyle::with_format("YYYY-MM-DD"));
    workbook.set_cell_style(0, CellPos { row: 0, col: 1 }, 0);
    let plan = [
        Operation::Copy {
            target: cells((0, 0), (0, 1)).into(),
        },
        Operation::PasteSpecial {
            target: cells((5, 0), (5, 0)).into(),
            options: PasteSpecial {
                what,
                operation: None,
                skip_empty: false,
                transpose: false,
                shift: None,
            },
        },
    ];
    execute_with(
        &mut workbook,
        &plan,
        Clock::Fixed(45_000.5),
        &Clipboard::new(),
    )?;
    matches_observed(&Case::new(name, Vec::new()).window(1, 2), &workbook)
}

#[test]
fn pasting_dates_takes_the_cells_that_have_a_date_format_from_the_default_style() -> TestResult {
    pasting_under_a_default_of_dates("dates_of_default", PasteWhat::DATES)
}

#[test]
fn pasting_numbers_leaves_the_cells_that_have_a_date_format_from_the_default_style() -> TestResult {
    pasting_under_a_default_of_dates("numbers_of_default", PasteWhat::NUMBERS)
}

/// Pastes `what` of the empty `A1:B1` and the text of `C1` over numbers at `A6` and `B6`, under a
/// default style with a format of dates and `B6` with the style `General`, and compares with the
/// case `name` of the oracle.
fn pasting_over_a_default_of_dates(name: &'static str, what: PasteWhat) -> TestResult {
    let mut workbook = workbook_of(&[text("C1", "x"), num("A6", 100.0), num("B6", 200.0)])?;
    workbook.set_default_cell_style(sheetrs_core::CellStyle::with_format("YYYY-MM-DD"));
    workbook.set_cell_style(0, CellPos { row: 5, col: 1 }, 0);
    let plan = [
        Operation::Copy {
            target: cells((0, 0), (0, 2)).into(),
        },
        Operation::PasteSpecial {
            target: cells((5, 0), (5, 0)).into(),
            options: PasteSpecial {
                what,
                operation: None,
                skip_empty: false,
                transpose: false,
                shift: None,
            },
        },
    ];
    execute_with(
        &mut workbook,
        &plan,
        Clock::Fixed(45_000.5),
        &Clipboard::new(),
    )?;
    matches_observed(&Case::new(name, Vec::new()).window(1, 3), &workbook)
}

#[test]
fn pasting_dates_removes_a_number_that_the_default_style_makes_a_date() -> TestResult {
    pasting_over_a_default_of_dates("dates_over_default", PasteWhat::DATES)
}

#[test]
fn pasting_numbers_keeps_a_number_that_the_default_style_makes_a_date() -> TestResult {
    pasting_over_a_default_of_dates("numbers_over_default", PasteWhat::NUMBERS)
}

#[test]
fn pasting_formats_only_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("formats", probe()).what(PasteWhat::FORMATS))
}

#[test]
fn pasting_values_and_formats_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("values_formats", probe())
            .what(PasteWhat::STRINGS | PasteWhat::NUMBERS | PasteWhat::FORMATS),
    )
}

#[test]
fn skipping_empty_cells_keeps_the_cells_they_would_empty_as_in_the_oracle() -> TestResult {
    check(&Case::new("skip_empty", probe()).skip())
}

#[test]
fn skipping_empty_cells_while_pasting_values_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("skip_values", probe())
            .what(PasteWhat::STRINGS | PasteWhat::NUMBERS)
            .skip(),
    )
}

/// Strings, numbers and formulas, as an operation takes them.
fn values_formulas() -> PasteWhat {
    PasteWhat::STRINGS | PasteWhat::NUMBERS | PasteWhat::FORMULAS
}

#[test]
fn adding_to_numbers_and_formulas_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("add", probe())
            .what(values_formulas())
            .op(PasteOperation::Add),
    )
}

#[test]
fn subtracting_from_numbers_and_formulas_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("subtract", probe())
            .what(values_formulas())
            .op(PasteOperation::Subtract),
    )
}

#[test]
fn multiplying_numbers_and_formulas_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("multiply", probe())
            .what(values_formulas())
            .op(PasteOperation::Multiply),
    )
}

#[test]
fn dividing_numbers_and_formulas_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("divide", probe())
            .what(values_formulas())
            .op(PasteOperation::Divide),
    )
}

#[test]
fn adding_with_everything_pasted_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("add_all", probe()).op(PasteOperation::Add))
}

#[test]
fn adding_with_skip_empty_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("add_skip", probe())
            .what(values_formulas())
            .op(PasteOperation::Add)
            .skip(),
    )
}

#[test]
fn adding_while_transposing_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("add_transpose", probe())
            .what(values_formulas())
            .op(PasteOperation::Add)
            .transposed(),
    )
}

#[test]
fn adding_over_every_kind_of_cell_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("kinds_add", kinds()).op(PasteOperation::Add))
}

#[test]
fn subtracting_over_every_kind_of_cell_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("kinds_subtract", kinds()).op(PasteOperation::Subtract))
}

#[test]
fn multiplying_over_every_kind_of_cell_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("kinds_multiply", kinds()).op(PasteOperation::Multiply))
}

#[test]
fn dividing_over_every_kind_of_cell_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("kinds_divide", kinds()).op(PasteOperation::Divide))
}

#[test]
fn adding_over_a_second_set_of_cell_kinds_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("kinds2_add", kinds_two()).op(PasteOperation::Add))
}

#[test]
fn subtracting_over_a_second_set_of_cell_kinds_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("kinds2_subtract", kinds_two()).op(PasteOperation::Subtract))
}

#[test]
fn multiplying_over_a_second_set_of_cell_kinds_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("kinds2_multiply", kinds_two()).op(PasteOperation::Multiply))
}

#[test]
fn dividing_over_a_second_set_of_cell_kinds_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("kinds2_divide", kinds_two()).op(PasteOperation::Divide))
}

/// `C6` is the formula that the number `1E+21` is written into, which is not modelled.
const HUGE_READ: &[&str] = &["C6"];

#[test]
fn adding_numbers_into_formulas_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("kinds3_add", kinds_three(0.0))
            .op(PasteOperation::Add)
            .ignoring(HUGE_READ),
    )
}

#[test]
fn subtracting_numbers_from_formulas_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("kinds3_subtract", kinds_three(0.0))
            .op(PasteOperation::Subtract)
            .ignoring(HUGE_READ),
    )
}

#[test]
fn dividing_formulas_by_numbers_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("kinds3_divide", kinds_three(0.0))
            .op(PasteOperation::Divide)
            .ignoring(HUGE_READ),
    )
}

#[test]
fn huge_number_in_formula_refused() -> TestResult {
    let case = Case::new("kinds3_add", kinds_three(1e21)).op(PasteOperation::Add);
    assert!(matches!(case.refused()?, Error::UnsupportedPaste));
    Ok(())
}

#[test]
fn adding_plain_floats_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("near_add", near()).op(PasteOperation::Add))
}

#[test]
fn subtracting_plain_floats_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("near_subtract", near()).op(PasteOperation::Subtract))
}

#[test]
fn multiplying_plain_floats_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("near_multiply", near()).op(PasteOperation::Multiply))
}

#[test]
fn dividing_plain_floats_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("near_divide", near()).op(PasteOperation::Divide))
}

#[test]
fn an_operation_is_refused_unless_every_kind_of_cell_is_pasted() -> TestResult {
    for what in [
        PasteWhat::NUMBERS,
        PasteWhat::STRINGS,
        PasteWhat::FORMULAS,
        PasteWhat::STRINGS | PasteWhat::NUMBERS,
        PasteWhat::NOTHING,
    ] {
        let case = Case::new("kinds_add", kinds())
            .what(what)
            .op(PasteOperation::Add);
        assert!(matches!(case.refused()?, Error::UnsupportedPaste));
    }
    Ok(())
}

#[test]
fn an_operation_over_a_boolean_or_an_error_is_refused() -> TestResult {
    let mut cells = kinds();
    cells.push(("C1", Value::Error(ErrorKind::Na), None));
    let case = Case::new("kinds_add", cells).op(PasteOperation::Add);
    assert!(matches!(case.refused()?, Error::UnsupportedPaste));
    let mut cells = kinds();
    cells.push(("C1", Value::Bool(true), None));
    let case = Case::new("kinds_add", cells).op(PasteOperation::Add);
    assert!(matches!(case.refused()?, Error::UnsupportedPaste));
    Ok(())
}

#[test]
fn transposing_everything_gives_what_the_oracle_gives() -> TestResult {
    check(&Case::new("transpose", probe()).transposed())
}

#[test]
fn transposing_values_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("transpose_values", probe())
            .what(PasteWhat::STRINGS | PasteWhat::NUMBERS)
            .transposed(),
    )
}

#[test]
fn transposing_formulas_exchanges_the_distances_they_read_at() -> TestResult {
    check(&Case::new("reads_transpose", reads()).transposed())
}

#[test]
fn transposing_the_values_of_formulas_that_read_cells_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("reads_transpose_values", reads())
            .what(PasteWhat::STRINGS | PasteWhat::NUMBERS)
            .transposed(),
    )
}

#[test]
fn copying_keeps_what_the_formulas_read() -> TestResult {
    check(&Case::new("reads_copy", reads()))
}

#[test]
fn mixed_references_keep_their_axis_when_transposed() -> TestResult {
    check(&Case::new("mixed_transpose", mixed()).transposed())
}

#[test]
fn mixed_references_are_copied_as_the_oracle_copies_them() -> TestResult {
    check(&Case::new("mixed_copy", mixed()))
}

#[test]
fn transposing_a_rectangle_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("wide_transpose", wide())
            .copying((1, 2))
            .transposed()
            .window(11, 12),
    )
}

#[test]
fn adding_while_transposing_a_rectangle_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("wide_add_transpose", wide())
            .copying((1, 2))
            .op(PasteOperation::Add)
            .transposed()
            .window(11, 12),
    )
}

#[test]
fn transpose_refuses_unmeasured_reads() -> TestResult {
    for formula in ["S2!A1+1", "SUM($A$1:C1)", "SUM(A:A)", "SUM(1:1)"] {
        let case = Case::new(
            "transpose",
            vec![num("A1", 1.0), form("B1", n(1.0), formula)],
        )
        .copying((0, 1))
        .transposed();
        assert!(
            matches!(case.refused()?, Error::UnsupportedPaste),
            "{formula}"
        );
    }
    Ok(())
}

#[test]
fn shift_down_makes_room() -> TestResult {
    check(&Case::new("shift_down", wide()).shifted(PasteShift::Down))
}

#[test]
fn shift_right_makes_room() -> TestResult {
    check(&Case::new("shift_right", wide()).shifted(PasteShift::Right))
}

#[test]
fn shifting_down_pastes_only_the_values() -> TestResult {
    check(
        &Case::new("shift_down_values", wide())
            .what(PasteWhat::STRINGS | PasteWhat::NUMBERS)
            .shifted(PasteShift::Down),
    )
}

#[test]
fn shifting_right_pastes_only_the_formulas() -> TestResult {
    check(
        &Case::new("shift_right_formulas", wide())
            .what(PasteWhat::FORMULAS)
            .shifted(PasteShift::Right),
    )
}

#[test]
fn shifting_down_skips_the_empty_cells() -> TestResult {
    check(
        &Case::new("shift_down_skip", wide())
            .skip()
            .shifted(PasteShift::Down),
    )
}

#[test]
fn shifting_down_while_transposing_gives_what_the_oracle_gives() -> TestResult {
    check(
        &Case::new("shift_down_transpose", wide())
            .transposed()
            .shifted(PasteShift::Down),
    )
}

#[test]
fn shift_down_by_rows_copied() -> TestResult {
    check(
        &Case::new("shift_down_copy", wide())
            .copying((1, 2))
            .shifted(PasteShift::Down),
    )
}

#[test]
fn shift_right_by_columns_copied() -> TestResult {
    check(
        &Case::new("shift_right_copy", wide())
            .copying((1, 2))
            .shifted(PasteShift::Right),
    )
}

#[test]
fn shift_down_by_columns_transposed() -> TestResult {
    check(
        &Case::new("shift_down_copy_transpose", wide())
            .copying((1, 2))
            .transposed()
            .shifted(PasteShift::Down),
    )
}

#[test]
fn shift_right_by_rows_transposed() -> TestResult {
    check(
        &Case::new("shift_right_copy_transpose", wide())
            .copying((1, 2))
            .transposed()
            .shifted(PasteShift::Right),
    )
}

#[test]
fn shift_down_from_inner_column() -> TestResult {
    check(
        &Case::new("shift_down_mid", wide())
            .at("C6")
            .shifted(PasteShift::Down),
    )
}

#[test]
fn shift_right_from_inner_column() -> TestResult {
    check(
        &Case::new("shift_right_mid", wide())
            .at("C6")
            .shifted(PasteShift::Right),
    )
}

#[test]
fn shift_then_operation_over_empty_cells() -> TestResult {
    check(
        &Case::new("shift_down_add", wide())
            .op(PasteOperation::Add)
            .shifted(PasteShift::Down),
    )
}

#[test]
fn shift_refuses_formulas_that_read_moved_cells() -> TestResult {
    // A formula far from the paste that reads a cell that moves, one that moves, and a name.
    for extra in [
        form("H1", n(8.0), "A9+1"),
        form("H1", n(8.0), "SUM(A1:A12)"),
        form("A12", n(1.0), "A1"),
        form("H1", n(8.0), "SUM(9:9)"),
    ] {
        let mut cells = wide();
        cells.push(extra);
        let case = Case::new("shift_down", cells).shifted(PasteShift::Down);
        assert!(matches!(case.refused()?, Error::UnsupportedPaste));
    }
    Ok(())
}

#[test]
fn shift_refuses_defined_names() -> TestResult {
    let mut workbook = workbook_of(&wide())?;
    workbook.define_name(sheetrs_core::NamedExpression {
        name: "Moved".to_owned(),
        scope: None,
        expression: "S1!$A$9".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    let plan = Case::new("shift_down", wide())
        .shifted(PasteShift::Down)
        .plan();
    let result = execute_with(
        &mut workbook,
        &plan,
        Clock::Fixed(45_000.5),
        &Clipboard::new(),
    );
    assert!(
        matches!(&result, Err(Error::Operation(1, cause)) if matches!(**cause, Error::UnsupportedPaste)),
        "{result:?}"
    );
    Ok(())
}

#[test]
fn shift_keeps_formulas_that_read_other_cells() -> TestResult {
    let mut cells = wide();
    cells.push(form("H1", n(8.0), "E6+1"));
    cells.push(form("H2", n(8.0), "A1+B1"));
    let workbook = Case::new("shift_down", cells)
        .shifted(PasteShift::Down)
        .run()?;
    assert_eq!(
        observed(&workbook, 0, 7),
        (Held::Number(72.0), "=E6+1".to_owned())
    );
    Ok(())
}

#[test]
fn shift_past_sheet_refused() -> TestResult {
    let mut workbook = workbook_of(&probe())?;
    let mut sheet = workbook.sheet_builder("S2");
    sheet.set(
        CellPos {
            row: MAX_ROWS - 1,
            col: 0,
        },
        &Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        },
    )?;
    sheet.finish();
    let plan = Case::new("shift_down", probe())
        .shifted(PasteShift::Down)
        .plan();
    let Operation::PasteSpecial { options, .. } = plan[1].clone() else {
        return Err("plan".into());
    };
    let paste = Operation::PasteSpecial {
        target: (Reference::Cells(CellsRef {
            sheet: "S2".to_owned(),
            first: CellPos { row: 0, col: 0 },
            last: CellPos { row: 0, col: 0 },
        }))
        .into(),
        options,
    };
    let result = execute_with(
        &mut workbook,
        &[plan[0].clone(), paste],
        Clock::Fixed(45_000.5),
        &Clipboard::new(),
    );
    assert!(
        matches!(&result, Err(Error::Operation(1, cause)) if matches!(**cause, Error::PasteOutOfRange)),
        "{result:?}"
    );
    Ok(())
}

#[test]
fn a_cut_refuses_to_be_pasted_transposed() -> TestResult {
    let mut workbook = workbook_of(&probe())?;
    let result = execute_with(
        &mut workbook,
        &[
            Operation::Cut {
                target: (cells((0, 0), (2, 2))).into(),
            },
            Operation::PasteSpecial {
                target: (cells((5, 0), (5, 0))).into(),
                options: PasteSpecial {
                    what: PasteWhat::ALL,
                    operation: None,
                    skip_empty: false,
                    transpose: true,
                    shift: None,
                },
            },
        ],
        Clock::Fixed(45_000.5),
        &Clipboard::new(),
    );
    assert!(
        matches!(&result, Err(Error::Operation(1, cause)) if matches!(**cause, Error::UnsupportedPaste)),
        "{result:?}"
    );
    Ok(())
}

#[test]
fn another_workbook_refuses_an_operation_over_what_is_pasted() -> TestResult {
    let clipboard = Clipboard::new();
    let mut source = workbook_of(&probe())?;
    execute_with(
        &mut source,
        &[Operation::Copy {
            target: (cells((0, 0), (2, 2))).into(),
        }],
        Clock::Fixed(45_000.5),
        &clipboard,
    )?;
    let mut other = workbook_of(&[num("A1", 1.0)])?;
    let result = execute_with(
        &mut other,
        &[Operation::PasteSpecial {
            target: (cells((5, 0), (5, 0))).into(),
            options: PasteSpecial {
                what: PasteWhat::ALL,
                operation: Some(PasteOperation::Add),
                skip_empty: false,
                transpose: false,
                shift: None,
            },
        }],
        Clock::Fixed(45_000.5),
        &clipboard,
    );
    assert!(
        matches!(&result, Err(Error::Operation(0, cause)) if matches!(**cause, Error::UnsupportedPaste)),
        "{result:?}"
    );
    Ok(())
}

/// Cells A1:D1 of a source that holds a number, a text, a formula and an empty cell are copied, and
/// `what` is pasted over A5:D5 of a workbook that holds a number, a text and a number in the
/// cells A5, B5 and D5.
fn pasted_over_a_filled_row(
    what: PasteWhat,
    skip_empty: bool,
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let clipboard = Clipboard::new();
    let mut source = workbook_of(&[num("A1", 1.0), text("B1", "x"), form("C1", n(2.0), "A1+1")])?;
    execute_with(
        &mut source,
        &[Operation::Copy {
            target: cells((0, 0), (0, 3)).into(),
        }],
        Clock::Fixed(45_000.5),
        &clipboard,
    )?;
    let mut other = workbook_of(&[num("A5", 9.0), text("B5", "y"), num("D5", 7.0)])?;
    execute_with(
        &mut other,
        &[Operation::PasteSpecial {
            target: cells((4, 0), (4, 0)).into(),
            options: PasteSpecial {
                what,
                operation: None,
                skip_empty,
                transpose: false,
                shift: None,
            },
        }],
        Clock::Fixed(45_000.5),
        &clipboard,
    )?;
    Ok(other)
}

fn numbers_only() -> Result<Workbook, Box<dyn std::error::Error>> {
    pasted_over_a_filled_row(PasteWhat::NUMBERS, false)
}

fn everything_but_the_empty_cells() -> Result<Workbook, Box<dyn std::error::Error>> {
    pasted_over_a_filled_row(
        PasteWhat::NUMBERS | PasteWhat::STRINGS | PasteWhat::FORMULAS,
        true,
    )
}

#[test]
fn pasting_numbers_only_puts_the_number() -> TestResult {
    let other = numbers_only()?;
    assert_eq!(observed(&other, 4, 0), (Held::Number(1.0), String::new()));
    Ok(())
}

#[test]
fn pasting_numbers_only_leaves_the_text() -> TestResult {
    let other = numbers_only()?;
    assert_eq!(
        observed(&other, 4, 1),
        (Held::Text("y".to_owned()), String::new())
    );
    Ok(())
}

#[test]
fn pasting_numbers_only_brings_a_formula_as_the_number_it_shows() -> TestResult {
    let other = numbers_only()?;
    assert_eq!(observed(&other, 4, 2), (Held::Number(2.0), String::new()));
    Ok(())
}

#[test]
fn pasting_numbers_only_empties_the_cell_that_the_empty_cell_covers() -> TestResult {
    let other = numbers_only()?;
    assert_eq!(observed(&other, 4, 3), (Held::Empty, String::new()));
    Ok(())
}

#[test]
fn pasting_without_the_empty_cells_brings_the_text() -> TestResult {
    let other = everything_but_the_empty_cells()?;
    assert_eq!(
        observed(&other, 4, 1),
        (Held::Text("x".to_owned()), String::new())
    );
    Ok(())
}

#[test]
fn pasting_without_the_empty_cells_brings_the_formula() -> TestResult {
    let other = everything_but_the_empty_cells()?;
    assert_eq!(
        observed(&other, 4, 2),
        (Held::Number(2.0), "=A5+1".to_owned())
    );
    Ok(())
}

#[test]
fn pasting_without_the_empty_cells_keeps_what_the_empty_cell_would_empty() -> TestResult {
    let other = everything_but_the_empty_cells()?;
    assert_eq!(observed(&other, 4, 3), (Held::Number(7.0), String::new()));
    Ok(())
}

#[test]
fn shift_reads_sheet_name_other_case() -> TestResult {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("Ñandú");
    for (address, value, _) in probe() {
        let (row, col) = at(address);
        sheet.set(
            CellPos { row, col },
            &Cell {
                value,
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    let mut other = workbook.sheet_builder("Otra");
    other.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(0.0),
            formula: Some(Formula::Text("'ñandú'!A9+1".to_owned())),
            stale: false,
        },
    )?;
    other.finish();
    let on = |first: (u32, u32), last: (u32, u32)| {
        Reference::Cells(CellsRef {
            sheet: "Ñandú".to_owned(),
            first: CellPos {
                row: first.0,
                col: first.1,
            },
            last: CellPos {
                row: last.0,
                col: last.1,
            },
        })
    };
    let result = execute_with(
        &mut workbook,
        &[
            Operation::Copy {
                target: (on((0, 0), (2, 2))).into(),
            },
            Operation::PasteSpecial {
                target: (on((5, 0), (5, 0))).into(),
                options: PasteSpecial {
                    what: PasteWhat::ALL,
                    operation: None,
                    skip_empty: false,
                    transpose: false,
                    shift: Some(PasteShift::Down),
                },
            },
        ],
        Clock::Fixed(45_000.5),
        &Clipboard::new(),
    );
    assert!(
        matches!(&result, Err(Error::Operation(1, cause)) if matches!(**cause, Error::UnsupportedPaste)),
        "{result:?}"
    );
    Ok(())
}

/// Numbers with and without a format of dates or times, texts, formulas and empty cells over every
/// kind of content.
fn dated() -> Vec<Entry> {
    vec![
        text("B1", "t"),
        num("C1", 5.0),
        num("A2", 45_000.0),
        form("B2", n(2.0), "1+1"),
        form("C2", n(43_831.0), "43830+1"),
        num("A3", 0.5),
        num("A6", 100.0),
        text("B6", "d"),
        num("C6", 40_000.0),
        form("A7", n(8.0), "7+1"),
        num("B7", 100.0),
        text("C7", "d"),
        num("A8", 40_000.0),
        form("B8", n(8.0), "7+1"),
        num("C8", 100.0),
    ]
}

/// The cells of [`dated`] with a format of dates or times.
const DATED: [&str; 5] = ["A2", "C2", "A3", "C6", "A8"];

#[test]
fn each_kind_takes_and_removes_what_is_of_it_among_dated_cells_as_in_the_oracle() -> TestResult {
    let values = PasteWhat::STRINGS | PasteWhat::NUMBERS | PasteWhat::DATES;
    for case in [
        Case::new("dated_numbers", dated()).what(PasteWhat::NUMBERS),
        Case::new("dated_strings", dated()).what(PasteWhat::STRINGS),
        Case::new("dated_dates", dated()).what(PasteWhat::DATES),
        Case::new("dated_formulas", dated()).what(PasteWhat::FORMULAS),
        Case::new("dated_values", dated()).what(values),
        Case::new("dated_numbers_skip", dated())
            .what(PasteWhat::NUMBERS)
            .skip(),
    ] {
        let case = case.formatted(&DATED);
        check(&case)?;
    }
    Ok(())
}

#[test]
fn a_date_format_of_a_column_makes_its_numbers_dates() -> TestResult {
    let mut workbook = workbook_of_dates(&[num("A1", 45_000.0)], &[])?;
    let dated = sheetrs_core::LineAttrs {
        style: Some(1),
        ..sheetrs_core::LineAttrs::default()
    };
    workbook.replace_column_attrs(0, 0, 0, &dated)?;
    execute_with(
        &mut workbook,
        &[
            Operation::Copy {
                target: cells((0, 0), (0, 0)).into(),
            },
            Operation::PasteSpecial {
                target: cells((0, 2), (0, 2)).into(),
                options: PasteSpecial {
                    what: PasteWhat::NUMBERS,
                    operation: None,
                    skip_empty: false,
                    transpose: false,
                    shift: None,
                },
            },
        ],
        Clock::Fixed(45_000.5),
        &Clipboard::new(),
    )?;
    assert_eq!(observed(&workbook, 0, 2), (Held::Empty, String::new()));
    Ok(())
}

/// The formats that `A5:C5`, in `0%`, show after `A2:C2`, in `0.00` with a number in `B2`, is
/// pasted over them without the empty cells and with `operation`.
fn formats_after_skipping_paste(
    operation: Option<sheetrs_ops::PasteOperation>,
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_core::Workbook::new();
    let percent = workbook.style_for(sheetrs_core::CellStyle::with_format("0%"));
    let fixed = workbook.style_for(sheetrs_core::CellStyle::with_format("0.00"));
    let at = |row, col| sheetrs_core::CellPos { row, col };
    let mut builder = workbook.sheet_builder("S1");
    builder.set(
        at(1, 1),
        &sheetrs_core::Cell {
            value: sheetrs_core::Value::Number(1.0),
            formula: None,
            stale: false,
        },
    )?;
    for col in 0..3 {
        builder.set_cell_style(at(1, col), fixed);
        builder.set_cell_style(at(4, col), percent);
    }
    builder.finish();
    let cells = |first, last| sheetrs_ops::CellsRef {
        sheet: "S1".to_owned(),
        first,
        last,
    };
    let clipboard = sheetrs_ops::Clipboard::new();
    let copy = sheetrs_ops::Operation::Copy {
        target: cells(at(1, 0), at(1, 2)).into(),
    };
    sheetrs_ops::apply_with(&mut workbook, &copy, &clipboard)?;
    let paste = sheetrs_ops::Operation::PasteSpecial {
        target: cells(at(4, 0), at(4, 0)).into(),
        options: PasteSpecial {
            what: sheetrs_ops::PasteWhat::ALL,
            operation,
            skip_empty: true,
            transpose: false,
            shift: None,
        },
    };
    sheetrs_ops::apply_with(&mut workbook, &paste, &clipboard)?;
    Ok((0..3)
        .map(|col| {
            workbook
                .cell_style_of(0, at(4, col))
                .number_format
                .to_string()
        })
        .collect())
}

#[test]
fn skipping_empty_cells_keeps_the_formats_under_them() -> Result<(), Box<dyn std::error::Error>> {
    assert_eq!(formats_after_skipping_paste(None)?, ["0%", "0.00", "0%"]);
    Ok(())
}

#[test]
fn an_operation_takes_the_formats_of_the_empty_cells_too() -> Result<(), Box<dyn std::error::Error>>
{
    let add = Some(sheetrs_ops::PasteOperation::Add);
    assert_eq!(formats_after_skipping_paste(add)?, ["0.00", "0.00", "0.00"]);
    Ok(())
}
