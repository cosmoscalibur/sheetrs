//! The result of a dynamic array spills over the cells next to it, as it does in the oracle: each case of
//! `spill_cases.tsv` is a sheet of constants, formulas and dynamic arrays, and each edit is made after the
//! cases, in order, on the sheet it names; `spill_observations.tsv` holds the text of each cell that the oracle
//! shows for a document of ODS, where its formulas of one cell cached as `#SPILL!` spill on load.

use std::collections::HashMap;
use std::error::Error as StdError;
use std::fs;

use sheetrs_calc::{Clock, Dependencies, Options, recalculate};
use sheetrs_core::{Cell, CellPos, ErrorKind, Formula, Value, ValueRef, Workbook};

type TestResult = Result<(), Box<dyn StdError>>;

const CASES: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/spill_cases.tsv"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/spill_observations.tsv"
);

/// The edits whose result the oracle does not give: it leaves a dynamic array that spilled in the last
/// calculation as it is when a cell that it reads changes, until the next calculation of everything (see
/// the open defects of `formulas/values.md`).
const OPEN: &[&str] = &["input_edit"];

const NOW: Clock = Clock::Fixed(46_000.5);

/// The cell of an address such as `B12`.
fn at(address: &str) -> Result<CellPos, Box<dyn StdError>> {
    let letters = address.trim_end_matches(|c: char| c.is_ascii_digit());
    let col = letters
        .bytes()
        .fold(0_u32, |col, letter| col * 26 + u32::from(letter - b'A') + 1);
    Ok(CellPos {
        row: address[letters.len()..].parse::<u32>()? - 1,
        col: col - 1,
    })
}

/// What the oracle shows for the cell.
fn shown(workbook: &Workbook, sheet: &str, pos: CellPos) -> String {
    let Some(cell) = workbook.sheet(sheet).and_then(|view| view.get(pos)) else {
        return String::new();
    };
    match cell.value {
        ValueRef::Empty => String::new(),
        ValueRef::Number(number) if number.fract() == 0.0 => format!("{number}"),
        ValueRef::Number(number) => format!("{number:?}"),
        ValueRef::Bool(flag) => flag.to_string().to_uppercase(),
        ValueRef::Text(text) => text.to_owned(),
        ValueRef::Error(kind) => kind.as_text().to_owned(),
    }
}

fn cell(value: Value, formula: Option<&str>) -> Cell {
    Cell {
        value,
        formula: formula.map(|text| Formula::Text(text.to_owned())),
        stale: formula.is_some(),
    }
}

/// An edit of a case: the sheet, the step, the cell and what it is given (nothing clears it), the
/// cells that the oracle shows afterwards and whether every formula is calculated.
struct Edit<'a> {
    case: &'a str,
    step: &'a str,
    cell: &'a str,
    reads: &'a str,
    hard: bool,
}

/// The workbook that the cases make, with its dynamic arrays caching `#SPILL!` as a file of ODS does,
/// and the edits.
fn load(cases: &str) -> Result<(Workbook, Vec<Edit<'_>>), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut edits = Vec::new();
    let mut arrays = Vec::new();
    for line in cases.lines().filter(|l| !l.is_empty()) {
        let fields: Vec<&str> = line.split('\t').collect();
        if let Some(case) = fields[0].strip_prefix("edit:") {
            edits.push(Edit {
                case,
                step: fields[1],
                cell: fields[2],
                reads: fields[3],
                hard: fields.get(4) == Some(&"all"),
            });
            continue;
        }
        let mut sheet = workbook.sheet_builder(fields[0]);
        for spec in &fields[2..] {
            let (address, content) = spec.split_once('|').ok_or("address")?;
            let (kind, text) = content.split_once(':').ok_or("kind")?;
            let pos = at(address)?;
            match kind {
                "n" => sheet.set(pos, &cell(Value::Number(text.parse()?), None))?,
                "f" => sheet.set(pos, &cell(Value::Empty, Some(text)))?,
                _ => {
                    sheet.fill_array(pos, pos, text)?;
                    sheet.mark_dynamic_array(pos);
                    arrays.push((fields[0], pos));
                }
            }
        }
        sheet.finish();
    }
    for (case, pos) in arrays {
        let index = workbook.find_sheet_position(case).ok_or("sheet")?;
        let spill = Value::Error(ErrorKind::Other("#SPILL!".into()));
        workbook.set_result(index, pos, &spill)?;
    }
    Ok((workbook, edits))
}

/// Makes the edit and calculates again, as the step says.
fn edit(workbook: &mut Workbook, step: &Edit<'_>) -> TestResult {
    let (address, content) = step.cell.split_once('=').ok_or("edit")?;
    let pos = at(address)?;
    let index = workbook.find_sheet_position(step.case).ok_or("sheet")?;
    // A spilled cell that is written stops being a cell of the array.
    workbook.clear_formula(index, pos)?;
    let value = if content.is_empty() {
        Value::Empty
    } else {
        Value::Number(content.parse()?)
    };
    workbook.set_result(index, pos, &value)?;
    if step.hard {
        let options = Options {
            now: NOW,
            all: true,
        };
        recalculate(workbook, options)?;
    } else {
        Dependencies::of(workbook).recalculate_changed(workbook, &[(index, pos, pos)], NOW)?;
    }
    Ok(())
}

#[test]
fn dynamic_arrays_spill_as_the_oracle() -> TestResult {
    let mut observed: HashMap<(String, String), String> = HashMap::new();
    for line in fs::read_to_string(TABLE)?.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        if let [format, case, address, value, ..] = fields[..]
            && format == "ods"
        {
            observed.insert((case.to_owned(), address.to_owned()), value.to_owned());
        }
    }
    let cases = fs::read_to_string(CASES)?;
    let (mut workbook, edits) = load(&cases)?;
    recalculate(
        &mut workbook,
        Options {
            now: NOW,
            all: true,
        },
    )?;
    let mut differences = Vec::new();
    let mut compare = |workbook: &Workbook, step: &str, sheet: &str, cells: &str| {
        for address in cells.split(',') {
            let Ok(pos) = at(address) else { continue };
            let ours = shown(workbook, sheet, pos);
            match observed.get(&(step.to_owned(), address.to_owned())) {
                Some(theirs) if *theirs == ours => {}
                Some(theirs) => {
                    differences.push(format!(
                        "{step} {address}: oracle {theirs:?}, calculated {ours:?}"
                    ));
                }
                None => differences.push(format!("{step} {address}: not observed")),
            }
        }
    };
    for line in cases
        .lines()
        .filter(|l| !l.is_empty() && !l.starts_with("edit:"))
    {
        let fields: Vec<&str> = line.split('\t').collect();
        compare(&workbook, fields[0], fields[0], fields[1]);
    }
    for step in &edits {
        edit(&mut workbook, step)?;
        if !OPEN.contains(&step.step) {
            compare(&workbook, step.step, step.case, step.reads);
        }
    }
    assert!(differences.is_empty(), "{}", differences.join("\n"));
    Ok(())
}
