//! A formula whose text does not parse, as `LibreOffice` reads it when it loads the file: the text with its open
//! parentheses closed calculates, the others calculate to the error of their kind, and deleting a row moves the
//! references that can be read in them. The oracle's answers are `unreadable_observations.tsv` of
//! `sheetrs-testkit`, which `observe_unreadable.py` writes.

use sheetrs_calc::Clock;
use sheetrs_core::{Cell, CellPos, ErrorKind, Formula, FormulaGrammar, Value, Workbook};
use sheetrs_ops::Operation;
use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;

const OBSERVATIONS: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/unreadable_observations.tsv"
));

type TestResult<T = ()> = Result<T, Box<dyn std::error::Error>>;

/// A cell of the observations: its row (from zero), the text the file wrote, the result the oracle shows, the
/// text it holds after the first row of its sheet is deleted and after the first row of the sheet `S2` is deleted
/// next.
struct Observed<'a> {
    row: u32,
    written: &'a str,
    shown: &'a str,
    error: bool,
    after: &'a str,
    after_other: &'a str,
}

/// The observations of the format `kind` (`xlsx` or `ods`).
fn observations(kind: &str) -> Result<Vec<Observed<'_>>, Box<dyn std::error::Error>> {
    OBSERVATIONS
        .lines()
        .filter(|line| line.starts_with(kind))
        .map(|line| {
            let fields: Vec<&str> = line.split('\t').collect();
            let [_, cell, written, _, error, shown, after, after_other, _, _] = fields[..] else {
                return Err(format!("a line of ten fields: {line}").into());
            };
            Ok(Observed {
                row: cell.trim_start_matches('B').parse::<u32>()? - 1,
                written,
                shown,
                error: error != "0",
                after,
                after_other,
            })
        })
        .collect()
}

/// The numbers 20 to 23 in `A20:A23` and the formulas in column B, each with the cached result 0 that the file of
/// the oracle gives it.
fn build_workbook(grammar: FormulaGrammar, cells: &[Observed<'_>]) -> TestResult<Workbook> {
    let mut workbook = Workbook::new();
    workbook.set_formula_grammar(grammar);
    let mut builder = workbook.sheet_builder("S1");
    for row in 19..23 {
        builder.set(
            CellPos { row, col: 0 },
            &Cell {
                value: Value::Number(f64::from(row + 1)),
                formula: None,
                stale: false,
            },
        )?;
    }
    for cell in cells {
        let text = match grammar {
            FormulaGrammar::OpenFormula => format!("of:={}", cell.written),
            _ => cell.written.to_owned(),
        };
        builder.set(
            CellPos {
                row: cell.row,
                col: 1,
            },
            &Cell {
                value: Value::Number(0.0),
                formula: Some(Formula::Text(text)),
                stale: false,
            },
        )?;
    }
    builder.finish();
    workbook.sheet_builder("S2").finish();
    Ok(workbook)
}

/// The cells where the model answers otherwise, each with what is compared (`value` or `after`).
const REFERENCE_TO_A_SHEET_THAT_IS_NOT_THERE: [(&str, &str, &str); 6] = [
    // `LibreOffice` reads a reference to a sheet that is not there as one to a lost sheet (`$#REF!.A20`) whose row
    // moves with the lines of the sheet of the formula; the model keeps the reference (see `ops/delete.md`).
    ("ods", "[$Nowhere.A20]", "after"),
    ("ods", "[$Nowhere.A20]", "after_other"),
    ("ods", "IF(1;1;[$Nowhere.A20])", "after"),
    ("ods", "IF(1;1;[$Nowhere.A20])", "after_other"),
    ("ods", "ISERROR([$Nowhere.A20])", "after"),
    ("ods", "ISERROR([$Nowhere.A20])", "after_other"),
];

/// Whether the model answers otherwise than the oracle for `written` of `kind` in `what`.
fn is_reference_to_a_sheet_that_is_not_there(kind: &str, written: &str, what: &str) -> bool {
    REFERENCE_TO_A_SHEET_THAT_IS_NOT_THERE.contains(&(kind, written, what))
}

/// A text as the oracle shows it, or as the model holds it, in one spelling to compare: without the `=` or the
/// `of:=`, with the parentheses left open closed, as `LibreOffice` holds the text once loaded, the references of ODS
/// without their brackets, dots and single quotes, the sheet `S2` as XLSX names it, the separators as `,`, the
/// intersection as a space, in upper case.
fn spell(text: &str) -> String {
    let text = text.strip_prefix("of:=").unwrap_or(text);
    let text = text.strip_prefix('=').unwrap_or(text);
    let mut open = 0_usize;
    let mut quoted = false;
    for character in text.chars() {
        match character {
            '"' => quoted = !quoted,
            '(' if !quoted => open += 1,
            ')' if !quoted => open = open.saturating_sub(1),
            _ => {}
        }
    }
    format!("{text}{}", ")".repeat(open))
        .replace("[.", "")
        .replace(":.", ":")
        .replace(['[', ']', '\''], "")
        .replace("$S2.", "S2!")
        .replace([';', '|'], ",")
        .replace('!', " ")
        .to_uppercase()
}

/// The cells of `kind` where the model answers otherwise than the oracle and that [`REFERENCE_TO_A_SHEET_THAT_IS_NOT_THERE`] does not list, and
/// those that it lists and where the model answers as the oracle.
fn compare(kind: &str, grammar: FormulaGrammar) -> TestResult<Vec<String>> {
    let cells = observations(kind)?;
    let mut workbook = build_workbook(grammar, &cells)?;
    apply(
        &mut workbook,
        &Operation::CalculateAll {
            now: Clock::Fixed(45_000.5),
        },
    )?;
    let mut differences = Vec::new();
    let view = workbook.sheet("S1").ok_or("the sheet")?;
    for cell in &cells {
        let value = view
            .get(CellPos {
                row: cell.row,
                col: 1,
            })
            .ok_or("the cell")?
            .to_cell()
            .value;
        let expected = if cell.error {
            Value::Error(ErrorKind::from_text(cell.shown))
        } else if let Ok(flag) = cell.shown.to_lowercase().parse::<bool>() {
            Value::Bool(flag)
        } else {
            cell.shown
                .parse::<f64>()
                .map_or_else(|_| Value::Text(cell.shown.into()), Value::Number)
        };
        if (value != expected)
            != is_reference_to_a_sheet_that_is_not_there(kind, cell.written, "value")
        {
            differences.push(format!(
                "{kind} {}: {value:?}, the oracle {expected:?}",
                cell.written
            ));
        }
    }
    for (sheet, what) in [("S1", "after"), ("S2", "after_other")] {
        apply(&mut workbook, &ops::delete_rows(sheet, 0..1))?;
        let view = workbook.sheet("S1").ok_or("the sheet")?;
        for cell in &cells {
            let formula = view
                .get(CellPos {
                    row: cell.row - 1,
                    col: 1,
                })
                .ok_or("the cell")?
                .to_cell()
                .formula;
            let Some(Formula::Text(text)) = formula else {
                return Err(format!("a formula at row {}", cell.row).into());
            };
            let expected = if what == "after" {
                cell.after
            } else {
                cell.after_other
            };
            if (spell(&text) != spell(expected))
                != is_reference_to_a_sheet_that_is_not_there(kind, cell.written, what)
            {
                differences.push(format!(
                    "{kind} {} after the deletion in {sheet}: {text}, the oracle {expected}",
                    cell.written
                ));
            }
        }
    }
    Ok(differences)
}

#[test]
fn unreadable_formulas_calculate_and_move_as_in_the_oracle() -> TestResult {
    let mut differences = compare("xlsx", FormulaGrammar::Ooxml)?;
    differences.extend(compare("ods", FormulaGrammar::OpenFormula)?);
    assert!(differences.is_empty(), "{}", differences.join("\n"));
    Ok(())
}
