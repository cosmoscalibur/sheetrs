//! A formula whose text does not parse, as `LibreOffice` reads it when it loads the file: the text with its open
//! parentheses closed calculates, the others calculate to the error of their kind, and deleting a row moves the
//! references that can be read in them. The oracle's answers are `unreadable_observations.tsv` of
//! `sheetrs-testkit`, which `observe_unreadable.py` writes.

use sheetrs_calc::Clock;
use sheetrs_core::{Cell, CellPos, ErrorKind, Formula, FormulaGrammar, Value, Workbook};
use sheetrs_ops::{Operation, apply};

const OBSERVATIONS: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/unreadable_observations.tsv"
));

type TestResult<T = ()> = Result<T, Box<dyn std::error::Error>>;

/// A cell of the observations: its row (from zero), the text the file wrote, the result the oracle shows and the
/// text it holds after the first row is deleted.
struct Observed<'a> {
    row: u32,
    written: &'a str,
    shown: &'a str,
    error: bool,
    after: &'a str,
}

/// The observations of the format `kind` (`xlsx` or `ods`).
fn observations(kind: &str) -> Result<Vec<Observed<'_>>, Box<dyn std::error::Error>> {
    OBSERVATIONS
        .lines()
        .filter(|line| line.starts_with(kind))
        .map(|line| {
            let fields: Vec<&str> = line.split('\t').collect();
            let [_, cell, written, _, error, shown, after] = fields[..] else {
                return Err(format!("a line of seven fields: {line}").into());
            };
            Ok(Observed {
                row: cell.trim_start_matches('B').parse::<u32>()? - 1,
                written,
                shown,
                error: error != "0",
                after,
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
    Ok(workbook)
}

/// The cells where the model answers otherwise, each with what is compared (`value` or `after`), and why.
const KNOWN: [(&str, &str, &str); 3] = [
    // The workbook of the oracle has no external link, which `LibreOffice` reads as a name that is not found.
    ("xlsx", "[1]Ext!A20", "value"),
    // A sheet that is not there is `#NAME?` in an XLSX file and `#REF!` in the model (see `ops/rename.md`).
    ("xlsx", "Nowhere!A20", "value"),
    // `LibreOffice` moves the row of a reference to a sheet that is not there as if it were the sheet of the
    // deletion (`$#REF!.A19`); the model keeps the reference.
    ("ods", "[$Nowhere.A20]", "after"),
];

/// Whether the model is known to answer otherwise for `written` of `kind` in `what`.
fn is_known(kind: &str, written: &str, what: &str) -> bool {
    KNOWN.contains(&(kind, written, what))
}

/// A text as the oracle shows it, or as the model holds it, in one spelling to compare: without the `=` or the
/// `of:=`, with the parentheses left open closed, as `LibreOffice` holds the text once loaded, the references of ODS
/// without their brackets and dots, the separators as `,`, the intersection as a space, in upper case.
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
        .replace(']', "")
        .replace([';', '|'], ",")
        .replace('!', " ")
        .to_uppercase()
}

/// The cells of `kind` where the model answers otherwise than the oracle and that [`KNOWN`] does not list, and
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
        } else {
            cell.shown
                .parse::<f64>()
                .map_or_else(|_| Value::Text(cell.shown.into()), Value::Number)
        };
        if (value != expected) != is_known(kind, cell.written, "value") {
            differences.push(format!(
                "{kind} {}: {value:?}, the oracle {expected:?}",
                cell.written
            ));
        }
    }
    apply(&mut workbook, &Operation::delete_rows("S1", 0, 1))?;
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
        if (spell(&text) != spell(cell.after)) != is_known(kind, cell.written, "after") {
            differences.push(format!(
                "{kind} {} after the deletion: {text}, the oracle {}",
                cell.written, cell.after
            ));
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
